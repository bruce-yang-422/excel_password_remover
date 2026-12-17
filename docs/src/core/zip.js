/**
 * Pure JavaScript ZIP reader (supporting Unencrypted, PKWARE ZipCrypto, and WinZip AES)
 * and ZIP Store-mode writer (UTF-8 filenames, zero re-compression).
 */

import {
  AesCipher,
  CRC32_TABLE,
  bytesEqual,
  crc32,
  hmacSha1,
  pbkdf2Sha1,
} from './crypto.js';
import { inflateRaw } from './inflate.js';

const SIG_LFH = 0x04034b50;
const SIG_CDH = 0x02014b50;
const SIG_EOCD = 0x06054b50;
const SIG_ZIP64_EOCD_LOC = 0x07064b50;
const SIG_ZIP64_EOCD = 0x06064b50;

const utf8Decoder = new TextDecoder('utf-8', { fatal: false });
const utf8Encoder = new TextEncoder();

export function isZipHeader(bytes) {
  if (!bytes || bytes.length < 4) return false;
  return (
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    ((bytes[2] === 0x03 && bytes[3] === 0x04) ||
      (bytes[2] === 0x05 && bytes[3] === 0x06) ||
      (bytes[2] === 0x07 && bytes[3] === 0x08))
  );
}

function decodeZipFilename(rawBytes, flagBits) {
  if (flagBits & 0x0800) {
    return utf8Decoder.decode(rawBytes);
  }
  // Try UTF-8 first; if replacement characters appear, fall back to Big5 / Latin1 if available
  const asUtf8 = utf8Decoder.decode(rawBytes);
  if (!asUtf8.includes('\ufffd')) {
    return asUtf8;
  }
  try {
    return new TextDecoder('big5').decode(rawBytes);
  } catch {
    let out = '';
    for (let i = 0; i < rawBytes.length; i++) {
      out += String.fromCharCode(rawBytes[i]);
    }
    return out;
  }
}

function parseExtraFields(extraBytes) {
  const fields = new Map();
  const view = new DataView(extraBytes.buffer, extraBytes.byteOffset, extraBytes.byteLength);
  let pos = 0;
  while (pos + 4 <= extraBytes.length) {
    const id = view.getUint16(pos, true);
    const len = view.getUint16(pos + 2, true);
    pos += 4;
    if (pos + len > extraBytes.length) break;
    fields.set(id, extraBytes.subarray(pos, pos + len));
    pos += len;
  }
  return fields;
}

function readUint64Le(view, offset) {
  const lo = view.getUint32(offset, true);
  const hi = view.getUint32(offset + 4, true);
  return hi * 0x100000000 + lo;
}

/**
 * Parse ZIP central directory and return metadata for all entries.
 */
export function parseZip(bytes) {
  if (!bytes || bytes.length < 22) {
    throw new Error('ZIP 檔案過小或已損壞');
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  // Locate End of Central Directory (EOCD) scanning backwards up to 65557 bytes
  const minPos = Math.max(0, bytes.length - 65557);
  let eocdPos = -1;
  for (let pos = bytes.length - 22; pos >= minPos; pos--) {
    if (view.getUint32(pos, true) === SIG_EOCD) {
      const commentLen = view.getUint16(pos + 20, true);
      if (pos + 22 + commentLen === bytes.length) {
        eocdPos = pos;
        break;
      }
    }
  }
  if (eocdPos === -1) {
    throw new Error('找不到 ZIP 目錄結尾標記（檔案可能損壞）');
  }

  let totalEntries = view.getUint16(eocdPos + 10, true);
  let cdSize = view.getUint32(eocdPos + 12, true);
  let cdOffset = view.getUint32(eocdPos + 16, true);

  // Check for ZIP64 EOCD locator immediately preceding EOCD
  if (
    eocdPos >= 20 &&
    view.getUint32(eocdPos - 20, true) === SIG_ZIP64_EOCD_LOC
  ) {
    const zip64Offset = readUint64Le(view, eocdPos - 12);
    if (zip64Offset + 56 <= bytes.length && view.getUint32(zip64Offset, true) === SIG_ZIP64_EOCD) {
      totalEntries = readUint64Le(view, zip64Offset + 32);
      cdSize = readUint64Le(view, zip64Offset + 40);
      cdOffset = readUint64Le(view, zip64Offset + 48);
    }
  }

  if (cdOffset + cdSize > bytes.length) {
    throw new Error('ZIP 中央目錄超出檔案範圍（檔案可能損壞）');
  }

  const entries = [];
  let pos = cdOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (pos + 46 > bytes.length || view.getUint32(pos, true) !== SIG_CDH) {
      throw new Error('ZIP 中央目錄項目損壞');
    }
    const flagBits = view.getUint16(pos + 8, true);
    const compressionMethod = view.getUint16(pos + 10, true);
    const modTime = view.getUint16(pos + 12, true);
    const modDate = view.getUint16(pos + 14, true);
    const crc = view.getUint32(pos + 16, true);
    let compressedSize = view.getUint32(pos + 20, true);
    let uncompressedSize = view.getUint32(pos + 24, true);
    const nameLen = view.getUint16(pos + 28, true);
    const extraLen = view.getUint16(pos + 30, true);
    const commentLen = view.getUint16(pos + 32, true);
    let localHeaderOffset = view.getUint32(pos + 42, true);

    const nameBytes = bytes.subarray(pos + 46, pos + 46 + nameLen);
    const extraBytes = bytes.subarray(pos + 46 + nameLen, pos + 46 + nameLen + extraLen);
    const extraFields = parseExtraFields(extraBytes);

    // Handle ZIP64 extended information (0x0001)
    if (extraFields.has(0x0001)) {
      const z64 = extraFields.get(0x0001);
      const z64View = new DataView(z64.buffer, z64.byteOffset, z64.byteLength);
      let zPos = 0;
      if (uncompressedSize === 0xffffffff && zPos + 8 <= z64.length) {
        uncompressedSize = readUint64Le(z64View, zPos);
        zPos += 8;
      }
      if (compressedSize === 0xffffffff && zPos + 8 <= z64.length) {
        compressedSize = readUint64Le(z64View, zPos);
        zPos += 8;
      }
      if (localHeaderOffset === 0xffffffff && zPos + 8 <= z64.length) {
        localHeaderOffset = readUint64Le(z64View, zPos);
      }
    }

    // Handle WinZip AES extra field (0x9901)
    let aesInfo = null;
    if (compressionMethod === 99 && extraFields.has(0x9901)) {
      const aesExtra = extraFields.get(0x9901);
      if (aesExtra.length >= 7) {
        const aesView = new DataView(aesExtra.buffer, aesExtra.byteOffset, aesExtra.byteLength);
        aesInfo = {
          version: aesView.getUint16(0, true), // 1 = AE-1 (has CRC), 2 = AE-2 (CRC=0)
          strength: aesExtra[4], // 1 = 128-bit, 2 = 192-bit, 3 = 256-bit
          actualMethod: aesView.getUint16(5, true),
        };
      }
    }

    const filename = decodeZipFilename(nameBytes, flagBits);
    const isEncrypted = (flagBits & 0x0001) !== 0;
    const isDirectory = filename.endsWith('/') || filename.endsWith('\\');

    entries.push({
      filename,
      isDirectory,
      isEncrypted,
      encryptionType: !isEncrypted
        ? 'none'
        : aesInfo
          ? 'winzip-aes'
          : 'zipcrypto',
      flagBits,
      compressionMethod,
      modTime,
      modDate,
      crc,
      compressedSize,
      uncompressedSize,
      localHeaderOffset,
      aesInfo,
    });

    pos += 46 + nameLen + extraLen + commentLen;
  }

  return { bytes, entries };
}

function getEntryCompressedSlice(bytes, entry) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const offset = entry.localHeaderOffset;
  if (offset + 30 > bytes.length || view.getUint32(offset, true) !== SIG_LFH) {
    throw new Error(`ZIP 項目標頭損壞：${entry.filename}`);
  }
  const nameLen = view.getUint16(offset + 26, true);
  const extraLen = view.getUint16(offset + 28, true);
  const dataStart = offset + 30 + nameLen + extraLen;
  const dataEnd = dataStart + entry.compressedSize;
  if (dataEnd > bytes.length) {
    throw new Error(`ZIP 項目資料截斷：${entry.filename}`);
  }
  return bytes.subarray(dataStart, dataEnd);
}

// ---------------------------------------------------------------------------
// PKWARE ZipCrypto Decryption
// ---------------------------------------------------------------------------

function zipCryptoUpdateKeys(keys, byteVal) {
  keys[0] = (CRC32_TABLE[(keys[0] ^ byteVal) & 0xff] ^ (keys[0] >>> 8)) >>> 0;
  keys[1] = (Math.imul(((keys[1] + (keys[0] & 0xff)) >>> 0), 134775813) + 1) >>> 0;
  keys[2] = (CRC32_TABLE[(keys[2] ^ ((keys[1] >>> 24) & 0xff)) & 0xff] ^ (keys[2] >>> 8)) >>> 0;
}

function zipCryptoDecryptByte(keys) {
  const temp = (keys[2] | 2) >>> 0;
  return (Math.imul(temp, temp ^ 1) >>> 8) & 0xff;
}

function decryptZipCrypto(compressedData, entry, passwordBytes) {
  if (compressedData.length < 12) {
    throw new Error('ZipCrypto 標頭不完整');
  }

  const keys = new Uint32Array([0x12345678, 0x23456789, 0x34567890]);
  for (let i = 0; i < passwordBytes.length; i++) {
    zipCryptoUpdateKeys(keys, passwordBytes[i]);
  }

  // Decrypt 12-byte encryption header
  let lastByte = 0;
  for (let i = 0; i < 12; i++) {
    lastByte = compressedData[i] ^ zipCryptoDecryptByte(keys);
    zipCryptoUpdateKeys(keys, lastByte);
  }

  // Check byte: bit 3 (data descriptor) -> high byte of modTime; otherwise high byte of CRC32
  const expectedCheckByte = (entry.flagBits & 0x0008) !== 0
    ? ((entry.modTime >>> 8) & 0xff)
    : ((entry.crc >>> 24) & 0xff);

  if (lastByte !== expectedCheckByte) {
    return null; // Fast reject wrong password
  }

  const payloadLen = compressedData.length - 12;
  const decrypted = new Uint8Array(payloadLen);
  for (let i = 0; i < payloadLen; i++) {
    const c = compressedData[12 + i] ^ zipCryptoDecryptByte(keys);
    zipCryptoUpdateKeys(keys, c);
    decrypted[i] = c;
  }
  return decrypted;
}

// ---------------------------------------------------------------------------
// WinZip AES (AE-1 / AE-2) Decryption
// ---------------------------------------------------------------------------

function decryptWinZipAes(compressedData, entry, passwordBytes) {
  const { strength, version } = entry.aesInfo;
  const keyLen = strength === 1 ? 16 : strength === 2 ? 24 : strength === 3 ? 32 : 0;
  const saltLen = keyLen >>> 1;
  if (!keyLen) {
    throw new Error(`不支援的 WinZip AES 強度代碼：${strength}`);
  }
  const overhead = saltLen + 2 + 10; // salt + pwdVerify(2) + authCode(10)
  if (compressedData.length < overhead) {
    throw new Error('WinZip AES 加密資料不完整');
  }

  const salt = compressedData.subarray(0, saltLen);
  const pwdVerify = compressedData.subarray(saltLen, saltLen + 2);
  const encPayload = compressedData.subarray(saltLen + 2, compressedData.length - 10);
  const authCode = compressedData.subarray(compressedData.length - 10);

  const derived = pbkdf2Sha1(passwordBytes, salt, 1000, keyLen * 2 + 2);
  const encKey = derived.subarray(0, keyLen);
  const authKey = derived.subarray(keyLen, keyLen * 2);
  const derivedVerify = derived.subarray(keyLen * 2, keyLen * 2 + 2);

  if (derivedVerify[0] !== pwdVerify[0] || derivedVerify[1] !== pwdVerify[1]) {
    return null; // Fast reject wrong password
  }

  const expectedMac = hmacSha1(authKey, encPayload).subarray(0, 10);
  if (!bytesEqual(expectedMac, authCode)) {
    return null; // Authentication failed (wrong password or tampered)
  }

  const aes = new AesCipher(encKey);
  const decrypted = aes.decryptWinZipCtr(encPayload);
  return { decrypted, skipCrc: version === 2 };
}

/**
 * Extract a single entry from a parsed ZIP archive.
 * Returns Uint8Array on success, or null if the password is incorrect.
 * Throws on structural / unsupported format errors.
 */
export function extractZipEntry(archive, entry, password = null) {
  const raw = getEntryCompressedSlice(archive.bytes, entry);
  let payload = raw;
  let method = entry.compressionMethod;
  let skipCrc = false;

  if (entry.isEncrypted) {
    if (password === null || password === undefined) {
      return null;
    }
    const passwordBytes = typeof password === 'string'
      ? utf8Encoder.encode(password)
      : password;

    if (entry.encryptionType === 'winzip-aes') {
      const res = decryptWinZipAes(raw, entry, passwordBytes);
      if (!res) return null;
      payload = res.decrypted;
      method = entry.aesInfo.actualMethod;
      skipCrc = res.skipCrc;
    } else if (entry.encryptionType === 'zipcrypto') {
      const dec = decryptZipCrypto(raw, entry, passwordBytes);
      if (!dec) return null;
      payload = dec;
    } else {
      throw new Error(`不支援的 ZIP 加密方式：${entry.encryptionType}`);
    }
  }

  let output;
  if (method === 0) {
    output = payload.slice();
  } else if (method === 8) {
    try {
      output = inflateRaw(payload, entry.uncompressedSize);
    } catch {
      if (entry.isEncrypted) return null; // ZipCrypto false-positive check byte
      throw new Error(`ZIP 解壓縮失敗（檔案可能損壞）：${entry.filename}`);
    }
  } else {
    throw new Error(`不支援的 ZIP 壓縮方式（method=${method}）`);
  }

  if (output.length !== entry.uncompressedSize) {
    if (entry.isEncrypted) return null;
    throw new Error(`ZIP 檔案大小驗證失敗：${entry.filename}`);
  }

  if (!skipCrc) {
    const actualCrc = crc32(output);
    if (actualCrc !== (entry.crc >>> 0)) {
      if (entry.isEncrypted) return null;
      throw new Error(`ZIP CRC-32 校驗失敗（檔案可能損壞）：${entry.filename}`);
    }
  }

  return output;
}

// ---------------------------------------------------------------------------
// ZIP Writer (Store mode, method 0, UTF-8 filenames)
// ---------------------------------------------------------------------------

function toDosDateTime(date = new Date()) {
  const year = Math.max(1980, Math.min(2107, date.getFullYear()));
  const dosDate = ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
  const dosTime = (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >>> 1);
  return { dosDate, dosTime };
}

/**
 * Create an unencrypted ZIP file in Store mode (compression method 0).
 * @param {Array<{ name: string, data: Uint8Array, date?: Date }>} files
 * @returns {Uint8Array}
 */
export function createStoreZip(files) {
  const records = files.map((file) => {
    const nameBytes = utf8Encoder.encode(file.name);
    const data = file.data instanceof Uint8Array ? file.data : new Uint8Array(file.data);
    const checksum = crc32(data);
    const { dosDate, dosTime } = toDosDateTime(file.date || new Date());
    return { nameBytes, data, checksum, dosDate, dosTime, offset: 0 };
  });

  let localTotal = 0;
  let centralTotal = 0;
  for (const rec of records) {
    rec.offset = localTotal;
    localTotal += 30 + rec.nameBytes.length + rec.data.length;
    centralTotal += 46 + rec.nameBytes.length;
  }

  const totalSize = localTotal + centralTotal + 22;
  const out = new Uint8Array(totalSize);
  const view = new DataView(out.buffer);
  let pos = 0;

  // Local file headers + stored file data
  for (const rec of records) {
    view.setUint32(pos, SIG_LFH, true);
    view.setUint16(pos + 4, 20, true); // version needed: 2.0
    view.setUint16(pos + 6, 0x0800, true); // UTF-8 filename flag
    view.setUint16(pos + 8, 0, true); // Store (no compression)
    view.setUint16(pos + 10, rec.dosTime, true);
    view.setUint16(pos + 12, rec.dosDate, true);
    view.setUint32(pos + 14, rec.checksum, true);
    view.setUint32(pos + 18, rec.data.length, true);
    view.setUint32(pos + 22, rec.data.length, true);
    view.setUint16(pos + 26, rec.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true); // extra len
    pos += 30;
    out.set(rec.nameBytes, pos);
    pos += rec.nameBytes.length;
    out.set(rec.data, pos);
    pos += rec.data.length;
  }

  // Central directory headers
  const cdOffset = pos;
  for (const rec of records) {
    view.setUint32(pos, SIG_CDH, true);
    view.setUint16(pos + 4, 20, true); // version made by
    view.setUint16(pos + 6, 20, true); // version needed
    view.setUint16(pos + 8, 0x0800, true); // UTF-8
    view.setUint16(pos + 10, 0, true); // Store
    view.setUint16(pos + 12, rec.dosTime, true);
    view.setUint16(pos + 14, rec.dosDate, true);
    view.setUint32(pos + 16, rec.checksum, true);
    view.setUint32(pos + 20, rec.data.length, true);
    view.setUint32(pos + 24, rec.data.length, true);
    view.setUint16(pos + 28, rec.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true); // extra len
    view.setUint16(pos + 32, 0, true); // comment len
    view.setUint16(pos + 34, 0, true); // disk number start
    view.setUint16(pos + 36, 0, true); // internal attrs
    view.setUint32(pos + 38, 0, true); // external attrs
    view.setUint32(pos + 42, rec.offset, true);
    pos += 46;
    out.set(rec.nameBytes, pos);
    pos += rec.nameBytes.length;
  }

  // End of Central Directory record
  view.setUint32(pos, SIG_EOCD, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, records.length, true);
  view.setUint16(pos + 10, records.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, cdOffset, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}
