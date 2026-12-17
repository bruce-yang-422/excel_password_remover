/**
 * OOXML (.xlsx) encryption detection and MS-OFFCRYPTO decryption.
 * Supports:
 * - ECMA-376 Agile Encryption (v4.4, SHA-1/256/384/512, AES-128/192/256, CBC/CFB)
 * - ECMA-376 Standard Encryption (v2.2/3.2/4.2, SHA-1, AES-128/192/256 ECB)
 * - Plain (unencrypted) OOXML (.xlsx) verification
 */

import { isCfbfHeader, readCfbfStreams } from './cfbf.js';
import {
  AesCipher,
  bytesEqual,
  concatBytes,
  encodeUtf16Le,
  getHashFunction,
  sha1,
  sha1IterateStandard,
} from './crypto.js';
import { isZipHeader, parseZip } from './zip.js';

const BLK_VERIFIER_HASH_INPUT = new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const BLK_VERIFIER_HASH_VALUE = new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const BLK_ENCRYPTED_KEY_VALUE = new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);

const utf8Decoder = new TextDecoder('utf-8');

function decodeBase64(b64) {
  const clean = b64.replace(/[^A-Za-z0-9+/=]/g, '');
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  const lookup = new Int16Array(128).fill(-1);
  for (let i = 0; i < alphabet.length; i++) {
    lookup[alphabet.charCodeAt(i)] = i;
  }
  const pad = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outLen = ((clean.length * 3) >>> 2) - pad;
  const out = new Uint8Array(outLen);
  let outPos = 0;
  for (let i = 0; i < clean.length; i += 4) {
    const a = lookup[clean.charCodeAt(i)] & 0x3f;
    const b = lookup[clean.charCodeAt(i + 1)] & 0x3f;
    const c = clean.charCodeAt(i + 2) === 61 ? 0 : (lookup[clean.charCodeAt(i + 2)] & 0x3f);
    const d = clean.charCodeAt(i + 3) === 61 ? 0 : (lookup[clean.charCodeAt(i + 3)] & 0x3f);
    const triple = (a << 18) | (b << 12) | (c << 6) | d;
    if (outPos < outLen) out[outPos++] = (triple >>> 16) & 0xff;
    if (outPos < outLen) out[outPos++] = (triple >>> 8) & 0xff;
    if (outPos < outLen) out[outPos++] = triple & 0xff;
  }
  return out;
}

function resizeBytes(buf, targetLen, padByte = 0x36) {
  if (buf.length >= targetLen) {
    return buf.subarray(0, targetLen);
  }
  const out = new Uint8Array(targetLen);
  out.fill(padByte);
  out.set(buf, 0);
  return out;
}

function parseXmlTagAttrs(xml, tagLocalName) {
  const tagRegex = new RegExp(`<(?:[A-Za-z0-9_.-]+:)?${tagLocalName}\\b([^>]*)/?>`, 'i');
  const match = tagRegex.exec(xml);
  if (!match) return null;
  const attrStr = match[1];
  const attrs = {};
  const attrRegex = /([A-Za-z0-9_.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = attrRegex.exec(attrStr)) !== null) {
    attrs[m[1]] = m[2] !== undefined ? m[2] : m[3];
  }
  return attrs;
}

function decryptWithChaining(aes, data, iv, chainingMode) {
  const mode = String(chainingMode || 'ChainingModeCBC').toUpperCase();
  if (mode.includes('CFB')) {
    return aes.decryptCfb(data, iv);
  }
  return aes.decryptCbc(data, iv);
}

/**
 * Verify that raw bytes are a valid unencrypted OOXML (.xlsx) archive.
 */
export function isPlainOoxml(bytes) {
  if (!isZipHeader(bytes)) return false;
  try {
    const zip = parseZip(bytes);
    return zip.entries.some((e) => e.filename === '[Content_Types].xml');
  } catch {
    return false;
  }
}

/**
 * Inspect an OOXML (.xlsx) buffer and report its encryption state.
 * @returns {{ encrypted: boolean, format: 'plain'|'agile'|'standard'|'unknown', info?: object, encryptedPackage?: Uint8Array }}
 */
export function inspectXlsx(bytes) {
  if (isPlainOoxml(bytes)) {
    return { encrypted: false, format: 'plain' };
  }

  if (!isCfbfHeader(bytes)) {
    return { encrypted: false, format: 'unknown' };
  }

  const cfbf = readCfbfStreams(bytes);
  const encInfo = cfbf.get('EncryptionInfo');
  const encPkg = cfbf.get('EncryptedPackage');
  if (!encInfo || !encPkg) {
    return { encrypted: false, format: 'unknown' };
  }

  return inspectEncryptedOoxml(encInfo, encPkg);
}

function inspectEncryptedOoxml(encInfo, encPkg) {
  if (encInfo.length < 8) {
    throw new Error('Excel 加密資訊標頭不完整（檔案可能損壞）');
  }

  const view = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
  const versionMajor = view.getUint16(0, true);
  const versionMinor = view.getUint16(2, true);

  if (versionMajor === 4 && versionMinor === 4) {
    const xmlStr = utf8Decoder.decode(encInfo.subarray(8)).replace(/\0+$/, '');
    const keyData = parseXmlTagAttrs(xmlStr, 'keyData');
    const encryptedKey = parseXmlTagAttrs(xmlStr, 'encryptedKey');
    if (!keyData || !encryptedKey) {
      throw new Error('無法解析 Agile 加密資訊 XML');
    }

    return {
      encrypted: true,
      format: 'agile',
      info: {
        keyDataSalt: decodeBase64(keyData.saltValue || ''),
        keyDataHashAlgorithm: keyData.hashAlgorithm || 'SHA512',
        keyDataBlockSize: Number(keyData.blockSize || 16),
        keyDataKeyBits: Number(keyData.keyBits || 256),
        keyDataChaining: keyData.cipherChaining || 'ChainingModeCBC',
        spinCount: Number(encryptedKey.spinCount || 100000),
        passwordSalt: decodeBase64(encryptedKey.saltValue || ''),
        passwordHashAlgorithm: encryptedKey.hashAlgorithm || 'SHA512',
        passwordBlockSize: Number(encryptedKey.blockSize || 16),
        passwordKeyBits: Number(encryptedKey.keyBits || 256),
        passwordChaining: encryptedKey.cipherChaining || 'ChainingModeCBC',
        encryptedVerifierHashInput: decodeBase64(encryptedKey.encryptedVerifierHashInput || ''),
        encryptedVerifierHashValue: decodeBase64(encryptedKey.encryptedVerifierHashValue || ''),
        encryptedKeyValue: decodeBase64(encryptedKey.encryptedKeyValue || ''),
      },
      encryptedPackage: encPkg,
    };
  }

  if ((versionMajor === 2 || versionMajor === 3 || versionMajor === 4) && versionMinor === 2) {
    if (encInfo.length < 12) {
      throw new Error('Standard 加密標頭不完整');
    }
    const headerSize = view.getUint32(8, true);
    const headerOffset = 12;
    const verifierOffset = headerOffset + headerSize;
    if (verifierOffset + 40 > encInfo.length) {
      throw new Error('Standard 加密驗證區不完整');
    }

    const algId = view.getUint32(headerOffset + 8, true);
    let keySize = view.getUint32(headerOffset + 16, true);
    if (keySize === 0) {
      if (algId === 0x660f) keySize = 192;
      else if (algId === 0x6610) keySize = 256;
      else keySize = 128;
    }
    if (algId !== 0 && (algId & 0xff00) !== 0x6600) {
      throw new Error(`不支援的 Standard 加密演算法（algId=0x${algId.toString(16)}）`);
    }

    const saltSize = view.getUint32(verifierOffset, true);
    const salt = encInfo.subarray(verifierOffset + 4, verifierOffset + 4 + Math.min(16, saltSize));
    const encryptedVerifier = encInfo.subarray(verifierOffset + 20, verifierOffset + 36);
    const verifierHashSize = view.getUint32(verifierOffset + 36, true);
    const encryptedVerifierHash = encInfo.subarray(verifierOffset + 40, verifierOffset + 72);

    return {
      encrypted: true,
      format: 'standard',
      info: {
        algId,
        keySize,
        salt,
        encryptedVerifier,
        verifierHashSize,
        encryptedVerifierHash,
      },
      encryptedPackage: encPkg,
    };
  }

  throw new Error(`不支援的 Excel 加密版本（${versionMajor}.${versionMinor}）`);
}



function decryptAgile(info, encryptedPackage, passwords) {
  const pwdHashSpec = getHashFunction(info.passwordHashAlgorithm);
  const dataHashSpec = getHashFunction(info.keyDataHashAlgorithm);
  const pwdKeyBytes = info.passwordKeyBits >>> 3;
  const dataKeyBytes = info.keyDataKeyBits >>> 3;
  const pwdIv = resizeBytes(info.passwordSalt, info.passwordBlockSize, 0x36);

  let matchedPassword = null;
  let secretKey = null;

  for (const password of passwords) {
    const pwdUtf16 = encodeUtf16Le(password);
    const h0 = pwdHashSpec.hash(concatBytes(info.passwordSalt, pwdUtf16));
    const hIter = pwdHashSpec.iterateAgile(h0, info.spinCount);

    const key1 = resizeBytes(
      pwdHashSpec.hash(concatBytes(hIter, BLK_VERIFIER_HASH_INPUT)),
      pwdKeyBytes,
      0x36
    );
    const key2 = resizeBytes(
      pwdHashSpec.hash(concatBytes(hIter, BLK_VERIFIER_HASH_VALUE)),
      pwdKeyBytes,
      0x36
    );

    const aes1 = new AesCipher(key1);
    const verifierInput = decryptWithChaining(
      aes1,
      info.encryptedVerifierHashInput,
      pwdIv,
      info.passwordChaining
    );
    const actualHash = pwdHashSpec.hash(verifierInput);

    const aes2 = new AesCipher(key2);
    const expectedHash = decryptWithChaining(
      aes2,
      info.encryptedVerifierHashValue,
      pwdIv,
      info.passwordChaining
    ).subarray(0, actualHash.length);

    if (!bytesEqual(actualHash, expectedHash)) {
      continue;
    }

    // Password verified — derive the package secret key
    const key3 = resizeBytes(
      pwdHashSpec.hash(concatBytes(hIter, BLK_ENCRYPTED_KEY_VALUE)),
      pwdKeyBytes,
      0x36
    );
    const aes3 = new AesCipher(key3);
    secretKey = decryptWithChaining(
      aes3,
      info.encryptedKeyValue,
      pwdIv,
      info.passwordChaining
    ).subarray(0, dataKeyBytes);
    matchedPassword = password;
    break;
  }

  if (matchedPassword === null || !secretKey) {
    return null;
  }

  // Decrypt EncryptedPackage in 4096-byte segments
  if (encryptedPackage.length < 8) {
    throw new Error('EncryptedPackage 資料不完整');
  }
  const pkgView = new DataView(
    encryptedPackage.buffer,
    encryptedPackage.byteOffset,
    encryptedPackage.byteLength
  );
  const totalSize =
    pkgView.getUint32(0, true) + pkgView.getUint32(4, true) * 0x100000000;
  const output = new Uint8Array(totalSize);
  const aes = new AesCipher(secretKey);

  const segmentLength = 4096;
  const saltWithIndex = new Uint8Array(info.keyDataSalt.length + 4);
  saltWithIndex.set(info.keyDataSalt, 0);
  const swiView = new DataView(saltWithIndex.buffer);

  let remaining = totalSize;
  let outOffset = 0;
  let segIndex = 0;
  for (let inOffset = 8; inOffset < encryptedPackage.length && remaining > 0; inOffset += segmentLength) {
    const chunk = encryptedPackage.subarray(
      inOffset,
      Math.min(inOffset + segmentLength, encryptedPackage.length)
    );
    swiView.setUint32(info.keyDataSalt.length, segIndex, true);
    const iv = resizeBytes(dataHashSpec.hash(saltWithIndex), info.keyDataBlockSize, 0x36);
    const decryptedChunk = decryptWithChaining(aes, chunk, iv, info.keyDataChaining);
    const copyLen = Math.min(remaining, decryptedChunk.length);
    output.set(decryptedChunk.subarray(0, copyLen), outOffset);
    outOffset += copyLen;
    remaining -= copyLen;
    segIndex++;
  }

  return { password: matchedPassword, data: output };
}

function deriveStandardKey(password, salt, keySizeBits) {
  const pwdUtf16 = encodeUtf16Le(password);
  const h0 = sha1(concatBytes(salt, pwdUtf16));
  const hIter = sha1IterateStandard(h0, 50000);
  const hFinal = sha1(concatBytes(hIter, new Uint8Array(4)));

  const buf1 = new Uint8Array(64).fill(0x36);
  const buf2 = new Uint8Array(64).fill(0x5c);
  for (let i = 0; i < 20; i++) {
    buf1[i] ^= hFinal[i];
    buf2[i] ^= hFinal[i];
  }
  const x1 = sha1(buf1);
  const x2 = sha1(buf2);
  return concatBytes(x1, x2).subarray(0, keySizeBits >>> 3);
}

function decryptStandard(info, encryptedPackage, passwords) {
  let matchedPassword = null;
  let aes = null;

  for (const password of passwords) {
    const key = deriveStandardKey(password, info.salt, info.keySize);
    const candidateAes = new AesCipher(key);
    const verifier = candidateAes.decryptEcb(info.encryptedVerifier);
    const expectedHash = sha1(verifier);
    const actualHash = candidateAes.decryptEcb(info.encryptedVerifierHash).subarray(0, 20);
    if (bytesEqual(expectedHash, actualHash)) {
      matchedPassword = password;
      aes = candidateAes;
      break;
    }
  }

  if (matchedPassword === null || !aes) {
    return null;
  }

  if (encryptedPackage.length < 8) {
    throw new Error('EncryptedPackage 資料不完整');
  }
  const pkgView = new DataView(
    encryptedPackage.buffer,
    encryptedPackage.byteOffset,
    encryptedPackage.byteLength
  );
  const totalSize =
    pkgView.getUint32(0, true) + pkgView.getUint32(4, true) * 0x100000000;
  const payload = encryptedPackage.subarray(8);
  const decrypted = aes.decryptEcb(payload);
  return {
    password: matchedPassword,
    data: decrypted.slice(0, totalSize),
  };
}

/**
 * Decrypt an OOXML (.xlsx) buffer using candidate passwords.
 *
 * @param {Uint8Array} bytes
 * @param {Iterable<string>} passwords
 * @returns {{
 *   wasEncrypted: boolean,
 *   encryptionFormat: 'plain'|'agile'|'standard',
 *   password: string|null,
 *   data: Uint8Array,
 * }}
 */
export function decryptXlsx(bytes, passwords) {
  const inspected = inspectXlsx(bytes);

  if (inspected.format === 'plain') {
    return {
      wasEncrypted: false,
      encryptionFormat: 'plain',
      password: null,
      data: bytes,
    };
  }

  if (!inspected.encrypted) {
    throw new Error('檔案不是有效的 .xlsx 或已損壞');
  }

  const candidateList = Array.from(passwords);
  const result =
    inspected.format === 'agile'
      ? decryptAgile(inspected.info, inspected.encryptedPackage, candidateList)
      : decryptStandard(inspected.info, inspected.encryptedPackage, candidateList);

  if (!result) {
    const err = new Error('密碼本中沒有相符的 Excel 開啟密碼');
    err.code = 'WRONG_PASSWORD';
    throw err;
  }

  if (!isPlainOoxml(result.data)) {
    const err = new Error('解密後的檔案結構異常，無法確認為有效 .xlsx');
    err.code = 'CORRUPT_OUTPUT';
    throw err;
  }

  return {
    wasEncrypted: true,
    encryptionFormat: inspected.format,
    password: result.password,
    data: result.data,
  };
}
