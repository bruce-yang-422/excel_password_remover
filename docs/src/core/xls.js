import { isCfbfHeader, readCfbfStreams } from './cfbf.js';
import { isPlainOoxml } from './excel-decrypt.js';

const BOF_RECORDS = new Set([0x0009, 0x0209, 0x0409, 0x0809]);
const EOF_RECORD = 0x000a;
const FILEPASS_RECORD = 0x002f;
const utf8Decoder = new TextDecoder('utf-8', { fatal: false });

function findWorkbookStream(cfbf) {
  for (const name of cfbf.names()) {
    const lower = name.toLowerCase();
    if (lower === 'workbook' || lower === 'book') {
      return cfbf.get(name);
    }
  }
  return null;
}

function isMarkupBasedXls(bytes) {
  if (!bytes || bytes.length < 5) return false;
  let start = 0;
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    start = 3;
  }
  const head = utf8Decoder
    .decode(bytes.subarray(start, Math.min(bytes.length, start + 256)))
    .trimStart()
    .toLowerCase();
  return (
    head.startsWith('<?xml') ||
    head.startsWith('<html') ||
    head.startsWith('<!doctype html') ||
    head.startsWith('<table') ||
    head.startsWith('<workbook')
  );
}

/**
 * Inspect a legacy .xls file (OLE2 BIFF, raw BIFF, OOXML saved as .xls, or HTML/XML table .xls)
 * and detect whether it has an Excel opening password.
 */
export function inspectXls(bytes) {
  if (!bytes || bytes.length < 5) {
    return { encrypted: false, format: 'unknown' };
  }

  if (isPlainOoxml(bytes)) {
    return { encrypted: false, format: 'plain' };
  }

  let workbook = bytes;
  if (isCfbfHeader(bytes)) {
    const streams = readCfbfStreams(bytes);
    if (streams.has('EncryptionInfo') && streams.has('EncryptedPackage')) {
      return { encrypted: true, format: 'ooxml-encrypted' };
    }
    workbook = findWorkbookStream(streams);
  } else if (isMarkupBasedXls(bytes)) {
    return { encrypted: false, format: 'plain' };
  }

  if (!workbook || workbook.length < 8) {
    return { encrypted: false, format: 'unknown' };
  }

  const view = new DataView(workbook.buffer, workbook.byteOffset, workbook.byteLength);
  if (!BOF_RECORDS.has(view.getUint16(0, true)) || view.getUint16(2, true) < 4) {
    return { encrypted: false, format: 'unknown' };
  }

  // BIFF keeps record headers readable even when FilePass enables encryption.
  for (let offset = 0; offset + 4 <= view.byteLength;) {
    const type = view.getUint16(offset, true);
    const size = view.getUint16(offset + 2, true);
    offset += 4 + size;
    if (offset > view.byteLength) break;
    if (type === FILEPASS_RECORD) return { encrypted: true, format: 'biff' };
    if (type === EOF_RECORD && size === 0) return { encrypted: false, format: 'plain' };
  }

  return { encrypted: false, format: 'unknown' };
}
