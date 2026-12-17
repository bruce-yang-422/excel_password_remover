/**
 * Supported platform definitions and pre-flight file validation rules.
 */

import { isCfbfHeader } from './cfbf.js';
import { getExtension } from './naming.js';
import { isZipHeader } from './zip.js';

export const PLATFORMS = {
  shopee: {
    id: 'shopee',
    key: 'Shopee',
    label: '蝦皮',
    accept: '.xlsx',
    ruleSummary: '接受檔名含 Order.all 的 .xlsx（加密或未加密皆可，未加密時依檔名或單一店家辨識）',
    dropHint: '拖放或選取蝦皮 Order.all*.xlsx 報表',
  },
  etmall: {
    id: 'etmall',
    key: 'ETMall',
    label: '東森',
    accept: '.zip',
    ruleSummary: '接受帶密碼的 .zip，自動取出內層無密碼的 .xlsx 並依店家命名',
    dropHint: '拖放或選取東森加密 .zip 報表壓縮檔',
  },
};

export const PLATFORM_LIST = [PLATFORMS.shopee, PLATFORMS.etmall];

export function getPlatformSpec(platformId) {
  const normalized = String(platformId || '').trim().toLowerCase();
  return PLATFORMS[normalized] || null;
}

/**
 * Case-insensitive lookup of a platform's password entries from platform_index.
 * Returns array of { password, shop }.
 */
export function getPlatformPasswordEntries(platformIndex, platformKey) {
  if (!platformIndex || typeof platformIndex !== 'object') return [];
  const target = String(platformKey || '').trim().toLowerCase();
  const entries = [];
  for (const [key, records] of Object.entries(platformIndex)) {
    if (key.trim().toLowerCase() !== target || !records || typeof records !== 'object') {
      continue;
    }
    for (const [password, shop] of Object.entries(records)) {
      if (password && shop && typeof shop === 'object') {
        entries.push({ password, shop });
      }
    }
  }
  return entries;
}

function isRarHeader(bytes) {
  if (!bytes || bytes.length < 7) return false;
  return (
    bytes[0] === 0x52 &&
    bytes[1] === 0x61 &&
    bytes[2] === 0x72 &&
    bytes[3] === 0x21 &&
    bytes[4] === 0x1a &&
    bytes[5] === 0x07
  );
}

/**
 * Validate a file's name, extension, and header magic bytes against the selected platform.
 * Returns { valid: true } or { valid: false, code: string, reason: string }.
 */
export function validateInputFile(platformId, filename, headerBytes) {
  const spec = getPlatformSpec(platformId);
  if (!spec) {
    return { valid: false, code: 'UNKNOWN_PLATFORM', reason: '未指定有效的平台' };
  }

  const ext = getExtension(filename);

  if (ext === '.xls') {
    return {
      valid: false,
      code: 'UNSUPPORTED_FORMAT',
      reason: '不支援舊版 .xls 格式（第一版僅支援蝦皮 .xlsx 與東森 .zip）',
    };
  }
  if (ext === '.rar' || isRarHeader(headerBytes)) {
    return {
      valid: false,
      code: 'UNSUPPORTED_FORMAT',
      reason: '不支援 .rar 壓縮檔（第一版僅支援蝦皮 .xlsx 與東森 .zip）',
    };
  }

  if (spec.id === 'shopee') {
    if (ext === '.zip') {
      return {
        valid: false,
        code: 'WRONG_PLATFORM',
        reason: '此為 .zip 檔案，請切換至「東森」分頁處理（蝦皮僅接受 .xlsx）',
      };
    }
    if (ext !== '.xlsx') {
      return {
        valid: false,
        code: 'INVALID_EXTENSION',
        reason: `蝦皮只接受 .xlsx 檔案，目前副檔名為 ${ext || '無'}`,
      };
    }
    if (!filename.includes('Order.all')) {
      return {
        valid: false,
        code: 'FILENAME_RULE_MISMATCH',
        reason: '蝦皮報表檔名必須包含 Order.all',
      };
    }
    if (!headerBytes || headerBytes.length < 8) {
      return {
        valid: false,
        code: 'CORRUPT_FILE',
        reason: '檔案內容過短或已損壞',
      };
    }
    if (!isCfbfHeader(headerBytes) && !isZipHeader(headerBytes)) {
      return {
        valid: false,
        code: 'INVALID_HEADER',
        reason: '檔頭不符合 .xlsx 格式（檔案可能損壞或並非真正的 Excel 檔）',
      };
    }
    return { valid: true };
  }

  if (spec.id === 'etmall') {
    if (ext === '.xlsx') {
      return {
        valid: false,
        code: 'WRONG_PLATFORM',
        reason: '此為 .xlsx 檔案，若為蝦皮報表請切換至「蝦皮」分頁（東森僅接受帶密碼的 .zip）',
      };
    }
    if (ext !== '.zip') {
      return {
        valid: false,
        code: 'INVALID_EXTENSION',
        reason: `東森只接受 .zip 壓縮檔，目前副檔名為 ${ext || '無'}`,
      };
    }
    if (!headerBytes || headerBytes.length < 4) {
      return {
        valid: false,
        code: 'CORRUPT_FILE',
        reason: '檔案內容過短或已損壞',
      };
    }
    if (!isZipHeader(headerBytes)) {
      return {
        valid: false,
        code: 'INVALID_HEADER',
        reason: '檔頭不符合 ZIP 格式（檔案可能損壞或非 ZIP 壓縮檔）',
      };
    }
    return { valid: true };
  }

  return { valid: false, code: 'UNKNOWN_PLATFORM', reason: '未支援的平台' };
}
