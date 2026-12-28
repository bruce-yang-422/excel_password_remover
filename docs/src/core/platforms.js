/**
 * Supported platform definitions and pre-flight file validation rules.
 */

import { isCfbfHeader } from './cfbf.js';
import { getExtension } from './naming.js';
import { isZipHeader } from './zip.js';

function reportPlatform(id, key, label) {
  return {
    id, key, label,
    accept: '.xlsx,.xls,.zip',
    ruleSummary: '支援 .xlsx、無開啟密碼的 .xls 與內含 Excel 的 .zip。直接選取的 Excel 輸出 .xlsx，ZIP 內的報表解壓後保留原格式。',
    dropHint: `拖放或選取${label}的 Excel／ZIP 報表`,
  };
}

export const PLATFORMS = {
  shopee: {
    id: 'shopee',
    key: 'Shopee',
    label: '蝦皮',
    accept: '.xlsx',
    ruleSummary: '接受檔名含 Order.all 的 .xlsx，輸出 .xlsx。未加密報表依檔名或唯一店家辨識。',
    dropHint: '拖放或選取蝦皮 Order.all*.xlsx 報表',
  },
  etmall: {
    id: 'etmall',
    key: 'ETMall',
    label: '東森',
    accept: '.zip',
    ruleSummary: '接受帶密碼的 .zip，解壓後依店家命名並下載包內無密碼的 .xls／.xlsx。',
    dropHint: '拖放或選取東森加密 .zip 報表壓縮檔',
  },
  momo: reportPlatform('momo', 'MOMO', 'MOMO'),
  pchome: reportPlatform('pchome', 'PChome', 'PChome'),
  yahoo: reportPlatform('yahoo', 'Yahoo', 'Yahoo'),
  mo_store_plus: {
    ...reportPlatform('mo_store_plus', 'mo_store_plus', 'ＭＯ店＋'),
    aliases: ['MO Store Plus'],
  },
  coupang: reportPlatform('coupang', 'coupang', 'Coupang'),
};

export const PLATFORM_LIST = Object.values(PLATFORMS);

function comparablePlatformName(name) {
  return String(name || '').trim().normalize('NFKC').toLowerCase();
}

export function getPlatformSpec(name) {
  const normalized = comparablePlatformName(name);
  return PLATFORM_LIST.find(({ id, key, label, aliases = [] }) =>
    [id, key, label, ...aliases].some((candidate) => comparablePlatformName(candidate) === normalized)
  ) || null;
}

/**
 * Case-insensitive lookup of a platform's password entries from platform_index.
 * Returns array of { password, shop }.
 */
export function getPlatformPasswordEntries(platformIndex, platformKey) {
  if (!platformIndex || typeof platformIndex !== 'object') return [];
  const target = getPlatformSpec(platformKey)?.id || comparablePlatformName(platformKey);
  const entries = [];
  for (const [key, records] of Object.entries(platformIndex)) {
    const platform = getPlatformSpec(key)?.id || comparablePlatformName(key);
    if (platform !== target || !records || typeof records !== 'object') {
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

  if (ext === '.rar' || isRarHeader(headerBytes)) {
    return {
      valid: false,
      code: 'UNSUPPORTED_FORMAT',
      reason: 'RAR 壓縮檔請使用 Python／Windows 版處理',
    };
  }

  if (spec.id === 'shopee') {
    if (ext === '.zip') {
      return {
        valid: false,
        code: 'WRONG_PLATFORM',
        reason: '蝦皮只接受 .xlsx 報表。若為其他平台的 ZIP，請切換到該平台處理。',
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
    if (ext === '.xls' || ext === '.xlsx') {
      return {
        valid: false,
        code: 'WRONG_PLATFORM',
        reason: '東森報表請選取原始加密 ZIP',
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

  if (!['.xlsx', '.xls', '.zip'].includes(ext)) {
    return { valid: false, code: 'INVALID_EXTENSION', reason: '請選取 .xlsx、.xls 或 .zip 報表' };
  }
  if (!headerBytes?.length) {
    return { valid: false, code: 'CORRUPT_FILE', reason: '檔案沒有內容' };
  }
  if (ext === '.zip' && !isZipHeader(headerBytes)) {
    return { valid: false, code: 'INVALID_HEADER', reason: '檔頭不符合 ZIP 格式' };
  }
  if (ext === '.xlsx' && !isCfbfHeader(headerBytes) && !isZipHeader(headerBytes)) {
    return { valid: false, code: 'INVALID_HEADER', reason: '檔頭不符合 .xlsx 格式' };
  }
  return { valid: true };
}
