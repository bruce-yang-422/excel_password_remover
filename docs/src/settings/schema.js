/**
 * UTF-8 JSON parser and schema validator for mapping/shops_master.json.
 * Never includes raw password values in validation error messages.
 */

import { PLATFORM_LIST } from '../core/platforms.js';

const REQUIRED_SHOP_FIELDS = ['shop_name', 'shop_id', 'shop_account'];

function isPlainObject(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function validateShopRecord(record, locationLabel) {
  if (!isPlainObject(record)) {
    throw new Error(`${locationLabel} 必須為 JSON 物件`);
  }
  const missing = [];
  const invalidType = [];

  for (const field of REQUIRED_SHOP_FIELDS) {
    if (!Object.prototype.hasOwnProperty.call(record, field)) {
      missing.push(field);
    } else if (typeof record[field] !== 'string') {
      invalidType.push(`${field}（須為字串）`);
    }
  }

  if (missing.length > 0) {
    throw new Error(`${locationLabel} 缺少必要欄位：${missing.join('、')}`);
  }
  if (invalidType.length > 0) {
    throw new Error(`${locationLabel} 欄位格式不符：${invalidType.join('、')}`);
  }

  return {
    shop_name: record.shop_name,
    shop_id: record.shop_id,
    shop_account: record.shop_account,
  };
}

/**
 * Parse and validate a shops_master.json UTF-8 string.
 *
 * @param {string} jsonText
 * @param {string} [sourceFileName]
 * @returns {{
 *   version: number,
 *   platform_index: Record<string, Record<string, { shop_name: string, shop_id: string, shop_account: string }>>,
 *   shops: Array<{ shop_name: string, shop_id: string, shop_account: string }>,
 *   meta: {
 *     importedAt: string,
 *     sourceFileName: string,
 *     platforms: string[],
 *     countsByPlatform: Record<string, number>,
 *     supportedPlatforms: Array<{ id: string, key: string, label: string, count: number }>,
 *     totalPasswords: number,
 *     totalShops: number,
 *   }
 * }}
 */
export function parseAndValidatePasswordBook(jsonText, sourceFileName = 'shops_master.json') {
  if (typeof jsonText !== 'string' || jsonText.trim().length === 0) {
    throw new Error('檔案內容為空，無法匯入密碼本');
  }

  const cleaned = jsonText.charCodeAt(0) === 0xfeff ? jsonText.slice(1) : jsonText;

  let raw;
  try {
    raw = JSON.parse(cleaned);
  } catch (err) {
    throw new Error(`JSON 格式解析失敗：${err.message}`);
  }

  if (!isPlainObject(raw)) {
    throw new Error('密碼本最外層必須是 JSON 物件');
  }

  if (!Object.prototype.hasOwnProperty.call(raw, 'platform_index')) {
    throw new Error('缺少必要欄位：platform_index');
  }
  if (!isPlainObject(raw.platform_index)) {
    throw new Error('platform_index 必須是平台對應物件');
  }

  const platformKeys = Object.keys(raw.platform_index);
  if (platformKeys.length === 0) {
    throw new Error('platform_index 內沒有任何平台資料');
  }

  const normalizedPlatformIndex = {};
  const countsByPlatform = {};
  let totalPasswords = 0;

  for (const platformName of platformKeys) {
    const trimmedPlatform = platformName.trim();
    if (!trimmedPlatform) {
      throw new Error('platform_index 包含空白平台名稱');
    }
    const entries = raw.platform_index[platformName];
    if (!isPlainObject(entries)) {
      throw new Error(`platform_index.${trimmedPlatform} 必須為密碼對應物件`);
    }

    const normalizedEntries = {};
    let idx = 0;
    for (const [password, record] of Object.entries(entries)) {
      idx++;
      if (!password || typeof password !== 'string') {
        throw new Error(`platform_index.${trimmedPlatform} 第 ${idx} 筆資料的密碼鍵值不可為空`);
      }
      normalizedEntries[password] = validateShopRecord(
        record,
        `platform_index.${trimmedPlatform} 第 ${idx} 筆資料`
      );
      totalPasswords++;
    }

    normalizedPlatformIndex[trimmedPlatform] = normalizedEntries;
    countsByPlatform[trimmedPlatform] = idx;
  }

  if (totalPasswords === 0) {
    throw new Error('platform_index 內沒有任何可用的密碼設定');
  }

  // Optional `shops` array validation
  const normalizedShops = [];
  if (Object.prototype.hasOwnProperty.call(raw, 'shops') && raw.shops !== undefined) {
    if (!Array.isArray(raw.shops)) {
      throw new Error('shops 欄位格式不符：若提供 shops，必須為陣列');
    }
    for (let i = 0; i < raw.shops.length; i++) {
      normalizedShops.push(validateShopRecord(raw.shops[i], `shops[${i}]`));
    }
  }

  // Compute supported v1 platform counts (case-insensitive match)
  const supportedPlatforms = PLATFORM_LIST.map((spec) => {
    let count = 0;
    for (const [key, records] of Object.entries(normalizedPlatformIndex)) {
      if (key.toLowerCase() === spec.key.toLowerCase()) {
        count += Object.keys(records).length;
      }
    }
    return {
      id: spec.id,
      key: spec.key,
      label: spec.label,
      count,
    };
  });

  return {
    version: 1,
    platform_index: normalizedPlatformIndex,
    shops: normalizedShops,
    meta: {
      importedAt: new Date().toISOString(),
      sourceFileName: String(sourceFileName || 'shops_master.json'),
      platforms: Object.keys(normalizedPlatformIndex),
      countsByPlatform,
      supportedPlatforms,
      totalPasswords,
      totalShops: normalizedShops.length,
    },
  };
}
