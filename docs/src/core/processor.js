/**
 * Platform-specific report processors shared by Web PWA and Browser Extension.
 */

import { decryptXlsx, inspectXlsx } from './excel-decrypt.js';
import {
  buildOutputFilename,
  extractBaseName,
  getExtension,
  matchShopFromFilenames,
} from './naming.js';
import { validateInputFile } from './platforms.js';
import { extractZipEntry, parseZip } from './zip.js';

function orderPasswordEntries(passwordEntries, hintedShop) {
  if (!hintedShop) return passwordEntries;
  const preferred = [];
  const rest = [];
  for (const entry of passwordEntries) {
    if (
      entry.shop.shop_id === hintedShop.shop_id &&
      entry.shop.shop_account === hintedShop.shop_account &&
      entry.shop.shop_name === hintedShop.shop_name
    ) {
      preferred.push(entry);
    } else {
      rest.push(entry);
    }
  }
  return [...preferred, ...rest];
}

function isIgnoredZipEntry(entry) {
  if (entry.isDirectory) return true;
  const normalized = entry.filename.replace(/\\/g, '/');
  if (normalized.startsWith('__MACOSX/') || normalized.includes('/__MACOSX/')) {
    return true;
  }
  const base = extractBaseName(normalized);
  if (base.startsWith('._')) return true;
  return false;
}

/**
 * Process a single uploaded file according to the selected platform.
 *
 * @param {object} params
 * @param {'shopee'|'etmall'} params.platformId
 * @param {string} params.filename
 * @param {Uint8Array} params.bytes
 * @param {Array<{ password: string, shop: { shop_name: string, shop_id: string, shop_account: string } }>} params.passwordEntries
 * @param {Set<string>} params.usedOutputNames
 * @param {Date} [params.now]
 * @returns {{
 *   outputs: Array<{ sourceLabel: string, outputName: string, shop: object, data: Uint8Array, encryptionFormat: string }>,
 *   errors: Array<{ sourceLabel: string, code: string, reason: string }>,
 * }}
 */
export function processReportFile({
  platformId,
  filename,
  bytes,
  passwordEntries,
  usedOutputNames,
  now = new Date(),
}) {
  const validation = validateInputFile(platformId, filename, bytes.subarray(0, 8));
  if (!validation.valid) {
    return {
      outputs: [],
      errors: [{ sourceLabel: filename, code: validation.code, reason: validation.reason }],
    };
  }

  if (!passwordEntries || passwordEntries.length === 0) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: 'NO_PLATFORM_PASSWORDS',
          reason: `密碼本中沒有此平台（${platformId === 'shopee' ? '蝦皮' : '東森'}）的密碼設定`,
        },
      ],
    };
  }

  if (platformId === 'shopee') {
    return processShopeeFile({ filename, bytes, passwordEntries, usedOutputNames, now });
  }
  if (platformId === 'etmall') {
    return processEtmallFile({ filename, bytes, passwordEntries, usedOutputNames, now });
  }

  return {
    outputs: [],
    errors: [{ sourceLabel: filename, code: 'UNKNOWN_PLATFORM', reason: '未支援的平台' }],
  };
}

function processShopeeFile({ filename, bytes, passwordEntries, usedOutputNames, now }) {
  const shops = passwordEntries.map((e) => e.shop);
  const hintedShop = matchShopFromFilenames(shops, filename);
  const orderedEntries = orderPasswordEntries(passwordEntries, hintedShop);
  const passwordToShop = new Map(orderedEntries.map((e) => [e.password, e.shop]));

  try {
    const result = decryptXlsx(
      bytes,
      orderedEntries.map((e) => e.password)
    );

    const shop = result.wasEncrypted ? passwordToShop.get(result.password) : hintedShop;
    if (!shop) {
      return {
        outputs: [],
        errors: [
          {
            sourceLabel: filename,
            code: 'SHOP_UNKNOWN',
            reason: '檔案未加密，且無法從檔名或密碼本確認唯一店家',
          },
        ],
      };
    }

    const outputName = buildOutputFilename(shop, usedOutputNames, now);
    return {
      outputs: [
        {
          sourceLabel: filename,
          outputName,
          shop,
          data: result.data,
          encryptionFormat: result.encryptionFormat,
        },
      ],
      errors: [],
    };
  } catch (err) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: err.code || 'DECRYPT_ERROR',
          reason: err.message || '蝦皮報表解密失敗',
        },
      ],
    };
  }
}

function processEtmallFile({ filename, bytes, passwordEntries, usedOutputNames, now }) {
  let archive;
  try {
    archive = parseZip(bytes);
  } catch (err) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: 'CORRUPT_ZIP',
          reason: err.message || 'ZIP 檔案損壞，無法讀取',
        },
      ],
    };
  }

  const candidateFiles = archive.entries.filter((e) => !isIgnoredZipEntry(e));
  const xlsxEntries = candidateFiles.filter((e) => getExtension(e.filename) === '.xlsx');
  const xlsEntries = candidateFiles.filter((e) => getExtension(e.filename) === '.xls');

  if (xlsxEntries.length === 0) {
    const reason =
      xlsEntries.length > 0
        ? 'ZIP 壓縮檔內只有舊版 .xls 檔案，沒有 .xlsx（第一版僅支援 .xlsx）'
        : 'ZIP 壓縮檔內找不到任何 .xlsx 報表';
    return {
      outputs: [],
      errors: [{ sourceLabel: filename, code: 'NO_XLSX_IN_ZIP', reason }],
    };
  }

  const encryptedEntries = xlsxEntries.filter((e) => e.isEncrypted);
  if (encryptedEntries.length === 0) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: 'UNENCRYPTED_ZIP',
          reason: '此 ZIP 未設定密碼，東森路線僅處理帶密碼的 .zip 報表',
        },
      ],
    };
  }

  const shops = passwordEntries.map((e) => e.shop);
  const hintedShop = matchShopFromFilenames(
    shops,
    filename,
    ...xlsxEntries.map((e) => extractBaseName(e.filename))
  );
  const orderedEntries = orderPasswordEntries(passwordEntries, hintedShop);

  // Find the password that successfully decrypts all encrypted .xlsx members
  let matchedShop = null;
  let extractedItems = null;
  let encryptionType = encryptedEntries[0].encryptionType;

  for (const entry of orderedEntries) {
    try {
      // Test first encrypted entry quickly before extracting all entries
      const firstData = extractZipEntry(archive, encryptedEntries[0], entry.password);
      if (!firstData) continue;

      const items = [];
      let allOk = true;
      for (const zipEntry of xlsxEntries) {
        if (zipEntry === encryptedEntries[0]) {
          items.push({ zipEntry, data: firstData });
          continue;
        }
        const data = extractZipEntry(archive, zipEntry, zipEntry.isEncrypted ? entry.password : null);
        if (!data) {
          allOk = false;
          break;
        }
        items.push({ zipEntry, data });
      }

      if (allOk) {
        matchedShop = entry.shop;
        extractedItems = items;
        break;
      }
    } catch (err) {
      return {
        outputs: [],
        errors: [
          {
            sourceLabel: filename,
            code: 'ZIP_EXTRACT_ERROR',
            reason: err.message || 'ZIP 解壓縮時發生錯誤',
          },
        ],
      };
    }
  }

  if (!matchedShop || !extractedItems) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: 'WRONG_PASSWORD',
          reason: '密碼本中沒有相符的東森 ZIP 解壓密碼',
        },
      ],
    };
  }

  const outputs = [];
  const errors = [];

  for (const { zipEntry, data } of extractedItems) {
    const innerBaseName = extractBaseName(zipEntry.filename);
    const sourceLabel = `${filename} / ${innerBaseName}`;
    try {
      const inspected = inspectXlsx(data);
      if (inspected.encrypted) {
        errors.push({
          sourceLabel,
          code: 'INNER_XLSX_ENCRYPTED',
          reason: '內層 Excel 設有開啟密碼，超出東森本次處理規格',
        });
        continue;
      }
      if (inspected.format !== 'plain') {
        errors.push({
          sourceLabel,
          code: 'CORRUPT_INNER_XLSX',
          reason: '內層 Excel 檔案損壞或不是有效的 .xlsx 格式',
        });
        continue;
      }

      const outputName = buildOutputFilename(matchedShop, usedOutputNames, now);
      outputs.push({
        sourceLabel,
        outputName,
        shop: matchedShop,
        data,
        encryptionFormat: encryptionType,
      });
    } catch (err) {
      errors.push({
        sourceLabel,
        code: 'INNER_XLSX_ERROR',
        reason: err.message || '內層 Excel 檢查失敗',
      });
    }
  }

  return { outputs, errors };
}
