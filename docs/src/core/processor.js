/**
 * Platform-specific report processors shared by Web PWA and Browser Extension.
 */

import { decryptXlsx, inspectXlsx } from './excel-decrypt.js';
import {
  buildEtmallOutputFilename,
  buildOutputFilename,
  extractBaseName,
  getExtension,
  getMomoCategory,
  matchShopFromFilenames,
} from './naming.js';
import { getPlatformSpec, validateInputFile } from './platforms.js';
import { inspectXls } from './xls.js';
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
 * @param {string} params.platformId
 * @param {string} params.filename
 * @param {Uint8Array} params.bytes
 * @param {Array<{ password: string, shop: { shop_name: string, shop_id: string, shop_account: string } }>} params.passwordEntries
 * @param {Set<string>} params.usedOutputNames
 * @param {Date} [params.now]
 * @param {string} [params.batchSuffix]
 * @param {(data: Uint8Array) => Uint8Array} [params.convertXlsToXlsx] Conversion for a standalone .xls input.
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
  batchSuffix,
  convertXlsToXlsx,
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
          reason: `密碼本中沒有「${getPlatformSpec(platformId).label}」的密碼設定`,
        },
      ],
    };
  }

  const platform = getPlatformSpec(platformId);
  const params = { platform, filename, bytes, passwordEntries, usedOutputNames, now, batchSuffix };
  return getExtension(filename) === '.zip'
    ? processZipFile(params)
    : processWorkbook({ ...params, convertXlsToXlsx });
}

function processWorkbook({ platform, filename, bytes, passwordEntries, usedOutputNames, now, batchSuffix,
  sourceLabel = filename, archiveName, archiveShop, archiveEncryption, convertXlsToXlsx }) {
  const shops = passwordEntries.map((e) => e.shop);
  const hintedShop = archiveShop || matchShopFromFilenames(shops, filename, archiveName);
  const orderedEntries = orderPasswordEntries(passwordEntries, hintedShop);
  const passwordToShop = new Map(orderedEntries.map((e) => [e.password, e.shop]));

  try {
    const extension = getExtension(filename);
    let result;
    if (extension === '.xls') {
      const inspected = inspectXls(bytes);
      if (inspected.encrypted) {
        throw Object.assign(new Error('此舊版 .xls 有開啟密碼，請使用 Python／Windows 版解密'), { code: 'ENCRYPTED_XLS' });
      }
      if (inspected.format !== 'plain') throw new Error('檔案不是有效的 .xls 或已損壞');
      result = { data: bytes, wasEncrypted: false };
    } else {
      result = decryptXlsx(bytes, orderedEntries.map((e) => e.password));
    }

    const shop = result.wasEncrypted ? passwordToShop.get(result.password) : hintedShop;
    if (!shop) {
      return {
        outputs: [],
        errors: [
          {
            sourceLabel,
            code: 'SHOP_UNKNOWN',
            reason: '檔案未加密，且無法從檔名或密碼本確認唯一店家',
          },
        ],
      };
    }

    const category = platform.id === 'momo' ? getMomoCategory(filename) : '';
    const shouldConvert = extension === '.xls' && convertXlsToXlsx;
    const data = shouldConvert ? convertXlsToXlsx(result.data) : result.data;
    const outputExtension = shouldConvert ? '.xlsx' : extension;
    const outputName = buildOutputFilename(shop, usedOutputNames, now, outputExtension, category, batchSuffix);
    return {
      outputs: [
        {
          sourceLabel,
          outputName,
          shop,
          data,
          encryptionFormat: archiveEncryption || result.encryptionFormat || 'none',
        },
      ],
      errors: [],
    };
  } catch (err) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel,
          code: err.code || 'DECRYPT_ERROR',
          reason: err.message || `${platform.label}報表處理失敗`,
        },
      ],
    };
  }
}

function processZipFile({ platform, filename, bytes, passwordEntries, usedOutputNames, now, batchSuffix }) {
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

  const excelEntries = archive.entries.filter((entry) => {
    const extension = getExtension(entry.filename);
    return !isIgnoredZipEntry(entry) && (extension === '.xls' || extension === '.xlsx');
  });

  if (excelEntries.length === 0) {
    return {
      outputs: [],
      errors: [{ sourceLabel: filename, code: 'NO_EXCEL_IN_ZIP', reason: 'ZIP 壓縮檔內找不到 .xls 或 .xlsx 報表' }],
    };
  }

  const firstEncrypted = excelEntries.find((entry) => entry.isEncrypted);
  if (!firstEncrypted && platform.id === 'etmall') {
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
    ...excelEntries.map((e) => extractBaseName(e.filename))
  );
  const orderedEntries = firstEncrypted ? orderPasswordEntries(passwordEntries, hintedShop) : [{ password: null, shop: null }];

  // Use the password that opens the report members to identify the shop.
  let matchedShop = null;
  let extractedItems = null;
  const encryptionType = firstEncrypted?.encryptionType;

  for (const entry of orderedEntries) {
    try {
      // Test first encrypted entry quickly before extracting all entries
      const firstData = firstEncrypted ? extractZipEntry(archive, firstEncrypted, entry.password) : null;
      if (firstEncrypted && !firstData) continue;

      const items = [];
      let allOk = true;
      for (const zipEntry of excelEntries) {
        if (zipEntry === firstEncrypted) {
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

  if (!extractedItems) {
    return {
      outputs: [],
      errors: [
        {
          sourceLabel: filename,
          code: 'WRONG_PASSWORD',
          reason: `密碼本中沒有相符的${platform.label} ZIP 解壓密碼`,
        },
      ],
    };
  }

  const outputs = [];
  const errors = [];

  for (const { zipEntry, data } of extractedItems) {
    const innerBaseName = extractBaseName(zipEntry.filename);
    const sourceLabel = `${filename} / ${innerBaseName}`;
    if (platform.id !== 'etmall') {
      const result = processWorkbook({
        platform, filename: innerBaseName, bytes: data, passwordEntries, usedOutputNames, now, batchSuffix,
        sourceLabel, archiveName: filename, archiveShop: matchedShop, archiveEncryption: encryptionType,
      });
      outputs.push(...result.outputs);
      errors.push(...result.errors);
      continue;
    }
    const extension = getExtension(innerBaseName);
    const format = extension === '.xls' ? 'XLS' : 'XLSX';
    try {
      const inspected = extension === '.xls' ? inspectXls(data) : inspectXlsx(data);
      if (inspected.encrypted) {
        errors.push({
          sourceLabel,
          code: `INNER_${format}_ENCRYPTED`,
          reason: '內層 Excel 設有開啟密碼，超出東森本次處理規格',
        });
        continue;
      }
      if (inspected.format !== 'plain') {
        errors.push({
          sourceLabel,
          code: `CORRUPT_INNER_${format}`,
          reason: `內層 Excel 檔案損壞或不是有效的 ${extension} 格式`,
        });
        continue;
      }

      const outputName = buildEtmallOutputFilename(matchedShop, usedOutputNames, now, extension, undefined, batchSuffix);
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
        code: `INNER_${format}_ERROR`,
        reason: err.message || '內層 Excel 檢查失敗',
      });
    }
  }

  return { outputs, errors };
}
