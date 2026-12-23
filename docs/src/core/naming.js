/**
 * Shop matching and standardized output filename generation.
 *
 * Batch filename pattern:
 *   {shop_name}_{shop_id}_{shop_account}_{NN}_{YYYYMMDD_HHMM}_{id}.{ext}
 */

const ILLEGAL_FILENAME_CHARS = /[<>:"/\\|?*\x00-\x1f ]/g;

export function sanitizeFilenameSegment(value) {
  return String(value ?? '').replace(ILLEGAL_FILENAME_CHARS, '_');
}

export function extractBaseName(pathStr) {
  const normalized = String(pathStr || '').replace(/\\/g, '/');
  const idx = normalized.lastIndexOf('/');
  return idx >= 0 ? normalized.slice(idx + 1) : normalized;
}

export function getExtension(filename) {
  const base = extractBaseName(filename);
  const dot = base.lastIndexOf('.');
  return dot > 0 ? base.slice(dot).toLowerCase() : '';
}

function uniqueShops(shops) {
  const byKey = new Map();
  for (const shop of shops) {
    if (!shop) continue;
    const key = `${shop.shop_name}\0${shop.shop_id}\0${shop.shop_account}`;
    if (!byKey.has(key)) {
      byKey.set(key, shop);
    }
  }
  return Array.from(byKey.values());
}

/**
 * Match a unique shop from candidate shops using filenames:
 * 1. Unique match on shop_account (case-insensitive substring)
 * 2. Unique match on shop_name (case-insensitive substring)
 * 3. Single unique shop in the platform
 * Otherwise returns null.
 */
export function matchShopFromFilenames(candidates, ...filenames) {
  const shops = uniqueShops(candidates);
  if (shops.length === 0) return null;

  const lowerNames = filenames
    .filter(Boolean)
    .map((name) => String(name).toLowerCase());

  for (const field of ['shop_account', 'shop_name']) {
    const matches = shops.filter((shop) => {
      const value = String(shop[field] || '').trim();
      if (!value) return false;
      const lowerVal = value.toLowerCase();
      return lowerNames.some((fname) => fname.includes(lowerVal));
    });
    if (matches.length === 1) {
      return matches[0];
    }
    if (matches.length > 1) {
      return null; // Ambiguous match
    }
  }

  return shops.length === 1 ? shops[0] : null;
}

export function formatTimestamp(date = new Date(), includeSeconds = true) {
  const pad = (n) => String(n).padStart(2, '0');
  const y = date.getFullYear();
  const mo = pad(date.getMonth() + 1);
  const d = pad(date.getDate());
  const h = pad(date.getHours());
  const mi = pad(date.getMinutes());
  const s = pad(date.getSeconds());
  return `${y}${mo}${d}_${h}${mi}${includeSeconds ? s : ''}`;
}

function buildUniqueFilename(fields, usedNames, now, extension, batchSuffix) {
  const base = sanitizeFilenameSegment(fields.join('_'));
  const prefix = batchSuffix ? base : `${base}_${formatTimestamp(now)}`;
  const normalizedExt = String(extension || '.xlsx').toLowerCase();
  const ext = normalizedExt.startsWith('.') ? normalizedExt : `.${normalizedExt}`;
  const suffix = batchSuffix ? `_${batchSuffix}${ext}` : ext;

  let seq = 1;
  while (seq < 10000) {
    const nn = String(seq).padStart(2, '0');
    const candidate = `${prefix}_${nn}${suffix}`;
    if (!usedNames.has(candidate)) {
      usedNames.add(candidate);
      return candidate;
    }
    seq++;
  }
  throw new Error('同批同名檔案流水號已達上限');
}

/**
 * Build a unique report filename from the shop details and optional category.
 *
 * @param {object} shop { shop_name, shop_id, shop_account }
 * @param {Set<string>} usedNames Mutated to reserve the generated name
 * @param {Date} [now]
 * @param {'.xls'|'.xlsx'} [extension]
 * @param {string} [category]
 * @param {string} [batchSuffix]
 * @returns {string}
 */
export function buildOutputFilename(shop, usedNames, now = new Date(), extension = '.xlsx', category = '', batchSuffix) {
  const fields = [
    shop.shop_name || 'UNKNOWN',
    shop.shop_id || 'UNKNOWN',
    shop.shop_account || 'UNKNOWN',
  ];
  if (category) fields.push(category);
  return buildUniqueFilename(fields, usedNames, now, extension, batchSuffix);
}

export function getMomoCategory(filename) {
  const name = extractBaseName(filename);
  const stem = name.slice(0, name.length - getExtension(name).length);
  const [first, second] = stem.split('_');
  if (second === undefined || /^C\d+$/.test(first)) return first;
  return `${first}_${second}`;
}

/**
 * Build a unique ETMall filename from the channel and report type.
 *
 * @param {object} shop { shop_name, shop_id, shop_account }
 * @param {Set<string>} usedNames Mutated to reserve the generated name
 * @param {Date} [now]
 * @param {'.xls'|'.xlsx'} [extension]
 * @param {string} [dataType]
 * @param {string} [batchSuffix]
 * @returns {string}
 */
export function buildEtmallOutputFilename(
  shop,
  usedNames,
  now = new Date(),
  extension = '.xls',
  dataType = '訂單明細',
  batchSuffix
) {
  const fields = [
    shop.shop_name || '東森購物',
    dataType || '訂單明細',
  ];
  return buildUniqueFilename(fields, usedNames, now, extension, batchSuffix);
}
