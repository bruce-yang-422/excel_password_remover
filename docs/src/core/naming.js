/**
 * Shop matching and standardized output filename generation.
 *
 * Filename pattern:
 *   {shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.xlsx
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

export function formatTimestamp(date = new Date()) {
  const pad = (n) => String(n).padStart(2, '0');
  const y = date.getFullYear();
  const mo = pad(date.getMonth() + 1);
  const d = pad(date.getDate());
  const h = pad(date.getHours());
  const mi = pad(date.getMinutes());
  const s = pad(date.getSeconds());
  return `${y}${mo}${d}_${h}${mi}${s}`;
}

/**
 * Build a collision-free output filename for the current batch ZIP.
 *
 * @param {object} shop { shop_name, shop_id, shop_account }
 * @param {Set<string>} usedNames Mutated to reserve the generated name
 * @param {Date} [now]
 * @returns {string}
 */
export function buildOutputFilename(shop, usedNames, now = new Date()) {
  const fields = [
    shop.shop_name || 'UNKNOWN',
    shop.shop_id || 'UNKNOWN',
    shop.shop_account || 'UNKNOWN',
  ];
  const base = sanitizeFilenameSegment(fields.join('_'));
  const stamp = formatTimestamp(now);
  const prefix = `${base}_${stamp}`;

  let seq = 1;
  while (seq < 10000) {
    const nn = String(seq).padStart(2, '0');
    const candidate = `${prefix}_${nn}.xlsx`;
    if (!usedNames.has(candidate)) {
      usedNames.add(candidate);
      return candidate;
    }
    seq++;
  }
  throw new Error('同批同名檔案流水號已達上限');
}
