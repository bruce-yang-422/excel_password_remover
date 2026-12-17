import { getPlatformSpec } from '../core/platforms.js';
import { normalizePasswordBook } from './schema.js';

const shopFields = ['shop_name', 'shop_id', 'shop_account'];

export function normalizePlatformName(value) {
  return getPlatformSpec(value)?.key || String(value || '').trim();
}

export function getBookEntries(book) {
  return Object.entries(book?.platform_index ?? {}).flatMap(([platform, entries]) =>
    Object.entries(entries).map(([password, shop]) => ({ platform, password, ...shop }))
  );
}

export function createBookFromEntries(entries, source) {
  if (!entries.length) return null;
  const platformIndex = Object.create(null);
  const platforms = new Map();
  const shops = new Map();

  for (const [index, entry] of entries.entries()) {
    const platform = normalizePlatformName(entry.platform);
    const identity = platform.toLowerCase();
    if (!platform || !entry.password?.trim()) {
      throw new Error(`第 ${index + 1} 筆設定缺少平台或密碼`);
    }
    if (!platforms.has(identity)) platforms.set(identity, platform);
    const platformKey = platforms.get(identity);
    const shop = Object.fromEntries(shopFields.map((field) => [field, String(entry[field] ?? '').trim()]));
    const passwords = platformIndex[platformKey] ??= Object.create(null);
    const existing = passwords[entry.password];
    if (existing && shopFields.some((field) => existing[field] !== shop[field])) {
      throw new Error(`第 ${index + 1} 筆設定與同平台其他店家共用密碼，無法確認店家`);
    }
    passwords[entry.password] = shop;
    shops.set(JSON.stringify(shop), shop);
  }

  return normalizePasswordBook({ platform_index: platformIndex, shops: [...shops.values()] }, source);
}
