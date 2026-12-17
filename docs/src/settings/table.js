import { createBookFromEntries } from './book-entries.js';

const columns = {
  platform: ['平台'],
  shop_name: ['店家名稱', '店名'],
  shop_id: ['店家 ID', '店家ID', '店家編號'],
  shop_account: ['店家帳號', '帳號'],
  password: ['報表密碼', '密碼'],
};

function normalizeHeader(value) {
  return value.normalize('NFKC').trim().toLowerCase().replace(/\s+/g, ' ');
}

export function parsePasswordBookTable(header, rows, source, format) {
  if (!header?.some((value) => value.trim())) throw new Error(`${format} 第一列沒有欄位標題`);

  const normalizedHeaders = header.map(normalizeHeader);
  const positions = Object.entries(columns).map(([field, aliases]) => {
    const matchingHeaders = [field, ...aliases].map(normalizeHeader);
    const matches = normalizedHeaders.flatMap((name, index) => matchingHeaders.includes(name) ? [index] : []);
    if (!matches.length) throw new Error(`${format} 缺少「${aliases[0]}」（${field}）欄位`);
    if (matches.length > 1) throw new Error(`${format} 的「${aliases[0]}」（${field}）欄位重複`);
    return [field, matches[0]];
  });

  const entries = [];
  for (const { number, values } of rows) {
    if (values.slice(header.length).some((value) => value.trim())) {
      throw new Error(`${format} 第 ${number} 列的欄位過多`);
    }
    if (!values.some((value) => value.trim())) continue;
    const entry = Object.fromEntries(positions.map(([field, position]) => {
      const value = values[position] ?? '';
      return [field, field === 'password' ? value : value.trim()];
    }));
    if (!entry.platform) throw new Error(`${format} 第 ${number} 列缺少平台`);
    if (!entry.password.trim()) throw new Error(`${format} 第 ${number} 列缺少密碼`);
    entries.push(entry);
  }

  const book = createBookFromEntries(entries, source);
  if (!book) throw new Error(`${format} 內沒有可用的店家密碼設定`);
  return book;
}
