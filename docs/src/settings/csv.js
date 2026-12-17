import { createBookFromEntries } from './book-entries.js';

const columns = {
  platform: ['platform', '平台'],
  shop_name: ['shop_name', '店家名稱', '店名'],
  shop_id: ['shop_id', '店家編號', '店家 id'],
  shop_account: ['shop_account', '店家帳號', '帳號'],
  password: ['password', '報表密碼', '密碼'],
};

function parseCsvRows(text) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  let closedQuote = false;

  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    if (quoted) {
      if (char === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (char === '"') {
        quoted = false;
        closedQuote = true;
      } else {
        field += char;
      }
    } else if (char === ',' || char === '\r' || char === '\n') {
      row.push(field);
      field = '';
      closedQuote = false;
      if (char !== ',') {
        rows.push(row);
        row = [];
        if (char === '\r' && text[i + 1] === '\n') i++;
      }
    } else if (char === '"' && !field && !closedQuote) {
      quoted = true;
    } else if (closedQuote || char === '"') {
      throw new Error(`CSV 第 ${rows.length + 1} 列的引號格式有誤`);
    } else {
      field += char;
    }
  }
  if (quoted) throw new Error('CSV 有尚未結束的引號欄位');
  if (row.length || field || closedQuote) rows.push([...row, field]);
  return rows;
}

export function parsePasswordBookCsv(text, source) {
  const [header, ...rows] = parseCsvRows(text.replace(/^\uFEFF/, ''));
  if (!header) throw new Error('CSV 檔案沒有欄位標題');

  const normalizedHeaders = header.map((name) => name.trim().toLowerCase());
  const positions = Object.entries(columns).map(([field, aliases]) => {
    const index = normalizedHeaders.findIndex((name) => aliases.includes(name));
    if (index === -1) throw new Error(`CSV 缺少 ${field} 欄位`);
    return [field, index];
  });
  const entries = [];
  for (const [index, row] of rows.entries()) {
    if (row.length > header.length) throw new Error(`CSV 第 ${index + 2} 列的欄位過多`);
    if (row.every((value) => !value.trim())) continue;
    const entry = Object.fromEntries(positions.map(([field, position]) => {
      const value = row[position] ?? '';
      return [field, field === 'password' ? value : value.trim()];
    }));
    if (!entry.platform) throw new Error(`CSV 第 ${index + 2} 列缺少平台`);
    if (!entry.password.trim()) throw new Error(`CSV 第 ${index + 2} 列缺少密碼`);
    entries.push(entry);
  }

  const book = createBookFromEntries(entries, source);
  if (!book) throw new Error('CSV 內沒有可用的店家密碼設定');
  return book;
}
