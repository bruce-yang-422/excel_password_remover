import { parsePasswordBookTable } from './table.js';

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
  return parsePasswordBookTable(
    header,
    rows.map((values, index) => ({ number: index + 2, values })),
    source,
    'CSV'
  );
}
