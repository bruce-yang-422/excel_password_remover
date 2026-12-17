import { extractZipEntry, isZipHeader, parseZip } from '../core/zip.js';
import { parsePasswordBookTable } from './table.js';

const packageUrl = 'https://xlsx.invalid/';

function child(element, name) {
  return element && Array.from(element.children).find((item) => item.localName === name);
}

function loadPart(archive, parts, path, rootName) {
  const entry = parts.get(path);
  if (!entry) throw new Error('XLSX 缺少必要的活頁簿資料');
  const bytes = extractZipEntry(archive, entry);
  if (!bytes) throw new Error('請使用無開啟密碼的 XLSX 匯入');
  const xml = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  if (xml.includes('<!DOCTYPE')) throw new Error('XLSX 內含不支援的 XML 格式');
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  if (document.documentElement.localName !== rootName || document.getElementsByTagName('parsererror').length) {
    throw new Error('XLSX 內的 XML 格式有誤');
  }
  return document.documentElement;
}

function relatedPart(source, relationship) {
  const target = relationship?.getAttribute('Target');
  if (!target || relationship.getAttribute('TargetMode') === 'External') {
    throw new Error('XLSX 的工作表連結有誤');
  }
  const resolved = new URL(target, packageUrl + source);
  if (resolved.origin !== new URL(packageUrl).origin || resolved.search || resolved.hash) {
    throw new Error('XLSX 的工作表連結有誤');
  }
  return decodeURIComponent(resolved.pathname.slice(1));
}

function decodeCellText(value) {
  // SpreadsheetML escapes some characters that cannot appear directly in XML.
  return value.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function readRichText(element) {
  return Array.from(element?.children ?? []).map((item) => {
    if (item.localName === 't') return decodeCellText(item.textContent);
    if (item.localName === 'r') return decodeCellText(child(item, 't')?.textContent ?? '');
    return '';
  }).join('');
}

function readCell(cell, sharedStrings, rowNumber) {
  const type = cell.getAttribute('t');
  if (type === 'inlineStr') return readRichText(child(cell, 'is'));
  const value = child(cell, 'v')?.textContent ?? '';
  if (type === 's') {
    if (/^\d+$/.test(value) && Number(value) < sharedStrings.length) return sharedStrings[Number(value)];
    throw new Error(`XLSX 第 ${rowNumber} 列的文字索引有誤`);
  }
  if (type === 'e' || (!value && child(cell, 'f'))) {
    throw new Error(`XLSX 第 ${rowNumber} 列有無法讀取的儲存格，請填入實際文字或值`);
  }
  return type === 'str' ? decodeCellText(value) : value;
}

function readRow(row, number, sharedStrings) {
  const values = [];
  let column = 0;
  for (const cell of row.children) {
    if (cell.localName !== 'c') continue;
    const reference = cell.getAttribute('r');
    if (reference) {
      const match = /^([A-Z]{1,3})[1-9]\d*$/.exec(reference);
      if (!match) throw new Error(`XLSX 第 ${number} 列的儲存格位置有誤`);
      column = 0;
      for (const letter of match[1]) column = column * 26 + letter.charCodeAt(0) - 64;
      column--;
    }
    const value = readCell(cell, sharedStrings, number);
    if (value) values[column] = value;
    column++;
  }
  return { number, values };
}

export function parsePasswordBookXlsx(bytes, source) {
  if (!isZipHeader(bytes)) throw new Error('請使用未加密的 .xlsx 活頁簿');
  const archive = parseZip(bytes);
  const parts = new Map(archive.entries.map((entry) => [entry.filename, entry]));
  const root = loadPart(archive, parts, '_rels/.rels', 'Relationships');
  const officeDocument = Array.from(root.children).find((rel) => rel.getAttribute('Type')?.endsWith('/officeDocument'));
  const workbookPath = relatedPart('', officeDocument);
  const workbook = loadPart(archive, parts, workbookPath, 'workbook');
  const split = workbookPath.lastIndexOf('/') + 1;
  const relationsPath = `${workbookPath.slice(0, split)}_rels/${workbookPath.slice(split)}.rels`;
  const relations = Array.from(loadPart(archive, parts, relationsPath, 'Relationships').children);
  const sheets = Array.from(child(workbook, 'sheets')?.children ?? []);
  const sheetRelation = sheets.map((sheet) => {
    const relationshipId = Array.from(sheet.attributes).find((attribute) => attribute.localName === 'id')?.value;
    return relations.find((rel) => rel.getAttribute('Id') === relationshipId);
  }).find((rel) => rel?.getAttribute('Type')?.endsWith('/worksheet'));
  if (!sheetRelation) throw new Error('XLSX 找不到可匯入的工作表');
  const worksheet = loadPart(archive, parts, relatedPart(workbookPath, sheetRelation), 'worksheet');
  const stringRelation = relations.find((rel) => rel.getAttribute('Type')?.endsWith('/sharedStrings'));
  const sharedStrings = stringRelation
    ? Array.from(loadPart(archive, parts, relatedPart(workbookPath, stringRelation), 'sst').children)
      .filter((item) => item.localName === 'si').map(readRichText)
    : [];

  let rowNumber = 0;
  const rows = [];
  for (const row of child(worksheet, 'sheetData')?.children ?? []) {
    if (row.localName !== 'row') continue;
    rowNumber = Number(row.getAttribute('r')) || rowNumber + 1;
    rows.push(readRow(row, rowNumber, sharedStrings));
  }
  const firstRow = rows.shift();
  return parsePasswordBookTable(firstRow?.number === 1 ? firstRow.values : null, rows, source, 'XLSX');
}
