import { read, set_cptable, write } from '../vendor/sheetjs/xlsx.mjs';
import * as codepages from '../vendor/sheetjs/cpexcel.full.mjs';
import { isPlainOoxml } from './excel-decrypt.js';

set_cptable(codepages);

export function convertXlsToXlsx(data) {
  // Some platforms already save OOXML with an .xls extension.
  if (isPlainOoxml(data)) return data;

  try {
    const workbook = read(data, { cellNF: true, cellStyles: true });
    const buffer = write(workbook, {
      type: 'array',
      bookType: 'xlsx',
      cellStyles: true,
      compression: true,
    });
    return new Uint8Array(buffer);
  } catch {
    throw Object.assign(new Error('無法將 .xls 轉成 .xlsx'), { code: 'XLS_CONVERSION_FAILED' });
  }
}
