/**
 * Shared Core Public API for Excel Password Remover (PWA & Browser Extension).
 */

export { isCfbfHeader, readCfbfStreams } from './cfbf.js';
export { decryptXlsx, inspectXlsx, isPlainOoxml } from './excel-decrypt.js';
export { inspectXls } from './xls.js';
export {
  buildEtmallOutputFilename,
  buildOutputFilename,
  extractBaseName,
  formatTimestamp,
  getExtension,
  matchShopFromFilenames,
  sanitizeFilenameSegment,
} from './naming.js';
export {
  PLATFORMS,
  PLATFORM_LIST,
  getPlatformPasswordEntries,
  getPlatformSpec,
  validateInputFile,
} from './platforms.js';
export { processReportFile } from './processor.js';
export { createStoreZip, extractZipEntry, isZipHeader, parseZip } from './zip.js';
