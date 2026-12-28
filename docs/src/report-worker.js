/**
 * Report processing Web Worker.
 *
 * Receives a single batch for one platform together with ONLY that platform's
 * password entries, processes files sequentially, reports per-file status,
 * supports mid-batch cancellation, and transfers downloadable Excel outputs.
 */

import { formatTimestamp, getExtension, processReportFile } from './core/index.js';
import { sha256 } from './core/crypto.js';

let activeBatchId = null;
let cancelRequested = false;

function yieldToEventLoop() {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

async function runBatch(message) {
  const { batchId, platformId, passwordEntries, files } = message;
  activeBatchId = batchId;
  cancelRequested = false;

  const startedAt = performance.now();
  const batchTimestamp = formatTimestamp(new Date(), false);
  const digest = sha256(crypto.getRandomValues(new Uint8Array(16)));
  const batchHash = Array.from(digest.subarray(0, 4), (byte) => byte.toString(16).padStart(2, '0'))
    .join('').slice(0, 7);
  const batchSuffix = `${batchTimestamp}_${batchHash}`;
  const usedOutputNames = new Set();
  const downloads = [];

  let succeededOutputs = 0;
  let failedEntries = 0;
  let cancelledFiles = 0;

  for (let i = 0; i < files.length; i++) {
    // Yield so incoming CANCEL_BATCH messages can be handled between files
    await yieldToEventLoop();

    if (cancelRequested) {
      cancelledFiles = files.length - i;
      for (let j = i; j < files.length; j++) {
        self.postMessage({
          type: 'FILE_CANCELLED',
          batchId,
          fileId: files[j].id,
        });
      }
      break;
    }

    const item = files[i];
    self.postMessage({
      type: 'FILE_START',
      batchId,
      fileId: item.id,
      index: i,
      total: files.length,
    });

    try {
      const arrayBuffer = await item.file.arrayBuffer();
      const bytes = new Uint8Array(arrayBuffer);
      const converter = getExtension(item.name) === '.xls' ? await import('./core/xls-to-xlsx.js') : null;

      const { outputs, errors } = processReportFile({
        platformId,
        filename: item.name,
        bytes,
        passwordEntries,
        usedOutputNames,
        batchSuffix,
        convertXlsToXlsx: converter?.convertXlsToXlsx,
      });

      const outputSummaries = [];
      for (const out of outputs) {
        // Transfer only the report bytes, including when data is a view of a larger buffer.
        const { buffer, byteOffset, byteLength } = out.data;
        const downloadBuffer = byteOffset === 0 && byteLength === buffer.byteLength
          ? buffer
          : buffer.slice(byteOffset, byteOffset + byteLength);
        downloads.push({
          name: out.outputName,
          buffer: downloadBuffer,
        });
        outputSummaries.push({
          sourceLabel: out.sourceLabel,
          outputName: out.outputName,
          shopName: out.shop.shop_name,
          shopId: out.shop.shop_id,
          shopAccount: out.shop.shop_account,
          size: out.data.byteLength,
          encryptionFormat: out.encryptionFormat,
        });
      }

      succeededOutputs += outputs.length;
      failedEntries += errors.length;

      let status = 'failed';
      if (outputs.length > 0 && errors.length === 0) {
        status = 'success';
      } else if (outputs.length > 0 && errors.length > 0) {
        status = 'partial';
      }

      self.postMessage({
        type: 'FILE_RESULT',
        batchId,
        fileId: item.id,
        status,
        outputs: outputSummaries,
        errors,
      });
    } catch (err) {
      failedEntries += 1;
      self.postMessage({
        type: 'FILE_RESULT',
        batchId,
        fileId: item.id,
        status: 'failed',
        outputs: [],
        errors: [
          {
            sourceLabel: item.name,
            code: 'UNEXPECTED_ERROR',
            reason: err && err.message ? err.message : '處理檔案時發生未預期的錯誤',
          },
        ],
      });
    }
  }

  const durationMs = Math.round(performance.now() - startedAt);

  self.postMessage(
    {
      type: 'BATCH_COMPLETE',
      batchId,
      cancelled: cancelRequested,
      durationMs,
      totalFiles: files.length,
      succeededOutputs,
      failedEntries,
      cancelledFiles,
      downloads,
    },
    downloads.map(({ buffer }) => buffer)
  );

  if (activeBatchId === batchId) {
    activeBatchId = null;
    cancelRequested = false;
  }
}

self.addEventListener('message', (event) => {
  const msg = event.data;
  if (!msg || typeof msg !== 'object') return;

  if (msg.type === 'START_BATCH') {
    runBatch(msg);
  } else if (msg.type === 'CANCEL_BATCH') {
    if (!msg.batchId || msg.batchId === activeBatchId) {
      cancelRequested = true;
    }
  }
});
