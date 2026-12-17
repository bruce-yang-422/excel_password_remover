/**
 * Report processing Web Worker.
 *
 * Receives a single batch for one platform together with ONLY that platform's
 * password entries, processes files sequentially, reports per-file status,
 * supports mid-batch cancellation, and packs all successful .xlsx outputs into
 * an unencrypted ZIP (Store mode) transferred back as an ArrayBuffer.
 */

import { createStoreZip, processReportFile } from './core/index.js';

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
  const usedOutputNames = new Set();
  const packagedFiles = [];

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

      const { outputs, errors } = processReportFile({
        platformId,
        filename: item.name,
        bytes,
        passwordEntries,
        usedOutputNames,
        now: new Date(),
      });

      const outputSummaries = [];
      for (const out of outputs) {
        packagedFiles.push({
          name: out.outputName,
          data: out.data,
          date: new Date(),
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

  let zipBuffer = null;
  if (packagedFiles.length > 0) {
    const zipBytes = createStoreZip(packagedFiles);
    // Copy into standalone ArrayBuffer for zero-copy transfer
    zipBuffer = zipBytes.buffer.slice(
      zipBytes.byteOffset,
      zipBytes.byteOffset + zipBytes.byteLength
    );
  }
  // Release worker-side references immediately
  packagedFiles.length = 0;

  const durationMs = Math.round(performance.now() - startedAt);
  const transferList = zipBuffer ? [zipBuffer] : [];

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
      zipBuffer,
    },
    transferList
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
