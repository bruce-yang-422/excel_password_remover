/**
 * Main UI controller for Excel Password Remover PWA.
 */

import {
  PLATFORMS,
  PLATFORM_LIST,
  getPlatformPasswordEntries,
  getPlatformSpec,
  validateInputFile,
} from '../core/platforms.js';
import {
  clearPasswordBook,
  loadPasswordBook,
  parseAndValidatePasswordBook,
  savePasswordBook,
} from '../settings/index.js';
import { initPwaController } from './pwa.js';

// ---------------------------------------------------------------------------
// DOM references
// ---------------------------------------------------------------------------

const el = {
  offlineBadge: document.getElementById('offline-badge'),
  offlineBadgeText: document.getElementById('offline-badge-text'),
  installPwaBtn: document.getElementById('install-pwa-btn'),
  updateBanner: document.getElementById('update-banner'),
  updateBannerTitle: document.getElementById('update-banner-title'),
  updateBannerDesc: document.getElementById('update-banner-desc'),
  reloadAppBtn: document.getElementById('reload-app-btn'),
  dismissUpdateBtn: document.getElementById('dismiss-update-btn'),

  bookStatusTag: document.getElementById('book-status-tag'),
  bookFileInput: document.getElementById('book-file-input'),
  importBookBtn: document.getElementById('import-book-btn'),
  clearBookBtn: document.getElementById('clear-book-btn'),
  bookEmptyHint: document.getElementById('book-empty-hint'),
  bookSummary: document.getElementById('book-summary'),
  bookLoadedAt: document.getElementById('book-loaded-at'),
  bookSourceName: document.getElementById('book-source-name'),
  bookPlatformsList: document.getElementById('book-platforms-list'),
  bookFeedback: document.getElementById('book-feedback'),

  tabButtons: Array.from(document.querySelectorAll('.tab-btn')),
  tabCountShopee: document.getElementById('tab-count-shopee'),
  tabCountEtmall: document.getElementById('tab-count-etmall'),
  platformRuleText: document.getElementById('platform-rule-text'),

  dropzone: document.getElementById('dropzone'),
  dropzoneTitle: document.getElementById('dropzone-title'),
  reportFileInput: document.getElementById('report-file-input'),

  startBatchBtn: document.getElementById('start-batch-btn'),
  cancelBatchBtn: document.getElementById('cancel-batch-btn'),
  downloadZipBtn: document.getElementById('download-zip-btn'),
  clearBatchBtn: document.getElementById('clear-batch-btn'),

  progressSection: document.getElementById('progress-section'),
  progressLabel: document.getElementById('progress-label'),
  progressStats: document.getElementById('progress-stats'),
  progressBarContainer: document.getElementById('progress-bar-container'),
  progressBarFill: document.getElementById('progress-bar-fill'),
  batchSummaryNotice: document.getElementById('batch-summary-notice'),

  fileListSection: document.getElementById('file-list-section'),
  fileCountLabel: document.getElementById('file-count-label'),
  batchContextLabel: document.getElementById('batch-context-label'),
  fileList: document.getElementById('file-list'),

  failurePanel: document.getElementById('failure-panel'),
  failureList: document.getElementById('failure-list'),
};

// ---------------------------------------------------------------------------
// Application state
// ---------------------------------------------------------------------------

const state = {
  passwordBook: null,
  activePlatform: 'shopee',
  batchRunning: false,
  batchCompleted: false,
  batchId: 0,
  lockedPlatformId: null,
  files: [], // { id, file, name, size, status, preflightError, outputs, errors }
  resultZipBlob: null,
  activeDownloadUrl: null,
  lastBatchSummary: null,
  pendingUpdateReady: false,
  updateDismissed: false,
};

let fileIdCounter = 1;
let worker = null;

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDateTime(isoString) {
  try {
    const date = new Date(isoString);
    return new Intl.DateTimeFormat('zh-TW', {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false,
    }).format(date);
  } catch {
    return isoString || '—';
  }
}

function formatDuration(ms) {
  if (ms < 1000) return `${ms} ms`;
  return `${(ms / 1000).toFixed(2)} 秒`;
}

function showBookFeedback(type, message) {
  if (!message) {
    el.bookFeedback.hidden = true;
    el.bookFeedback.textContent = '';
    el.bookFeedback.className = 'feedback-box';
    return;
  }
  el.bookFeedback.hidden = false;
  el.bookFeedback.textContent = message;
  el.bookFeedback.className = `feedback-box feedback-box--${type}`;
}

function releaseResultMemory() {
  if (state.activeDownloadUrl) {
    URL.revokeObjectURL(state.activeDownloadUrl);
    state.activeDownloadUrl = null;
  }
  state.resultZipBlob = null;
}

function getActivePlatformPasswordCount(platformId) {
  if (!state.passwordBook) return 0;
  const spec = getPlatformSpec(platformId);
  if (!spec) return 0;
  return getPlatformPasswordEntries(state.passwordBook.platform_index, spec.key).length;
}

function ensureWorker() {
  if (worker) return worker;
  worker = new Worker(new URL('../report-worker.js', import.meta.url), { type: 'module' });
  worker.addEventListener('message', handleWorkerMessage);
  worker.addEventListener('error', (event) => {
    if (!state.batchRunning) return;
    state.batchRunning = false;
    state.batchCompleted = true;
    for (const item of state.files) {
      if (item.status === 'pending' || item.status === 'processing') {
        item.status = 'failed';
        item.errors = [
          {
            sourceLabel: item.name,
            code: 'WORKER_ERROR',
            reason: `背景處理程序異常：${event.message || '未知錯誤'}`,
          },
        ];
      }
    }
    state.lastBatchSummary = {
      cancelled: false,
      durationMs: 0,
      succeededOutputs: 0,
      failedEntries: state.files.length,
      cancelledFiles: 0,
    };
    renderAll();
    maybeShowPendingUpdateBanner();
  });
  return worker;
}

// ---------------------------------------------------------------------------
// Rendering
// ---------------------------------------------------------------------------

function renderPasswordBook() {
  const book = state.passwordBook;

  const shopeeCount = getActivePlatformPasswordCount('shopee');
  const etmallCount = getActivePlatformPasswordCount('etmall');
  el.tabCountShopee.textContent = `${shopeeCount} 組密碼`;
  el.tabCountEtmall.textContent = `${etmallCount} 組密碼`;

  if (!book) {
    el.bookStatusTag.textContent = '尚未匯入';
    el.bookStatusTag.className = 'tag tag--warn';
    el.importBookBtn.textContent = '匯入 shops_master.json';
    el.clearBookBtn.hidden = true;
    el.bookEmptyHint.hidden = false;
    el.bookSummary.hidden = true;
    return;
  }

  el.bookStatusTag.textContent = '已載入';
  el.bookStatusTag.className = 'tag tag--ok';
  el.importBookBtn.textContent = '更換密碼本';
  el.clearBookBtn.hidden = false;
  el.bookEmptyHint.hidden = true;
  el.bookSummary.hidden = false;

  el.bookLoadedAt.textContent = formatDateTime(book.meta.importedAt);
  el.bookSourceName.textContent = book.meta.sourceFileName || 'shops_master.json';

  el.bookPlatformsList.innerHTML = '';
  for (const spec of PLATFORM_LIST) {
    const count = getActivePlatformPasswordCount(spec.id);
    const chip = document.createElement('span');
    chip.className = count > 0
      ? 'platform-chip platform-chip--supported'
      : 'platform-chip platform-chip--empty';
    chip.textContent = `${spec.label} (${spec.key})：${count} 組`;
    el.bookPlatformsList.appendChild(chip);
  }

  // Also show any extra platforms present in the JSON as informational chips
  const supportedKeysLower = new Set(PLATFORM_LIST.map((p) => p.key.toLowerCase()));
  for (const [platName, count] of Object.entries(book.meta.countsByPlatform || {})) {
    if (supportedKeysLower.has(platName.toLowerCase())) continue;
    const chip = document.createElement('span');
    chip.className = 'platform-chip';
    chip.title = '此平台排入後續版本評估';
    chip.textContent = `${platName}：${count} 組（後續支援）`;
    el.bookPlatformsList.appendChild(chip);
  }
}

function renderPlatformControls() {
  const spec = getPlatformSpec(state.activePlatform);
  el.platformRuleText.textContent = spec.ruleSummary;
  el.dropzoneTitle.textContent = spec.dropHint;
  el.reportFileInput.accept = spec.accept;

  for (const btn of el.tabButtons) {
    const isActive = btn.dataset.platform === state.activePlatform;
    btn.classList.toggle('is-active', isActive);
    btn.setAttribute('aria-selected', String(isActive));
    btn.disabled = state.batchRunning;
  }

  el.dropzone.classList.toggle('is-disabled', state.batchRunning);
  el.importBookBtn.disabled = state.batchRunning;
  el.clearBookBtn.disabled = state.batchRunning;
}

function renderToolbar() {
  const hasFiles = state.files.length > 0;
  const hasBookForPlatform = getActivePlatformPasswordCount(state.activePlatform) > 0;

  el.startBatchBtn.disabled = state.batchRunning || !hasFiles || !hasBookForPlatform;
  el.startBatchBtn.hidden = state.batchRunning;
  el.cancelBatchBtn.hidden = !state.batchRunning;
  el.downloadZipBtn.disabled = state.batchRunning || !state.resultZipBlob;
  el.clearBatchBtn.disabled = state.batchRunning || (!hasFiles && !state.resultZipBlob);
}

function renderProgress() {
  const total = state.files.length;
  if (!state.batchRunning && !state.batchCompleted) {
    el.progressSection.hidden = true;
    return;
  }

  el.progressSection.hidden = false;
  const doneCount = state.files.filter(
    (f) => f.status !== 'pending' && f.status !== 'processing'
  ).length;
  const pct = total > 0 ? Math.round((doneCount / total) * 100) : 0;

  el.progressBarFill.style.width = `${pct}%`;
  el.progressBarContainer.setAttribute('aria-valuenow', String(pct));

  const succeededOutputs = state.files.reduce((sum, f) => sum + f.outputs.length, 0);
  const failedEntries = state.files.reduce((sum, f) => sum + f.errors.length, 0);
  const cancelledFiles = state.files.filter((f) => f.status === 'cancelled').length;

  if (state.batchRunning) {
    el.progressLabel.textContent = `處理中：已完成 ${doneCount} / ${total} 個檔案（${pct}%）`;
    el.progressStats.textContent = `成功輸出 ${succeededOutputs} 份｜失敗 ${failedEntries} 項`;
    el.batchSummaryNotice.hidden = true;
  } else {
    const durationText = state.lastBatchSummary
      ? `｜耗時 ${formatDuration(state.lastBatchSummary.durationMs)}`
      : '';
    const statusPrefix = state.lastBatchSummary && state.lastBatchSummary.cancelled
      ? '批次已取消'
      : '批次處理完成';
    el.progressLabel.textContent = `${statusPrefix}（${doneCount} / ${total}）`;
    el.progressStats.textContent =
      `成功輸出 ${succeededOutputs} 份｜失敗 ${failedEntries} 項` +
      (cancelledFiles > 0 ? `｜已取消 ${cancelledFiles} 檔` : '') +
      durationText;

    el.batchSummaryNotice.hidden = false;
    if (succeededOutputs > 0 && failedEntries === 0 && cancelledFiles === 0) {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--ok';
      el.batchSummaryNotice.textContent = `全部處理成功，共打包 ${succeededOutputs} 份無密碼 .xlsx，可點擊「下載 解密結果.zip」。`;
    } else if (succeededOutputs > 0) {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--warn';
      el.batchSummaryNotice.textContent =
        `已成功輸出 ${succeededOutputs} 份報表並打包為 解密結果.zip` +
        (failedEntries > 0 ? `；另有 ${failedEntries} 項失敗未收錄。` : '；其餘檔案已取消。');
    } else {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--error';
      el.batchSummaryNotice.textContent = '本批沒有成功解密的報表，已停用下載，請檢視下方失敗原因。';
    }
  }
}

const STATUS_LABELS = {
  pending: '待處理',
  processing: '處理中',
  success: '成功',
  partial: '部分成功',
  failed: '失敗',
  cancelled: '已取消',
};

function renderFileList() {
  if (state.files.length === 0) {
    el.fileListSection.hidden = true;
    el.failurePanel.hidden = true;
    return;
  }

  el.fileListSection.hidden = false;
  el.fileCountLabel.textContent = `（共 ${state.files.length} 個檔案）`;

  const lockedSpec = state.lockedPlatformId ? getPlatformSpec(state.lockedPlatformId) : null;
  el.batchContextLabel.textContent = lockedSpec
    ? `本批鎖定平台：${lockedSpec.label} (${lockedSpec.key})`
    : `目前分頁：${getPlatformSpec(state.activePlatform).label}`;

  el.fileList.innerHTML = '';
  const allFailures = [];

  for (const item of state.files) {
    const li = document.createElement('li');
    li.className = `file-row file-row--${item.status}`;

    const top = document.createElement('div');
    top.className = 'file-row-top';

    const info = document.createElement('div');
    info.className = 'file-row-info';

    const badge = document.createElement('span');
    const displayStatus = item.status === 'pending' && item.preflightError ? 'failed' : item.status;
    badge.className = `badge badge--${displayStatus}`;
    badge.textContent =
      item.status === 'pending' && item.preflightError
        ? '格式不符'
        : STATUS_LABELS[item.status] || item.status;

    const nameEl = document.createElement('span');
    nameEl.className = 'file-name';
    nameEl.textContent = item.name;

    const sizeEl = document.createElement('span');
    sizeEl.className = 'file-size';
    sizeEl.textContent = formatBytes(item.size);

    info.append(badge, nameEl, sizeEl);

    const actions = document.createElement('div');
    actions.className = 'file-row-actions';
    if (!state.batchRunning) {
      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'remove-file-btn';
      removeBtn.title = '移除檔案';
      removeBtn.setAttribute('aria-label', `移除 ${item.name}`);
      removeBtn.textContent = '×';
      removeBtn.addEventListener('click', () => removeQueuedFile(item.id));
      actions.appendChild(removeBtn);
    }

    top.append(info, actions);
    li.appendChild(top);

    // Output & error details
    const details = document.createElement('div');
    details.className = 'file-details';

    if (item.status === 'pending' && item.preflightError) {
      const errDiv = document.createElement('div');
      errDiv.className = 'error-item';
      errDiv.textContent = `預檢提醒：${item.preflightError}`;
      details.appendChild(errDiv);
    }

    for (const out of item.outputs) {
      const outDiv = document.createElement('div');
      outDiv.className = 'output-item';

      const arrow = document.createElement('span');
      arrow.className = 'output-arrow';
      arrow.textContent = '→';

      const outName = document.createElement('span');
      outName.className = 'output-name';
      outName.textContent = out.outputName;

      const shopPill = document.createElement('span');
      shopPill.className = 'shop-pill';
      shopPill.textContent = `${out.shopName} (${out.shopId})`;

      outDiv.append(arrow, outName, shopPill);
      details.appendChild(outDiv);
    }

    for (const err of item.errors) {
      const errDiv = document.createElement('div');
      errDiv.className = 'error-item';
      const prefix = err.sourceLabel && err.sourceLabel !== item.name ? `${err.sourceLabel}：` : '';
      errDiv.textContent = `${prefix}${err.reason}`;
      details.appendChild(errDiv);
      allFailures.push(err);
    }

    if (details.childElementCount > 0) {
      li.appendChild(details);
    }

    el.fileList.appendChild(li);
  }

  // Dedicated failure panel once batch has run and produced failures
  if (state.batchCompleted && allFailures.length > 0) {
    el.failurePanel.hidden = false;
    el.failureList.innerHTML = '';
    const platLabel = getPlatformSpec(state.lockedPlatformId || state.activePlatform).label;
    for (const fail of allFailures) {
      const li = document.createElement('li');
      li.textContent = `[${platLabel}] ${fail.sourceLabel} — ${fail.reason}`;
      el.failureList.appendChild(li);
    }
  } else {
    el.failurePanel.hidden = true;
  }
}

function renderAll() {
  renderPasswordBook();
  renderPlatformControls();
  renderToolbar();
  renderProgress();
  renderFileList();
}

// ---------------------------------------------------------------------------
// Actions: Password Book
// ---------------------------------------------------------------------------

async function handleImportPasswordBookFile(file) {
  if (!file) return;
  showBookFeedback(null, '');

  try {
    const text = await file.text();
    const parsed = parseAndValidatePasswordBook(text, file.name);
    await savePasswordBook(parsed);
    state.passwordBook = parsed;
    showBookFeedback(
      'success',
      `密碼本匯入成功（${parsed.meta.sourceFileName}），共載入 ${parsed.meta.totalPasswords} 組平台密碼設定。`
    );
    renderAll();
  } catch (err) {
    const keepNote = state.passwordBook ? '（已保留原本可用的密碼本設定）' : '';
    showBookFeedback('error', `匯入失敗：${err.message}${keepNote}`);
  }
}

async function handleClearPasswordBook() {
  if (state.batchRunning) return;
  const confirmed = window.confirm('確定要清除儲存在本機瀏覽器的密碼本設定嗎？清除後需重新匯入 shops_master.json。');
  if (!confirmed) return;

  try {
    await clearPasswordBook();
    state.passwordBook = null;
    showBookFeedback('success', '已清除本機儲存的密碼本設定。');
    renderAll();
  } catch (err) {
    showBookFeedback('error', `清除失敗：${err.message}`);
  }
}

// ---------------------------------------------------------------------------
// Actions: File Queue & Preflight Validation
// ---------------------------------------------------------------------------

async function readFileHeaderBytes(file, length = 16) {
  const slice = file.slice(0, length);
  const buf = await slice.arrayBuffer();
  return new Uint8Array(buf);
}

async function addFilesToQueue(fileList) {
  if (state.batchRunning) return;
  const incoming = Array.from(fileList || []);
  if (incoming.length === 0) return;

  // If previous batch already finished, start fresh and free previous ZIP memory
  if (state.batchCompleted) {
    releaseResultMemory();
    state.files = [];
    state.batchCompleted = false;
    state.lockedPlatformId = null;
    state.lastBatchSummary = null;
  }

  for (const file of incoming) {
    let preflightError = null;
    try {
      const header = await readFileHeaderBytes(file, 16);
      const check = validateInputFile(state.activePlatform, file.name, header);
      if (!check.valid) {
        preflightError = check.reason;
      }
    } catch {
      preflightError = '無法讀取檔案標頭';
    }

    state.files.push({
      id: `f-${fileIdCounter++}`,
      file,
      name: file.name,
      size: file.size,
      status: 'pending',
      preflightError,
      outputs: [],
      errors: [],
    });
  }

  renderAll();
}

async function revalidateQueueForActivePlatform() {
  if (state.batchRunning || state.files.length === 0) return;
  for (const item of state.files) {
    try {
      const header = await readFileHeaderBytes(item.file, 16);
      const check = validateInputFile(state.activePlatform, item.name, header);
      item.preflightError = check.valid ? null : check.reason;
    } catch {
      item.preflightError = '無法讀取檔案標頭';
    }
  }
}

function removeQueuedFile(fileId) {
  if (state.batchRunning) return;
  state.files = state.files.filter((f) => f.id !== fileId);
  if (state.files.length === 0) {
    releaseResultMemory();
    state.batchCompleted = false;
    state.lockedPlatformId = null;
    state.lastBatchSummary = null;
  }
  renderAll();
}

function clearCurrentBatch() {
  if (state.batchRunning) return;
  releaseResultMemory();
  state.files = [];
  state.batchCompleted = false;
  state.lockedPlatformId = null;
  state.lastBatchSummary = null;
  el.reportFileInput.value = '';
  renderAll();
}

// ---------------------------------------------------------------------------
// Actions: Batch Processing via Web Worker
// ---------------------------------------------------------------------------

function startBatch() {
  if (state.batchRunning || state.files.length === 0) return;
  const spec = getPlatformSpec(state.activePlatform);
  const passwordEntries = state.passwordBook
    ? getPlatformPasswordEntries(state.passwordBook.platform_index, spec.key)
    : [];

  if (passwordEntries.length === 0) {
    showBookFeedback('error', `目前密碼本沒有「${spec.label}」的密碼設定，請先匯入正確的 shops_master.json。`);
    return;
  }

  releaseResultMemory();
  state.batchId += 1;
  state.batchRunning = true;
  state.batchCompleted = false;
  state.lockedPlatformId = spec.id;
  state.lastBatchSummary = null;

  for (const item of state.files) {
    item.status = 'pending';
    item.outputs = [];
    item.errors = [];
  }

  renderAll();

  const activeWorker = ensureWorker();
  activeWorker.postMessage({
    type: 'START_BATCH',
    batchId: state.batchId,
    platformId: spec.id,
    // Pass ONLY the selected platform's password entries to the Worker
    passwordEntries,
    files: state.files.map((item) => ({
      id: item.id,
      name: item.name,
      file: item.file,
    })),
  });
}

function cancelBatch() {
  if (!state.batchRunning || !worker) return;
  el.cancelBatchBtn.disabled = true;
  el.cancelBatchBtn.textContent = '正在取消…';
  worker.postMessage({
    type: 'CANCEL_BATCH',
    batchId: state.batchId,
  });
}

function handleWorkerMessage(event) {
  const msg = event.data;
  if (!msg || msg.batchId !== state.batchId) return;

  if (msg.type === 'FILE_START') {
    const item = state.files.find((f) => f.id === msg.fileId);
    if (item) {
      item.status = 'processing';
      renderProgress();
      renderFileList();
    }
    return;
  }

  if (msg.type === 'FILE_RESULT') {
    const item = state.files.find((f) => f.id === msg.fileId);
    if (item) {
      item.status = msg.status;
      item.outputs = msg.outputs || [];
      item.errors = msg.errors || [];
      renderProgress();
      renderFileList();
    }
    return;
  }

  if (msg.type === 'FILE_CANCELLED') {
    const item = state.files.find((f) => f.id === msg.fileId);
    if (item) {
      item.status = 'cancelled';
      renderProgress();
      renderFileList();
    }
    return;
  }

  if (msg.type === 'BATCH_COMPLETE') {
    state.batchRunning = false;
    state.batchCompleted = true;
    el.cancelBatchBtn.disabled = false;
    el.cancelBatchBtn.textContent = '取消剩餘檔案';

    releaseResultMemory();
    if (msg.zipBuffer && msg.zipBuffer.byteLength > 0) {
      state.resultZipBlob = new Blob([msg.zipBuffer], { type: 'application/zip' });
    }

    state.lastBatchSummary = {
      cancelled: Boolean(msg.cancelled),
      durationMs: msg.durationMs || 0,
      succeededOutputs: msg.succeededOutputs || 0,
      failedEntries: msg.failedEntries || 0,
      cancelledFiles: msg.cancelledFiles || 0,
    };

    renderAll();
    maybeShowPendingUpdateBanner();
  }
}

function downloadResultZip() {
  if (!state.resultZipBlob) return;
  if (state.activeDownloadUrl) {
    URL.revokeObjectURL(state.activeDownloadUrl);
    state.activeDownloadUrl = null;
  }

  const url = URL.createObjectURL(state.resultZipBlob);
  state.activeDownloadUrl = url;

  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = '解密結果.zip';
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();

  // Release temporary ObjectURL shortly after triggering browser download
  setTimeout(() => {
    if (state.activeDownloadUrl === url) {
      URL.revokeObjectURL(url);
      state.activeDownloadUrl = null;
    }
  }, 1500);
}

// ---------------------------------------------------------------------------
// PWA Update & Offline Status Handling
// ---------------------------------------------------------------------------

function maybeShowPendingUpdateBanner() {
  if (!state.pendingUpdateReady || state.updateDismissed) return;
  if (state.batchRunning) return;
  el.updateBanner.hidden = false;
}

const pwa = initPwaController({
  onOfflineStatusChange({ ready, online, label }) {
    el.offlineBadgeText.textContent = label;
    if (ready && online) {
      el.offlineBadge.className = 'status-pill status-pill--ready';
    } else if (!online) {
      el.offlineBadge.className = 'status-pill status-pill--offline';
    } else {
      el.offlineBadge.className = 'status-pill status-pill--neutral';
    }
  },
  onUpdateReady(isReady) {
    state.pendingUpdateReady = isReady;
    if (isReady && !state.batchRunning && !state.updateDismissed) {
      el.updateBanner.hidden = false;
    }
  },
  onInstallAvailabilityChange(canInstall) {
    el.installPwaBtn.hidden = !canInstall;
  },
});

// ---------------------------------------------------------------------------
// Event Wiring
// ---------------------------------------------------------------------------

el.importBookBtn.addEventListener('click', () => {
  el.bookFileInput.value = '';
  el.bookFileInput.click();
});

el.bookFileInput.addEventListener('change', (event) => {
  const file = event.target.files && event.target.files[0];
  handleImportPasswordBookFile(file);
});

el.clearBookBtn.addEventListener('click', handleClearPasswordBook);

for (const btn of el.tabButtons) {
  btn.addEventListener('click', async () => {
    if (state.batchRunning) return;
    const nextPlatform = btn.dataset.platform;
    if (nextPlatform === state.activePlatform) return;
    state.activePlatform = nextPlatform;
    if (state.batchCompleted) {
      clearCurrentBatch();
      return;
    }
    await revalidateQueueForActivePlatform();
    renderAll();
  });
}

el.dropzone.addEventListener('click', () => {
  if (state.batchRunning) return;
  el.reportFileInput.value = '';
  el.reportFileInput.click();
});

el.dropzone.addEventListener('keydown', (event) => {
  if (state.batchRunning) return;
  if (event.key === 'Enter' || event.key === ' ') {
    event.preventDefault();
    el.reportFileInput.value = '';
    el.reportFileInput.click();
  }
});

el.reportFileInput.addEventListener('change', (event) => {
  addFilesToQueue(event.target.files);
});

['dragenter', 'dragover'].forEach((evtName) => {
  el.dropzone.addEventListener(evtName, (event) => {
    event.preventDefault();
    event.stopPropagation();
    if (!state.batchRunning) {
      el.dropzone.classList.add('is-dragover');
    }
  });
});

['dragleave', 'drop'].forEach((evtName) => {
  el.dropzone.addEventListener(evtName, (event) => {
    event.preventDefault();
    event.stopPropagation();
    el.dropzone.classList.remove('is-dragover');
  });
});

el.dropzone.addEventListener('drop', (event) => {
  if (state.batchRunning) return;
  const files = event.dataTransfer && event.dataTransfer.files;
  addFilesToQueue(files);
});

// Prevent browser from navigating away if user misses the dropzone
window.addEventListener('dragover', (event) => event.preventDefault());
window.addEventListener('drop', (event) => event.preventDefault());

el.startBatchBtn.addEventListener('click', startBatch);
el.cancelBatchBtn.addEventListener('click', cancelBatch);
el.downloadZipBtn.addEventListener('click', downloadResultZip);
el.clearBatchBtn.addEventListener('click', clearCurrentBatch);

el.installPwaBtn.addEventListener('click', () => pwa.promptInstall());
el.reloadAppBtn.addEventListener('click', () => pwa.applyUpdate());
el.dismissUpdateBtn.addEventListener('click', () => {
  state.updateDismissed = true;
  el.updateBanner.hidden = true;
});

window.addEventListener('pagehide', () => {
  releaseResultMemory();
});

// ---------------------------------------------------------------------------
// Initialization
// ---------------------------------------------------------------------------

async function bootstrap() {
  renderAll();
  try {
    const saved = await loadPasswordBook();
    if (saved && saved.platform_index) {
      state.passwordBook = saved;
    }
  } catch (err) {
    showBookFeedback('error', `讀取本機密碼本失敗：${err.message}`);
  }
  renderAll();
}

bootstrap();
