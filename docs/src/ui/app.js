/**
 * Main UI controller for Excel Password Remover PWA.
 */

import {
  PLATFORM_LIST,
  getPlatformPasswordEntries,
  getPlatformSpec,
  validateInputFile,
} from '../core/platforms.js';
import { loadPasswordBook } from '../settings/index.js';
import { initPasswordSettings } from './password-settings.js';
import { initPwaController } from './pwa.js';

// ---------------------------------------------------------------------------
// DOM references
// ---------------------------------------------------------------------------

const batchWorkspace = document.getElementById('batch-workspace');
const platformTabs = document.getElementById('platform-tabs');
const platformPicker = document.getElementById('platform-picker');
const platformSelect = document.getElementById('platform-select');
const platformOptions = PLATFORM_LIST.map(({ id, label }) => new Option(label, id));
platformSelect.replaceChildren(...platformOptions);

const tabButtons = PLATFORM_LIST.map((platform) => {
  const button = document.createElement('button');
  button.id = `tab-${platform.id}`;
  button.className = 'tab-btn';
  button.type = 'button';
  button.setAttribute('role', 'tab');
  button.dataset.platform = platform.id;
  const title = document.createElement('span');
  title.className = 'tab-title';
  title.textContent = platform.label;
  const badge = document.createElement('span');
  badge.className = 'tab-badge';
  button.append(title, badge);
  return button;
});
platformTabs.replaceChildren(...tabButtons);

const el = {
  offlineBadge: document.getElementById('offline-badge'),
  offlineBadgeText: document.getElementById('offline-badge-text'),
  installPwaBtn: document.getElementById('install-pwa-btn'),
  installPwaHelp: document.getElementById('install-pwa-help'),
  updateBanner: document.getElementById('update-banner'),
  updateBannerTitle: document.getElementById('update-banner-title'),
  updateBannerDesc: document.getElementById('update-banner-desc'),
  reloadAppBtn: document.getElementById('reload-app-btn'),
  dismissUpdateBtn: document.getElementById('dismiss-update-btn'),

  tabButtons,
  platformRuleText: document.getElementById('platform-rule-text'),
  passwordSetupPrompt: document.getElementById('password-setup-prompt'),
  passwordSetupMessage: document.getElementById('password-setup-message'),
  setupPlatformPasswordBtn: document.getElementById('setup-platform-password-btn'),

  dropzone: document.getElementById('dropzone'),
  reportHeading: document.getElementById('report-heading'),
  chooseReportsBtn: document.getElementById('choose-reports-btn'),
  reportFileInput: document.getElementById('report-file-input'),

  reportToolbar: document.getElementById('report-toolbar'),
  startBatchBtn: document.getElementById('start-batch-btn'),
  cancelBatchBtn: document.getElementById('cancel-batch-btn'),
  downloadBatchBtn: document.getElementById('download-batch-btn'),
  clearBatchBtn: document.getElementById('clear-batch-btn'),

  progressSection: document.getElementById('progress-section'),
  progressLabel: document.getElementById('progress-label'),
  progressStats: document.getElementById('progress-stats'),
  progressBarContainer: document.getElementById('progress-bar-container'),
  progressBarFill: document.getElementById('progress-bar-fill'),
  batchSummaryNotice: document.getElementById('batch-summary-notice'),

  fileListSection: document.getElementById('file-list-section'),
  fileListHeading: document.getElementById('file-list-heading'),
  fileCountLabel: document.getElementById('file-count-label'),
  fileList: document.getElementById('file-list'),

  failurePanel: document.getElementById('failure-panel'),
  failureList: document.getElementById('failure-list'),
  batchStatus: document.getElementById('batch-status'),
  batchStatusText: document.getElementById('batch-status-text'),
};

// ---------------------------------------------------------------------------
// Application state
// ---------------------------------------------------------------------------

const state = {
  passwordBook: null,
  bookLoading: true,
  activePlatform: 'shopee',
  platformQueues: new Map(),
  batchRunning: false,
  batchCancelling: false,
  batchCompleted: false,
  batchId: 0,
  lockedPlatformId: null,
  files: [], // { id, file, name, size, status, preflightError, outputs, errors }
  resultUrls: new Map(),
  lastBatchSummary: null,
  pendingUpdateReady: false,
  updateDismissed: false,
};

const passwordSettings = initPasswordSettings({
  getBook: () => state.passwordBook,
  onBookChange(book) {
    state.passwordBook = book;
    renderAll();
  },
  getActivePlatform: () => state.activePlatform,
  isLocked: () => state.batchRunning || state.bookLoading,
});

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

function formatDuration(ms) {
  if (ms < 1000) return `${ms} ms`;
  return `${(ms / 1000).toFixed(2)} 秒`;
}

function releaseResultMemory() {
  for (const url of state.resultUrls.values()) URL.revokeObjectURL(url);
  state.resultUrls.clear();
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
    state.batchCancelling = false;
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
  });
  return worker;
}

// ---------------------------------------------------------------------------
// Rendering
// ---------------------------------------------------------------------------

function renderPasswordBook() {
  for (const [index, { id, label }] of PLATFORM_LIST.entries()) {
    const count = getActivePlatformPasswordCount(id);
    const labelWithCount = `${label}（${count} 組密碼）`;
    const button = el.tabButtons[index];
    const badge = button.querySelector('.tab-badge');
    badge.textContent = count > 99 ? '99+' : String(count);
    badge.classList.toggle('is-zero', count === 0);
    button.setAttribute('aria-label', labelWithCount);
    platformOptions[index].textContent = labelWithCount;
  }
  passwordSettings.render();
}

function renderPlatformControls() {
  const spec = getPlatformSpec(state.activePlatform);
  const hasPasswords = getActivePlatformPasswordCount(spec.id) > 0;
  el.platformRuleText.textContent = spec.ruleSummary;
  el.reportHeading.textContent = `${spec.label}報表`;
  el.reportFileInput.accept = spec.accept;
  batchWorkspace.dataset.platform = spec.id;
  platformPicker.dataset.platform = spec.id;
  platformSelect.value = spec.id;
  platformSelect.disabled = state.batchRunning;

  for (const btn of el.tabButtons) {
    const isActive = btn.dataset.platform === state.activePlatform;
    btn.classList.toggle('is-active', isActive);
    btn.setAttribute('aria-selected', String(isActive));
    btn.tabIndex = isActive ? 0 : -1;
    btn.disabled = state.batchRunning;
  }

  el.passwordSetupPrompt.hidden = state.bookLoading || state.batchRunning || hasPasswords;
  el.passwordSetupMessage.textContent = `請先設定「${spec.label}」密碼`;
  el.dropzone.hidden = state.batchRunning;
  el.dropzone.classList.toggle('has-files', state.files.length > 0);
  el.chooseReportsBtn.disabled = state.bookLoading || state.batchRunning;
  const emphasizePicker = hasPasswords && state.files.length === 0;
  el.chooseReportsBtn.classList.toggle('btn-primary', emphasizePicker);
  el.chooseReportsBtn.classList.toggle('btn-secondary', !emphasizePicker);
}

function renderToolbar() {
  const hasFiles = state.files.length > 0;
  const hasValidFile = state.files.some((file) => !file.preflightError);
  const downloadCount = state.resultUrls.size;

  el.reportToolbar.hidden = !hasFiles;
  el.startBatchBtn.hidden = state.bookLoading || state.batchRunning ||
    !hasValidFile || getActivePlatformPasswordCount(state.activePlatform) === 0;
  el.startBatchBtn.textContent = state.batchCompleted ? '重新處理' : '開始處理';
  el.startBatchBtn.classList.toggle('btn-primary', !state.batchCompleted || downloadCount === 0);
  el.startBatchBtn.classList.toggle('btn-secondary', state.batchCompleted && downloadCount > 0);
  el.cancelBatchBtn.hidden = !state.batchRunning;
  el.cancelBatchBtn.disabled = state.batchCancelling;
  el.cancelBatchBtn.textContent = state.batchCancelling ? '正在取消…' : '取消剩餘檔案';
  el.downloadBatchBtn.hidden = downloadCount === 0;
  el.downloadBatchBtn.textContent = downloadCount > 1 ? `下載全部報表（${downloadCount} 份）` : '下載報表';
  el.clearBatchBtn.disabled = state.batchRunning || !hasFiles;
  el.updateBanner.hidden = state.batchRunning || !state.pendingUpdateReady || state.updateDismissed;
}

function renderBatchStatus(doneCount, failedEntries) {
  const total = state.files.length;
  let message = '等待選擇報表';
  let tone = 'neutral';

  if (state.bookLoading) {
    message = '正在載入設定';
  } else if (state.batchRunning) {
    const action = state.batchCancelling ? '正在停止處理' : '處理中';
    message = `${action}，已完成 ${doneCount} / ${total} 個檔案`;
    tone = 'active';
  } else if (state.batchCompleted) {
    const stopped = state.lastBatchSummary?.cancelled;
    const downloads = state.resultUrls.size;
    const action = stopped ? '已停止處理' : '處理完成';
    const result = downloads > 0 ? `${downloads} 份可下載` : '沒有可下載的報表';
    message = `${action}，${result}${failedEntries ? `，${failedEntries} 項失敗` : ''}`;
    tone = stopped || failedEntries > 0 || downloads === 0 ? 'attention' : 'success';
  } else if (!getActivePlatformPasswordCount(state.activePlatform)) {
    message = '等待設定報表密碼';
  } else if (total > 0) {
    const hasValidFile = state.files.some((file) => !file.preflightError);
    message = hasValidFile ? `已選 ${total} 個檔案，等待開始處理` : '所選檔案無法處理';
    tone = hasValidFile ? 'neutral' : 'attention';
  }

  el.batchStatus.dataset.tone = tone;
  if (el.batchStatusText.textContent !== message) el.batchStatusText.textContent = message;
}

function renderProgress() {
  const total = state.files.length;
  const doneCount = state.files.filter(
    (f) => f.status !== 'pending' && f.status !== 'processing' && f.status !== 'cancelled'
  ).length;
  const failedEntries = state.files.reduce((sum, f) => sum + f.errors.length, 0);
  renderBatchStatus(doneCount, failedEntries);

  if (!state.batchRunning && !state.batchCompleted) {
    el.progressSection.hidden = true;
    return;
  }

  el.progressSection.hidden = false;
  el.progressSection.classList.toggle('is-running', state.batchRunning);
  const cancelledFiles = state.files.filter((f) => f.status === 'cancelled').length;
  const pct = total > 0 ? Math.round(((doneCount + cancelledFiles) / total) * 100) : 0;

  el.progressBarFill.style.width = `${pct}%`;
  el.progressBarContainer.setAttribute('aria-valuenow', String(pct));

  const succeededOutputs = state.resultUrls.size;

  if (state.batchRunning) {
    const action = state.batchCancelling ? '正在停止處理' : '正在處理報表';
    el.progressLabel.textContent = `${action}，已完成 ${doneCount} / ${total} 個檔案`;
    el.progressStats.textContent = '';
    el.batchSummaryNotice.hidden = true;
  } else {
    const durationText = state.lastBatchSummary
      ? `｜耗時 ${formatDuration(state.lastBatchSummary.durationMs)}`
      : '';
    const statusPrefix = state.lastBatchSummary && state.lastBatchSummary.cancelled
      ? '已停止處理'
      : '處理完成';
    el.progressLabel.textContent = `${statusPrefix}（${doneCount} / ${total}）`;
    el.progressStats.textContent =
      `可下載 ${succeededOutputs} 份｜無法處理 ${failedEntries} 項` +
      (cancelledFiles > 0 ? `｜已取消 ${cancelledFiles} 檔` : '') +
      durationText;

    el.batchSummaryNotice.hidden = false;
    if (succeededOutputs > 0 && failedEntries === 0 && cancelledFiles === 0) {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--ok';
      el.batchSummaryNotice.textContent = `全部處理成功，共 ${succeededOutputs} 份報表可下載。`;
    } else if (succeededOutputs > 0) {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--warn';
      el.batchSummaryNotice.textContent =
        `共 ${succeededOutputs} 份報表可下載。` +
        (failedEntries > 0 ? `另有 ${failedEntries} 項失敗。` : '其餘檔案已取消。');
    } else {
      el.batchSummaryNotice.className = 'batch-notice batch-notice--error';
      el.batchSummaryNotice.textContent = '沒有可下載的報表。請看檔案下方的原因，確認後可重新選檔。';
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
    el.fileList.replaceChildren();
    el.failureList.replaceChildren();
    return;
  }

  el.fileListSection.hidden = false;
  el.fileListHeading.textContent = state.batchCompleted ? '處理結果' : '已選的檔案';
  el.fileCountLabel.textContent = `（共 ${state.files.length} 個檔案）`;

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

    info.append(nameEl, sizeEl, badge);

    const actions = document.createElement('div');
    actions.className = 'file-row-actions';
    if (!state.batchRunning) {
      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'remove-file-btn';
      removeBtn.title = '從清單移除';
      removeBtn.setAttribute('aria-label', `移除 ${item.name}`);
      removeBtn.textContent = '移除';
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
      errDiv.textContent = item.preflightError;
      details.appendChild(errDiv);
    }

    for (const out of item.outputs) {
      const outDiv = document.createElement('div');
      outDiv.className = 'output-item';

      const arrow = document.createElement('span');
      arrow.className = 'output-arrow';
      arrow.textContent = '→';
      arrow.setAttribute('aria-hidden', 'true');

      const outName = document.createElement('span');
      outName.className = 'output-name';
      outName.textContent = out.outputName;

      const shopPill = document.createElement('span');
      shopPill.className = 'shop-pill';
      shopPill.textContent = `${out.shopName} (${out.shopId})`;

      const outputInfo = document.createElement('div');
      outputInfo.className = 'output-info';
      outputInfo.append(outName, shopPill);
      outDiv.append(arrow, outputInfo);
      const url = state.resultUrls.get(out.outputName);
      if (url) {
        const link = document.createElement('a');
        link.className = 'btn btn-secondary output-download';
        link.href = url;
        link.download = out.outputName;
        link.textContent = '下載';
        link.setAttribute('aria-label', `下載 ${out.outputName}`);
        outDiv.appendChild(link);
      }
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

  // If the previous batch finished, release its results before starting a new queue.
  if (state.batchCompleted) {
    releaseResultMemory();
    state.files = [];
    state.batchCompleted = false;
    state.lockedPlatformId = null;
    state.lastBatchSummary = null;
  }

  const platform = state.activePlatform;
  const queue = state.files;
  for (const file of incoming) {
    let preflightError = null;
    try {
      const header = await readFileHeaderBytes(file, 16);
      const check = validateInputFile(platform, file.name, header);
      if (!check.valid) {
        preflightError = check.reason;
      }
    } catch {
      preflightError = '無法讀取檔案標頭';
    }

    if (queue !== state.platformQueues.get(platform) && (queue !== state.files || state.batchRunning)) break;
    queue.push({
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
  if (document.activeElement === el.chooseReportsBtn) {
    if (!el.startBatchBtn.hidden) el.startBatchBtn.focus();
    else if (!el.passwordSetupPrompt.hidden) el.setupPlatformPasswordBtn.focus();
  }
}

function removeQueuedFile(fileId) {
  if (state.batchRunning) return;
  const item = state.files.find((file) => file.id === fileId);
  if (!item) return;
  for (const { outputName } of item.outputs) {
    const url = state.resultUrls.get(outputName);
    if (url) URL.revokeObjectURL(url);
    state.resultUrls.delete(outputName);
  }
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
  if (state.bookLoading || state.batchRunning || !state.files.some((file) => !file.preflightError)) return;
  const spec = getPlatformSpec(state.activePlatform);
  const passwordEntries = state.passwordBook
    ? getPlatformPasswordEntries(state.passwordBook.platform_index, spec.key)
    : [];

  if (passwordEntries.length === 0) {
    passwordSettings.open();
    passwordSettings.notify('error', `請先新增或匯入「${spec.label}」的店家密碼。`);
    return;
  }

  releaseResultMemory();
  state.batchId += 1;
  state.batchRunning = true;
  state.batchCancelling = false;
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
  if (!state.batchRunning || state.batchCancelling || !worker) return;
  state.batchCancelling = true;
  renderToolbar();
  renderProgress();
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
    state.batchCancelling = false;
    state.batchCompleted = true;

    releaseResultMemory();
    for (const { name, buffer } of msg.downloads) {
      const type = name.endsWith('.xls')
        ? 'application/vnd.ms-excel'
        : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      state.resultUrls.set(name, URL.createObjectURL(new Blob([buffer], { type })));
    }

    state.lastBatchSummary = {
      cancelled: Boolean(msg.cancelled),
      durationMs: msg.durationMs || 0,
      succeededOutputs: msg.succeededOutputs || 0,
      failedEntries: msg.failedEntries || 0,
      cancelledFiles: msg.cancelledFiles || 0,
    };

    renderAll();
    if (!el.downloadBatchBtn.hidden && document.activeElement === document.body) {
      el.downloadBatchBtn.focus();
    }
  }
}

// ---------------------------------------------------------------------------
// PWA Update & Offline Status Handling
// ---------------------------------------------------------------------------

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
  onInstallStateChange({ installed, canPrompt }) {
    if (installed && document.activeElement === el.installPwaBtn) {
      el.offlineBadge.focus();
    }
    el.installPwaBtn.hidden = installed;
    el.installPwaBtn.textContent = canPrompt ? '安裝為應用程式' : '安裝方式';
  },
  onUpdateReady() {
    state.pendingUpdateReady = true;
    renderToolbar();
  },
  canReload: () => !state.batchRunning,
});

// ---------------------------------------------------------------------------
// Event Wiring
// ---------------------------------------------------------------------------

function switchPlatform(nextPlatform) {
  if (state.batchRunning || nextPlatform === state.activePlatform || !getPlatformSpec(nextPlatform)) return;
  if (state.batchCompleted) {
    clearCurrentBatch();
  } else {
    state.platformQueues.set(state.activePlatform, state.files);
  }
  state.activePlatform = nextPlatform;
  state.files = state.platformQueues.get(nextPlatform) || [];
  state.platformQueues.delete(nextPlatform);
  renderAll();
}

platformSelect.addEventListener('change', () => switchPlatform(platformSelect.value));

for (const [index, btn] of el.tabButtons.entries()) {
  btn.addEventListener('click', () => switchPlatform(btn.dataset.platform));

  btn.addEventListener('keydown', (event) => {
    if (state.batchRunning) return;
    const count = el.tabButtons.length;
    const nextIndex = {
      ArrowRight: (index + 1) % count,
      ArrowLeft: (index + count - 1) % count,
      ArrowDown: (index + 1) % count,
      ArrowUp: (index + count - 1) % count,
      Home: 0,
      End: count - 1,
    }[event.key];
    if (nextIndex === undefined) return;
    event.preventDefault();
    el.tabButtons[nextIndex].focus();
    el.tabButtons[nextIndex].click();
  });
}

el.chooseReportsBtn.addEventListener('click', () => {
  el.reportFileInput.value = '';
  el.reportFileInput.click();
});
el.dropzone.addEventListener('click', (event) => {
  if (!el.chooseReportsBtn.contains(event.target)) el.chooseReportsBtn.click();
});
el.setupPlatformPasswordBtn.addEventListener('click', () => {
  passwordSettings.open(el.setupPlatformPasswordBtn);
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
el.downloadBatchBtn.addEventListener('click', () => {
  for (const link of el.fileList.querySelectorAll('.output-download')) link.click();
});
el.clearBatchBtn.addEventListener('click', () => {
  clearCurrentBatch();
  el.chooseReportsBtn.focus();
});
document.getElementById('open-usage-guide').addEventListener('click', () => {
  document.getElementById('usage-guide').showModal();
});

el.installPwaBtn.addEventListener('click', async () => {
  if (el.installPwaBtn.hasAttribute('aria-disabled')) return;
  el.installPwaBtn.setAttribute('aria-disabled', 'true');
  try {
    if (!(await pwa.promptInstall())) el.installPwaHelp.showModal();
  } finally {
    el.installPwaBtn.removeAttribute('aria-disabled');
  }
});
el.reloadAppBtn.addEventListener('click', () => pwa.applyUpdate());
el.dismissUpdateBtn.addEventListener('click', () => {
  state.updateDismissed = true;
  renderToolbar();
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
    passwordSettings.notify('error', `讀取本機密碼本失敗：${err.message}`);
  } finally {
    state.bookLoading = false;
  }
  renderAll();
}

bootstrap();
