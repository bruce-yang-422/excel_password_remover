import { PLATFORM_LIST, getPlatformSpec } from '../core/platforms.js';
import {
  clearPasswordBook,
  createBookFromEntries,
  getBookEntries,
  normalizePlatformName,
  parseAndValidatePasswordBook,
  parsePasswordBookCsv,
  parsePasswordBookXlsx,
  savePasswordBook,
} from '../settings/index.js';

const entryFieldNames = {
  platform: 'platform',
  shop_name: 'store-label',
  shop_id: 'store-reference',
  shop_account: 'merchant-code',
  password: 'report-key',
};

function readEntry(form) {
  const data = new FormData(form);
  return Object.fromEntries(Object.entries(entryFieldNames).map(([key, name]) => [key, data.get(name)]));
}

export function initPasswordSettings({ getBook, onBookChange, getActivePlatform, isLocked }) {
  const byId = (id) => document.getElementById(id);
  const opener = byId('open-password-settings');
  const closer = byId('close-password-settings');
  const view = byId('password-settings');
  const workspace = byId('batch-workspace');
  const form = byId('password-entry-form');
  const addPanel = byId('settings-add-panel');
  const importPanel = byId('settings-import-panel');
  const toggleAddBtn = byId('toggle-add-entry-btn');
  const toggleImportBtn = byId('toggle-import-panel-btn');
  const searchWrap = byId('password-search-wrap');
  const searchInput = byId('password-search-input');
  const filterBar = byId('book-platforms-list');
  const filterCountEl = byId('password-filter-count');
  const noMatchEl = byId('password-no-match');

  const entryFields = byId('password-entry-template').content.cloneNode(true);
  for (const field of entryFields.querySelectorAll('input, select')) {
    field.setAttribute('autocomplete', 'off');
    field.setAttribute('data-1p-ignore', '');
    field.setAttribute('data-bwignore', '');
    field.setAttribute('data-lpignore', 'true');
    field.setAttribute('data-protonpass-ignore', 'true');
    field.setAttribute('data-form-type', 'other');
  }
  const supportsTextSecurity = CSS.supports('-webkit-text-security', 'disc');
  // Keep the report key masked without presenting it as a browser sign-in field.
  if (supportsTextSecurity) {
    entryFields.querySelector('.report-key-input').type = 'text';
  }

  function setPasswordVisibility(target, visible) {
    const keyInput = target.querySelector('.report-key-input');
    const toggleBtn = target.querySelector('.password-toggle-btn');
    if (!keyInput || !toggleBtn) return;

    keyInput.classList.toggle('is-revealed', visible);
    if (!supportsTextSecurity) {
      keyInput.type = visible ? 'text' : 'password';
    }
    toggleBtn.setAttribute('aria-pressed', String(visible));
    const label = visible ? '隱藏密碼' : '顯示密碼';
    toggleBtn.setAttribute('aria-label', label);
    toggleBtn.title = label;
    toggleBtn.querySelector('.icon-eye').hidden = visible;
    toggleBtn.querySelector('.icon-eye-off').hidden = !visible;
  }

  function populateEntryForm(target) {
    target.setAttribute('autocomplete', 'off');
    target.append(entryFields.cloneNode(true));
    const toggleBtn = target.querySelector('.password-toggle-btn');
    if (toggleBtn) {
      toggleBtn.addEventListener('click', (event) => {
        event.preventDefault();
        const isCurrentlyVisible = toggleBtn.getAttribute('aria-pressed') === 'true';
        setPasswordVisibility(target, !isCurrentlyVisible);
      });
    }
  }

  populateEntryForm(form);
  const addCancelBtn = form.querySelector('.entry-cancel-btn');
  addCancelBtn.hidden = false;
  addCancelBtn.textContent = '收合';

  const platformInput = form.elements.namedItem('platform');
  const input = byId('book-file-input');
  const list = byId('password-entry-list');
  const importButtons = [
    [byId('import-json-btn'), '.json,application/json'],
    [byId('import-csv-btn'), '.csv,text/csv'],
    [byId('import-xlsx-btn'), '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
  ];
  const clearButton = byId('clear-book-btn');
  const editButtons = new Map();

  let renderedBook;
  let activeEditor = null;
  let busy = false;
  let activeDrawer = null; // null | 'add' | 'import'
  let activePlatformFilter = 'all';
  let searchQuery = '';

  function showFeedback(feedback, type, message) {
    feedback.hidden = !message;
    feedback.textContent = message || '';
    feedback.className = message ? `feedback-box feedback-box--${type}` : 'feedback-box';
  }

  function notify(type, message) {
    showFeedback(byId('book-feedback'), type, message);
  }

  function setDrawer(nextDrawer) {
    activeDrawer = activeDrawer === nextDrawer ? null : nextDrawer;
    syncDrawerUI();
  }

  function forceDrawer(drawerName) {
    activeDrawer = drawerName;
    syncDrawerUI();
  }

  function syncDrawerUI() {
    const showAdd = activeDrawer === 'add';
    const showImport = activeDrawer === 'import';
    addPanel.hidden = !showAdd;
    importPanel.hidden = !showImport;
    toggleAddBtn.setAttribute('aria-expanded', String(showAdd));
    toggleImportBtn.setAttribute('aria-expanded', String(showImport));
    toggleAddBtn.classList.toggle('is-active', showAdd);
    toggleImportBtn.classList.toggle('is-active', showImport);
    if (showAdd) {
      form.elements.namedItem(entryFieldNames.shop_name)?.focus({ preventScroll: true });
    }
  }

  function setPlatforms(select, book, current) {
    const platforms = new Map(PLATFORM_LIST.map(({ key, label }) => [key, label]));
    for (const name of Object.keys(book?.platform_index ?? {})) {
      const platform = normalizePlatformName(name);
      if (!platforms.has(platform)) platforms.set(platform, platform);
    }
    select.replaceChildren(...Array.from(platforms, ([key, label]) => new Option(label, key)));
    if (platforms.has(current)) select.value = current;
  }

  function resetEntry(platform = getActivePlatform()) {
    form.reset();
    setPasswordVisibility(form, false);
    platformInput.value = normalizePlatformName(platform);
  }

  function entryKey({ platform, password }) {
    return JSON.stringify([normalizePlatformName(platform), password]);
  }

  function closeEditor(restoreFocus = true) {
    if (!activeEditor) return;
    const { editor, opener: editOpener, scrollY } = activeEditor;
    activeEditor = null;
    editor.remove();
    editOpener.setAttribute('aria-expanded', 'false');
    editOpener.removeAttribute('aria-controls');
    if (restoreFocus) {
      window.scrollTo(0, scrollY);
      editOpener.focus({ preventScroll: true });
    }
  }

  function openEditor(item, entry, editOpener, index) {
    if (activeEditor?.opener === editOpener) {
      closeEditor();
      return;
    }
    const rowTop = item.getBoundingClientRect().top;
    closeEditor(false);
    const scrollY = window.scrollY + item.getBoundingClientRect().top - rowTop;
    if (scrollY !== window.scrollY) window.scrollTo(0, scrollY);
    const editor = document.createElement('form');
    editor.className = 'password-entry-editor';
    editor.id = `password-entry-editor-${index + 1}`;
    populateEntryForm(editor);
    setPlatforms(editor.elements.namedItem('platform'), getBook(), normalizePlatformName(entry.platform));
    for (const field of ['shop_name', 'shop_id', 'shop_account']) {
      const fieldEl = editor.elements.namedItem(entryFieldNames[field]);
      fieldEl.value = entry[field];
      fieldEl.required = Boolean(entry[field].trim());
    }
    editor.elements.namedItem(entryFieldNames.password).value = entry.password;
    editor.querySelector('legend').textContent = '編輯店家密碼';
    editor.querySelector('[type="submit"]').textContent = '儲存修改';
    const feedback = document.createElement('p');
    feedback.setAttribute('role', 'alert');
    feedback.hidden = true;
    editor.append(feedback);
    const cancel = editor.querySelector('.entry-cancel-btn');
    cancel.hidden = false;
    cancel.textContent = '取消';
    cancel.addEventListener('click', () => closeEditor());
    editor.addEventListener('keydown', (event) => {
      if (event.key === 'Escape' && !busy) {
        event.preventDefault();
        closeEditor();
      }
    });
    editor.addEventListener('submit', async (event) => {
      event.preventDefault();
      const changed = readEntry(editor);
      const saved = await update('儲存失敗', async () => {
        const entries = getBookEntries(getBook()).map((record) =>
          record.platform === entry.platform && record.password === entry.password ? changed : record
        );
        await writeBook(createBookFromEntries(entries, '手動設定'));
      }, (type, message) => showFeedback(feedback, type, message));
      if (saved) {
        window.scrollTo(0, scrollY);
        editButtons.get(entryKey(changed))?.focus({ preventScroll: true });
      }
    });

    activeEditor = { editor, opener: editOpener, scrollY };
    editOpener.setAttribute('aria-expanded', 'true');
    editOpener.setAttribute('aria-controls', editor.id);
    item.append(editor);
    editor.elements.namedItem(entryFieldNames.shop_name).focus({ preventScroll: true });
  }

  function renderFilterChips(book, totalRows) {
    const counts = book?.meta.countsByPlatform ?? {};
    const entries = Object.entries(counts).filter(([, count]) => count > 0);
    filterBar.hidden = entries.length === 0;
    if (entries.length === 0) {
      filterBar.replaceChildren();
      activePlatformFilter = 'all';
      return;
    }

    const validKeys = new Set(['all', ...entries.map(([p]) => normalizePlatformName(p))]);
    if (!validKeys.has(activePlatformFilter)) {
      activePlatformFilter = 'all';
    }

    const chips = [];
    const allChip = document.createElement('button');
    allChip.type = 'button';
    allChip.className = `filter-chip${activePlatformFilter === 'all' ? ' is-active' : ''}`;
    allChip.setAttribute('aria-pressed', String(activePlatformFilter === 'all'));
    allChip.innerHTML = `<span>全部</span><span class="filter-chip-count">${totalRows}</span>`;
    allChip.addEventListener('click', () => {
      activePlatformFilter = 'all';
      renderFilteredList(getBook());
    });
    chips.push(allChip);

    for (const [platform, count] of entries) {
      const normalized = normalizePlatformName(platform);
      const spec = getPlatformSpec(normalized);
      const chip = document.createElement('button');
      chip.type = 'button';
      const isActive = activePlatformFilter === normalized;
      chip.className = `filter-chip${isActive ? ' is-active' : ''}`;
      if (spec) chip.dataset.platform = spec.id;
      chip.setAttribute('aria-pressed', String(isActive));

      const labelSpan = document.createElement('span');
      labelSpan.textContent = spec?.label || platform;
      const countSpan = document.createElement('span');
      countSpan.className = 'filter-chip-count';
      countSpan.textContent = String(count);

      chip.append(labelSpan, countSpan);
      chip.addEventListener('click', () => {
        activePlatformFilter = normalized;
        renderFilteredList(getBook());
      });
      chips.push(chip);
    }

    filterBar.replaceChildren(...chips);
  }

  function renderFilteredList(book) {
    closeEditor(false);
    editButtons.clear();
    const allRows = getBookEntries(book);
    renderFilterChips(book, allRows.length);

    const q = searchQuery.trim().toLowerCase();
    const visibleRows = allRows.filter((entry) => {
      if (activePlatformFilter !== 'all' && normalizePlatformName(entry.platform) !== activePlatformFilter) {
        return false;
      }
      if (!q) return true;
      const spec = getPlatformSpec(entry.platform);
      const haystack = [
        spec?.label || '',
        entry.platform || '',
        entry.shop_name || '',
        entry.shop_id || '',
        entry.shop_account || '',
      ].join(' ').toLowerCase();
      return haystack.includes(q);
    });

    if (allRows.length === 0) {
      filterCountEl.textContent = '';
      noMatchEl.hidden = true;
    } else if (visibleRows.length === allRows.length) {
      filterCountEl.textContent = `共 ${allRows.length} 筆`;
      noMatchEl.hidden = true;
    } else {
      filterCountEl.textContent = `顯示 ${visibleRows.length} / ${allRows.length} 筆`;
      noMatchEl.hidden = visibleRows.length > 0;
    }

    list.replaceChildren(...visibleRows.map((entry, index) => {
      const item = document.createElement('li');
      const identity = document.createElement('div');
      identity.className = 'password-entry-identity';
      const number = document.createElement('span');
      number.className = 'password-entry-number';
      number.textContent = String(index + 1).padStart(2, '0');
      number.setAttribute('aria-hidden', 'true');
      const details = document.createElement('div');
      details.className = 'password-entry-details';
      const title = document.createElement('strong');
      title.className = 'password-entry-name-line';
      const subtitle = document.createElement('div');
      const platform = getPlatformSpec(entry.platform);
      if (platform) item.dataset.platform = platform.id;
      const label = document.createElement('span');
      label.className = 'password-entry-platform';
      label.textContent = platform?.label || entry.platform;
      const shopName = entry.shop_name || '未命名店家';
      const shopNameSpan = document.createElement('span');
      shopNameSpan.className = 'password-entry-shop-name';
      shopNameSpan.textContent = shopName;
      const entryLabel = `${label.textContent} · ${shopName}`;
      title.append(label, shopNameSpan);
      subtitle.className = 'password-entry-meta';
      subtitle.textContent = [entry.shop_id, entry.shop_account].filter(Boolean).join(' · ') || '未填寫 ID / 帳號';
      details.append(title, subtitle);
      identity.append(number, details);

      const actions = document.createElement('div');
      actions.className = 'entry-row-actions';
      const edit = document.createElement('button');
      edit.type = 'button';
      edit.className = 'btn btn-quiet btn-xs';
      edit.textContent = '編輯';
      edit.setAttribute('aria-label', `編輯 ${entryLabel}`);
      edit.setAttribute('aria-expanded', 'false');
      edit.addEventListener('click', () => openEditor(item, entry, edit, index));
      editButtons.set(entryKey(entry), edit);

      const remove = document.createElement('button');
      remove.type = 'button';
      remove.className = 'btn btn-quiet-danger btn-xs';
      remove.textContent = '刪除';
      remove.setAttribute('aria-label', `刪除 ${entryLabel}`);
      remove.addEventListener('click', () => update('刪除失敗', async () => {
        const entries = getBookEntries(getBook()).filter((record) =>
          record.platform !== entry.platform || record.password !== entry.password
        );
        await writeBook(createBookFromEntries(entries, '手動設定'));
        resetEntry();
        notify('success', '已刪除這筆店家密碼。');
      }));

      actions.append(edit, remove);
      item.append(identity, actions);
      return item;
    }));
  }

  function renderEntries(book) {
    const rows = getBookEntries(book);
    const tag = byId('book-status-tag');
    tag.textContent = rows.length ? `${rows.length} 組密碼` : '尚未設定';
    tag.className = rows.length ? 'tag tag--ok' : 'tag tag--warn';
    clearButton.hidden = !rows.length;
    byId('book-empty-hint').hidden = !!rows.length;
    byId('book-summary').hidden = !book;
    searchWrap.hidden = rows.length === 0;
    byId('book-loaded-at').textContent = book ? new Date(book.meta.importedAt).toLocaleString('zh-TW') : '';
    byId('book-source-name').textContent = book?.meta.sourceFileName || '—';

    setPlatforms(platformInput, book, platformInput.value || normalizePlatformName(getActivePlatform()));
    renderFilteredList(book);
  }

  function render() {
    const book = getBook();
    const locked = busy || isLocked();
    opener.disabled = locked;
    closer.disabled = busy;
    toggleAddBtn.disabled = locked;
    toggleImportBtn.disabled = locked;

    if (book !== renderedBook) {
      renderEntries(book);
      renderedBook = book;
    }

    form.querySelector('fieldset').disabled = locked;
    if (activeEditor) activeEditor.editor.querySelector('fieldset').disabled = locked;
    for (const control of [clearButton, ...list.querySelectorAll('button')]) {
      control.disabled = locked;
    }
    for (const [button] of importButtons) button.disabled = locked;
  }

  function open() {
    if (busy || isLocked()) return;
    render();
    resetEntry();
    const hasEntries = getBookEntries(getBook()).length > 0;
    // First-time users immediately see the import drawer; existing users see the clean directory first.
    forceDrawer(hasEntries ? null : 'import');
    workspace.hidden = true;
    view.hidden = false;
    opener.classList.add('is-active');
    byId('settings-heading').focus();
  }

  function close() {
    closeEditor(false);
    resetEntry();
    view.hidden = true;
    workspace.hidden = false;
    opener.classList.remove('is-active');
    opener.focus();
  }

  async function update(errorPrefix, action, reportFeedback = notify) {
    if (busy || isLocked()) return;
    busy = true;
    reportFeedback(null, '');
    render();
    try {
      await action();
      return true;
    } catch (error) {
      reportFeedback('error', `${errorPrefix}：${error.message}`);
    } finally {
      busy = false;
      render();
    }
  }

  async function writeBook(book) {
    if (book) await savePasswordBook(book);
    else await clearPasswordBook();
    onBookChange(book);
  }

  toggleAddBtn.addEventListener('click', () => {
    resetEntry(activePlatformFilter !== 'all' ? activePlatformFilter : getActivePlatform());
    setDrawer('add');
  });

  toggleImportBtn.addEventListener('click', () => {
    setDrawer('import');
  });

  addCancelBtn.addEventListener('click', () => {
    forceDrawer(null);
  });

  searchInput.addEventListener('input', () => {
    searchQuery = searchInput.value;
    renderFilteredList(getBook());
  });

  for (const [button, accept] of importButtons) {
    button.addEventListener('click', () => {
      input.accept = accept;
      input.value = '';
      input.click();
    });
  }

  input.addEventListener('change', () => {
    const file = input.files[0];
    if (!file) return;
    update('匯入失敗', async () => {
      const name = file.name.toLowerCase();
      let book;
      if (name.endsWith('.csv')) {
        const bytes = await file.arrayBuffer();
        let text;
        try {
          text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
        } catch {
          text = new TextDecoder('big5', { fatal: true }).decode(bytes);
        }
        book = parsePasswordBookCsv(text, file.name);
      } else if (name.endsWith('.json')) {
        book = parseAndValidatePasswordBook(await file.text(), file.name);
      } else if (name.endsWith('.xlsx')) {
        book = parsePasswordBookXlsx(new Uint8Array(await file.arrayBuffer()), file.name);
      } else {
        throw new Error('請選取 JSON、CSV 或 XLSX 檔案');
      }
      await writeBook(book);
      resetEntry();
      forceDrawer(null);
      notify('success', `已匯入 ${book.meta.totalPasswords} 組店家密碼。`);
    });
  });

  form.addEventListener('submit', (event) => {
    event.preventDefault();
    const entry = readEntry(form);
    update('儲存失敗', async () => {
      const entries = getBookEntries(getBook());
      await writeBook(createBookFromEntries([...entries, entry], '手動設定'));
      resetEntry(entry.platform);
      notify('success', '已儲存店家密碼。');
    });
  });

  clearButton.addEventListener('click', () => {
    if (!window.confirm('清除儲存在此瀏覽器的整份密碼本？')) return;
    update('清除失敗', async () => {
      searchQuery = '';
      searchInput.value = '';
      activePlatformFilter = 'all';
      await writeBook(null);
      resetEntry();
      forceDrawer('import');
      notify('success', '已清除本機密碼本。');
    });
  });

  opener.addEventListener('click', () => {
    if (!view.hidden) {
      close();
    } else {
      open();
    }
  });
  closer.addEventListener('click', close);

  return { notify, open, render };
}
