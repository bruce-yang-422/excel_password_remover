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
  const entryFields = byId('password-entry-template').content.cloneNode(true);
  for (const field of entryFields.querySelectorAll('input, select')) {
    field.setAttribute('autocomplete', 'off');
    field.setAttribute('data-1p-ignore', '');
    field.setAttribute('data-bwignore', '');
    field.setAttribute('data-lpignore', 'true');
    field.setAttribute('data-protonpass-ignore', 'true');
    field.setAttribute('data-form-type', 'other');
  }
  // Keep the report key masked without presenting it as a browser sign-in field.
  if (CSS.supports('-webkit-text-security', 'disc')) {
    entryFields.querySelector('.report-key-input').type = 'text';
  }

  function populateEntryForm(target) {
    target.setAttribute('autocomplete', 'off');
    target.append(entryFields.cloneNode(true));
  }

  populateEntryForm(form);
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

  function showFeedback(feedback, type, message) {
    feedback.hidden = !message;
    feedback.textContent = message || '';
    feedback.className = message ? `feedback-box feedback-box--${type}` : 'feedback-box';
  }

  function notify(type, message) {
    showFeedback(byId('book-feedback'), type, message);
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
    platformInput.value = normalizePlatformName(platform);
  }

  function entryKey({ platform, password }) {
    return JSON.stringify([normalizePlatformName(platform), password]);
  }

  function closeEditor(restoreFocus = true) {
    if (!activeEditor) return;
    const { editor, opener, scrollY } = activeEditor;
    activeEditor = null;
    editor.remove();
    opener.setAttribute('aria-expanded', 'false');
    opener.removeAttribute('aria-controls');
    if (restoreFocus) {
      window.scrollTo(0, scrollY);
      opener.focus({ preventScroll: true });
    }
  }

  function openEditor(item, entry, opener, index) {
    if (activeEditor?.opener === opener) {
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
      const input = editor.elements.namedItem(entryFieldNames[field]);
      input.value = entry[field];
      input.required = Boolean(entry[field].trim());
    }
    editor.elements.namedItem(entryFieldNames.password).value = entry.password;
    editor.querySelector('legend').textContent = '編輯店家密碼';
    editor.querySelector('[type="submit"]').textContent = '儲存修改';
    const feedback = document.createElement('p');
    feedback.setAttribute('role', 'alert');
    feedback.hidden = true;
    editor.append(feedback);
    const cancel = editor.querySelector('[type="button"]');
    cancel.hidden = false;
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

    activeEditor = { editor, opener, scrollY };
    opener.setAttribute('aria-expanded', 'true');
    opener.setAttribute('aria-controls', editor.id);
    item.append(editor);
    editor.elements.namedItem(entryFieldNames.shop_name).focus({ preventScroll: true });
  }

  function renderEntries(book) {
    closeEditor(false);
    editButtons.clear();
    const rows = getBookEntries(book);
    const tag = byId('book-status-tag');
    tag.textContent = rows.length ? `${rows.length} 組密碼` : '尚未設定';
    tag.className = rows.length ? 'tag tag--ok' : 'tag tag--warn';
    clearButton.hidden = !rows.length;
    byId('book-empty-hint').hidden = !!rows.length;
    byId('book-summary').hidden = !book;
    byId('book-loaded-at').textContent = book ? new Date(book.meta.importedAt).toLocaleString('zh-TW') : '';
    byId('book-source-name').textContent = book?.meta.sourceFileName || '—';
    const chips = byId('book-platforms-list');
    chips.replaceChildren(...Object.entries(book?.meta.countsByPlatform ?? {}).map(([platform, count]) => {
      const chip = document.createElement('span');
      chip.className = 'platform-chip';
      chip.textContent = `${getPlatformSpec(platform)?.label || platform} · ${count} 組`;
      return chip;
    }));

    setPlatforms(platformInput, book, platformInput.value || normalizePlatformName(getActivePlatform()));
    list.replaceChildren(...rows.map((entry, index) => {
      const item = document.createElement('li');
      const identity = document.createElement('div');
      identity.className = 'password-entry-identity';
      const number = document.createElement('span');
      number.className = 'password-entry-number';
      number.textContent = `${index + 1}.`;
      number.setAttribute('aria-hidden', 'true');
      const details = document.createElement('div');
      const title = document.createElement('strong');
      const subtitle = document.createElement('div');
      const platform = getPlatformSpec(entry.platform);
      if (platform) item.dataset.platform = platform.id;
      const label = document.createElement('span');
      label.className = 'password-entry-platform';
      label.textContent = platform?.label || entry.platform;
      const shopName = entry.shop_name || '未命名店家';
      const entryLabel = `${label.textContent} · ${shopName}`;
      title.append(label, ' ', shopName);
      subtitle.className = 'password-entry-meta';
      subtitle.textContent = [entry.shop_id, entry.shop_account].filter(Boolean).join(' · ');
      details.append(title, subtitle);
      identity.append(number, details);
      const actions = document.createElement('div');
      actions.className = 'settings-controls';
      const edit = document.createElement('button');
      edit.type = 'button';
      edit.className = 'btn btn-secondary btn-sm';
      edit.textContent = '編輯';
      edit.setAttribute('aria-label', `編輯 ${entryLabel}`);
      edit.setAttribute('aria-expanded', 'false');
      edit.addEventListener('click', () => openEditor(item, entry, edit, index));
      editButtons.set(entryKey(entry), edit);
      const remove = document.createElement('button');
      remove.type = 'button';
      remove.className = 'btn btn-danger-ghost btn-sm';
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

  function render() {
    const book = getBook();
    const locked = busy || isLocked();
    opener.disabled = locked;
    closer.disabled = busy;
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
    workspace.hidden = true;
    view.hidden = false;
    byId('settings-heading').focus();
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
      await writeBook(null);
      resetEntry();
      notify('success', '已清除本機密碼本。');
    });
  });
  opener.addEventListener('click', open);
  closer.addEventListener('click', () => {
    closeEditor(false);
    resetEntry();
    view.hidden = true;
    workspace.hidden = false;
    opener.focus();
  });

  return { notify, open, render };
}
