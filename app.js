(() => {
  'use strict';

  /* ================= FEATURE FLAGS ================= */
  const FEATURES = {
    oneNoteExport: true,    // FEATURE: oneNoteExport – also needs the Settings switch
    globalFind:    true,    // FEATURE: globalFind
    copyTask:      true,    // FEATURE: copyTask
    releaseTabs:   true,    // FEATURE: releaseTabs – read-only tab per release in the Excel file
    boardView:     true,    // FEATURE: boardView
    tableView:     true     // FEATURE: tableView
  };

  /* ================= CONSTANTS & CONFIG ================= */
  const SCHEMA_VERSION = '2';
  const META_HEAD = ['Key', 'Value'];
  const REL_HEAD  = ['Release No', 'Status', 'Notes', 'Created', 'Completed On'];
  const USER_HEAD = ['User', 'Added'];
  const TASK_HEAD = ['Release No', 'Task ID', 'User', 'Task Name', 'Description', 'Analysis', 'Remarks', 'Status', 'Last Updated'];
  const COMP_HEAD = ['Comp ID', 'Task ID', 'Type', 'Env', 'Name', 'New', 'Done', 'Change Notes', 'Added', 'Updated'];
  const IMG_HEAD  = ['Image ID', 'Task ID', 'Where', 'File Name', 'Added By', 'Added On', 'Deleted'];
  const COMMENT_HEAD = ['Comment ID', 'Task ID', 'User', 'Comment', 'Created At'];

  const ENVS = ['DWLG', 'DDLG', 'DILG', 'PROD'];
  const ENV_LETTER = { DWLG: 'W', DDLG: 'D', DILG: 'I', PROD: 'P' };
  const LETTER_ENV = { DDLG: true, DILG: true };
  const LETTERS = 'ABCDEFGHIJ';
  const COMP_TYPES = ['COBOL', 'COPYBOOK', 'JCL', 'TABLE', 'FILES', 'COMPILE'];
  const CLASH_TYPES = new Set(['COBOL', 'COPYBOOK', 'JCL', 'TABLE', 'FILES']);
  const TYPE_LABEL = {
    COBOL: 'COBOL', COPYBOOK: 'Copybook', JCL: 'JCL', TABLE: 'Table', FILES: 'Files', COMPILE: 'Compile'
  };
  const componentNewLabel = type => `Create new ${type === 'FILES' ? 'File' : TYPE_LABEL[type] || type}`;
  const componentExportTitle = c => `${c.isNew ? componentNewLabel(c.type) : TYPE_LABEL[c.type] || c.type}${c.env ? ` – ${c.env}` : ''}`;
  const REL_STATUSES = ['Upcoming', 'In Progress', 'On Hold', 'Completed'];
  const TASK_STATUSES = ['Not Started', 'In Progress', 'Completed', 'On Hold'];
  const TASK_STATUS_SET = new Set(TASK_STATUSES);
  const REL_STATUS_SET = new Set(REL_STATUSES);
  const STATUS_BADGE = new Map([
    ['Not Started', 'b-ns'], ['In Progress', 'b-ip'], ['Completed', 'b-c'], ['On Hold', 'b-h']
  ]);
  const REL_BADGE = new Map([
    ['Upcoming', 'rb-up'], ['In Progress', 'rb-ip'], ['On Hold', 'rb-oh'], ['Completed', 'rb-cp']
  ]);
  const KNOWN_SHEETS = new Set(['meta', 'releases', 'users', 'tasks', 'components', 'images', 'comments']);
  const MAX_FILE_BYTES = 15 * 1024 * 1024;
  const MAX_NOTE_WARN = 30000;
  const NAME_RE = /^[A-Z0-9@#$§]{1,8}$/;
  const IMG_TAG_RE = /\[img:([A-Za-z0-9_-]+)\]/g;
  const EDIT_ICON = '<svg class="action-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>';
  const COPY_ICON = '<svg class="action-icon" viewBox="0 0 24 24" aria-hidden="true"><rect x="8" y="8" width="13" height="13" rx="2"/><path d="M16 8V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h3"/></svg>';
  const EXPORT_ICON = '<svg class="action-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 16V4m0 0L7 9m5-5 5 5"/><path d="M5 14v5h14v-5"/></svg>';
  const DELETE_ICON = '<svg class="action-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m4 4v6m4-6v6"/></svg>';
  const CLOSE_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
  const ACCEPT_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 4 4L19 6"/></svg>';
  const USER_ICON = '<svg class="action-icon" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="8" r="3.5"/><path d="M5 21a7 7 0 0 1 14 0"/></svg>';
  const SUN_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2m0 16v2M4.93 4.93l1.42 1.42m11.3 11.3 1.42 1.42M2 12h2m16 0h2M4.93 19.07l1.42-1.42m11.3-11.3 1.42-1.42"/></svg>';
  const MOON_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20.5 15.5A8.5 8.5 0 0 1 8.5 3.5 8.5 8.5 0 1 0 20.5 15.5Z"/></svg>';
  const FULLSCREEN_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M8 3H3v5M16 3h5v5M21 16v5h-5M9 21H3v-6"></path></svg>';
  const EXIT_FULLSCREEN_ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 8h5V3M21 8h-5V3M16 21v-5h5M8 16v5H3"></path></svg>';

  const LS_USER = 'releaseTracker.user';
  const LS_VIEW = 'releaseTracker.view';
  const LS_CONFIRM = 'releaseTracker.confirmStatus';
  const LS_ONENOTE = 'releaseTracker.oneNote';
  const LS_THEME = 'releaseTracker.theme';
  const LS_SHOW_WARNINGS = 'releaseTracker.showWarnings';
  const LS_SHOW_ACCEPT_WARNING_CHANGES = 'releaseTracker.showAcceptWarningChanges';
  const LS_SHOW_SUGGESTIONS = 'releaseTracker.showSuggestions';
  const LS_APPROVE_SELECTED = 'releaseTracker.approveSelected';

  const MSG = {
    addUpcoming: 'Upcoming release can only have tasks, not changes. Set the release to In Progress to add changes.',
    addOnHold: 'This release is On Hold. Set it to In Progress to add or change components.',
    addCompleted: 'This release is Completed. Reopen it to make changes.',
    startTaskBlocked: 'This release is not In Progress. Start the release before starting its tasks.',
    notStartedWithTicks: 'Some components are ticked. Please mark this task On Hold instead.',
    chkDisabled: 'Set the task to In Progress to tick components.',
    excelLocked: 'Could not write to the Excel file. If it is open in Excel, close it and try again.'
  };

  const hasFS = typeof window.showOpenFilePicker === 'function' && typeof window.showSaveFilePicker === 'function';
  const BUNDLED_SCREENSHOT_DATA = [];

  const BUNDLED_SCREENSHOTS = new Map();
  const bundledScreenshotBlobs = new Map();
  function bundledScreenshotBlob(id, fileName) {
    const stem = String(fileName || '').replace(/\.png$/i, '').toUpperCase();
    const key = String(id || stem).toUpperCase();
    const index = BUNDLED_SCREENSHOTS.get(key) ?? BUNDLED_SCREENSHOTS.get(stem);
    if (index === undefined) return null;
    if (bundledScreenshotBlobs.has(index)) return bundledScreenshotBlobs.get(index);
    const binary = atob(BUNDLED_SCREENSHOT_DATA[index]);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    const blob = new Blob([bytes], { type: 'image/png' });
    bundledScreenshotBlobs.set(index, blob);
    return blob;
  }
  const browserImageUrls = new Map();
  const browserImageLoads = new Map();
  const $ = s => document.querySelector(s);

  /* ================= STATE ================= */
  let state = emptyState();
  let extraSheets = new Map(); // preserve any unknown sheets user added in Excel
  let storageMode = 'none';    // 'server' | 'fs' | 'idb'
  let serverInfo = null;
  let handle = null;
  let currentFileName = 'Release_Tracker.xlsx';
  let fileLastModified = null;
  let lastSaved = null;
  let saveErr = '';
  let dirtyCount = 0;

  let curUser = '*';
  let F_rel = null;            // '__all' | release name
  let F_status = '';
  let F_assignee = '';
  let F_sel = null;            // selected task ID
  let F_compId = null;         // open component ID (if on component page)
  let F_editCompNotes = false;
  let F_taskTab = 'components';// 'components' | 'analysis' | 'allchanges'
  let F_completedOpen = false;
  let view = 'list';
  let confirmStatus = true;
  let showTaskExport = false;
  let showWarnings = true;
  let showAcceptWarningChanges = true;
  let showSuggestions = true;
  let showApproveSelected = false;
  let drawerOpen = false;
  let commitQueue = Promise.resolve();
  let autosaveTimer = null;
  let taskIdClickTimer = null;
  let activeEditorSaveFn = null;

  function emptyState() {
    return { meta: { schema: SCHEMA_VERSION }, releases: [], users: [], tasks: [], components: [], images: [], comments: [] };
  }

  /* ================= HELPERS ================= */
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));
  const norm = s => String(s ?? '').trim().toLowerCase();
  const natural = (a, b) => String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
  const nowStr = () => new Date().toLocaleString('en-IN', {
    day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit', hour12: true
  });
  const lsGet = k => { try { return localStorage.getItem(k); } catch { return null; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch {} };
  const readLocalToggle = (key, fallback) => {
    const value = lsGet(key);
    return value === null ? fallback : value === '1';
  };
  const bindLocalToggle = (input, key, onChange) => input.addEventListener('change', e => {
    const value = e.target.checked;
    lsSet(key, value ? '1' : '0');
    onChange(value);
  });

  const isEveryone = () => !curUser || curUser === '*';
  const findRelease = n => state.releases.find(r => norm(r.name) === norm(n));
  const findUser = n => state.users.find(u => norm(u.name) === norm(n));
  const findTask = id => state.tasks.find(t => norm(t.id) === norm(id));
  const findComp = cid => state.components.find(c => norm(c.id) === norm(cid));
  const compsOfTask = tid => state.components.filter(c => norm(c.taskId) === norm(tid));
  const assigneeMatch = t => !F_assignee || norm(t.user) === norm(F_assignee);
  const isOwnerOfTask = t => !isEveryone() && norm(t.user) === norm(curUser);
  const safeTaskStatus = s => TASK_STATUS_SET.has(String(s || '').trim()) ? String(s).trim() : 'Not Started';
  const safeRelStatus = s => REL_STATUS_SET.has(String(s || '').trim()) ? String(s).trim() : 'Upcoming';
  const relOfTask = t => findRelease(t?.release);

  function relBlockedMsg(rel, kind = 'changes') {
    if (!rel) return '';
    if (rel.status === 'Completed') return MSG.addCompleted;
    if (kind === 'task') return '';
    if (rel.status === 'Upcoming') return MSG.addUpcoming;
    if (rel.status === 'On Hold') return MSG.addOnHold;
    return '';
  }

  function convertJcl(name, fromEnv, toEnv) {
    const clean = String(name || '').trim().toUpperCase();
    if (clean.length !== 8 || !ENV_LETTER[fromEnv] || !ENV_LETTER[toEnv]) return null;
    const c6 = clean[5];
    const digit = /[0-9]/.test(c6) ? Number(c6) : LETTERS.indexOf(c6);
    if (digit < 0) return null;
    const warn = [];
    if (clean[1] !== ENV_LETTER[fromEnv]) warn.push(`2nd letter of a ${fromEnv} name should be ${ENV_LETTER[fromEnv]}`);
    if (LETTER_ENV[fromEnv] ? /[0-9]/.test(c6) : LETTERS.includes(c6)) {
      warn.push(`${fromEnv} names use a ${LETTER_ENV[fromEnv] ? 'letter (A–J)' : 'digit'} in position 6`);
    }
    const converted = clean[0] + ENV_LETTER[toEnv] + clean.slice(2, 5)
      + (LETTER_ENV[toEnv] ? LETTERS[digit] : String(digit)) + clean.slice(6);
    return { name: converted, warn: warn.join('; ') };
  }

  function jclEnvironmentWarnings(name, env) {
    const clean = String(name || '').trim().toUpperCase();
    if (clean.length !== 8) return [];
    const warnings = [];
    if (ENV_LETTER[env] && clean[1] !== ENV_LETTER[env]) {
      warnings.push(`${clean}: the 2nd letter of a ${env} name should be ${ENV_LETTER[env]}.`);
    }
    if (LETTER_ENV[env] && !LETTERS.includes(clean[5])) {
      warnings.push(`${clean}: ${env} names use a letter (A–J) in position 6.`);
    } else if (ENV_LETTER[env] && !LETTER_ENV[env] && !/[0-9]/.test(clean[5])) {
      warnings.push(`${clean}: ${env} names use a digit in position 6.`);
    }
    return warnings;
  }

  function correctJclNameForEnv(name, env) {
    const clean = String(name || '').trim().toUpperCase();
    if (clean.length !== 8 || !ENV_LETTER[env]) return null;
    const chars = clean.split('');
    chars[1] = ENV_LETTER[env];
    if (LETTER_ENV[env]) {
      if (/^[0-9]$/.test(chars[5])) chars[5] = LETTERS[Number(chars[5])];
      else if (!LETTERS.includes(chars[5])) return null;
    } else if (!/^[0-9]$/.test(chars[5])) {
      const index = LETTERS.indexOf(chars[5]);
      if (index < 0) return null;
      chars[5] = String(index);
    }
    const corrected = chars.join('');
    return jclEnvironmentWarnings(corrected, env).length ? null : corrected;
  }

  function jclEnvironmentWarningGroups(items) {
    const groups = new Map();
    items.filter(item => item.type === 'JCL').forEach(item => {
      const messages = jclEnvironmentWarnings(item.name, item.env);
      if (!messages.length) return;
      const key = `${item.env}|${norm(item.name)}`;
      groups.set(key, { key, env: item.env, name: item.name, messages });
    });
    return [...groups.values()];
  }

  function replaceJclNameTokens(line, oldName, newName) {
    let changed = false;
    const value = String(line).split(/(\s+|[,;]+)/).map((part, index) => {
      if (index % 2 || norm(part) !== norm(oldName)) return part;
      changed = true;
      return newName;
    }).join('');
    return { value, changed };
  }

  function loadJobFromTable(table) {
    const match = /^[A-Z0-9]{2}TB\d*?(\d{2})$/.exec(String(table || '').trim().toUpperCase());
    return match ? `EP§880${match[1]}` : null;
  }

  function nextCompId() {
    let max = 0;
    state.components.forEach(c => {
      const m = /^C(\d+)$/i.exec(String(c.id || '').trim());
      if (m) max = Math.max(max, Number(m[1]));
    });
    return 'C' + String(max + 1).padStart(4, '0');
  }

  function nextCommentId() {
    let max = 0;
    (state.comments || []).forEach(c => {
      const m = /^CM(\d+)$/i.exec(String(c.id || '').trim());
      if (m) max = Math.max(max, Number(m[1]));
    });
    return `CM${String(max + 1).padStart(6, '0')}`;
  }

  function formatCommentTime(value) {
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return String(value || '');
    return date.toLocaleString('en-IN', {
      day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit', hour12: true
    });
  }

  function nextImageNumForTask(taskId) {
    let max = 0;
    const prefix = `T${String(taskId).replace(/[^A-Za-z0-9_-]/g, '')}-`.toLowerCase();
    state.images.forEach(img => {
      if (norm(img.taskId) !== norm(taskId)) return;
      const id = String(img.id || '').trim();
      if (id.toLowerCase().startsWith(prefix)) {
        const n = Number(id.slice(prefix.length));
        if (Number.isFinite(n)) max = Math.max(max, n);
      }
    });
    return max + 1;
  }

  function relAgo(ts) {
    if (!ts) return 'Connected';
    const sec = Math.floor((Date.now() - ts) / 1000);
    if (sec < 5) return 'Saved just now';
    if (sec < 60) return `Saved ${sec}s ago`;
    const min = Math.floor(sec / 60);
    return `Saved ${min}m ago`;
  }

  function toast(msg, type = '', duration = 3400) {
    const box = $('#toast');
    const el = document.createElement('div');
    el.className = `t ${type}`;
    el.textContent = msg;
    box.appendChild(el);
    setTimeout(() => el.remove(), duration);
  }

  function toastUndo(msg, undoFn) {
    const box = $('#toast');
    const el = document.createElement('div');
    el.className = 't ok';
    el.innerHTML = `<span>${esc(msg)}</span><button type="button">Undo</button>`;
    const tm = setTimeout(() => el.remove(), 7000);
    el.querySelector('button').addEventListener('click', () => {
      clearTimeout(tm);
      el.remove();
      undoFn();
    });
    box.appendChild(el);
  }

  async function copyText(txt) {
    try {
      await navigator.clipboard.writeText(txt);
      return true;
    } catch {
      const ta = document.createElement('textarea');
      ta.value = txt;
      ta.className = 'copy-helper';
      document.body.appendChild(ta);
      ta.select();
      let ok = false;
      try { ok = document.execCommand('copy'); } catch {}
      ta.remove();
      return ok;
    }
  }

  function triggerBlobDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function sanitizeSheetName(raw, usedSet) {
    let base = String(raw || 'Release').replace(/[\\/?*[\]:]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Release';
    let candidate = base;
    let i = 2;
    while (usedSet.has(candidate.toLowerCase()) || KNOWN_SHEETS.has(candidate.toLowerCase())) {
      const suf = ` (${i++})`;
      candidate = (base.slice(0, Math.max(1, 31 - suf.length)) + suf).slice(0, 31);
    }
    usedSet.add(candidate.toLowerCase());
    return candidate;
  }

  function forceStringCells(ws) {
    Object.keys(ws).forEach(addr => {
      if (addr.startsWith('!')) return;
      const cell = ws[addr];
      if (cell && typeof cell === 'object' && typeof cell.v === 'string' && /^[\s]*[=+\-@\t\r]/.test(cell.v)) {
        cell.t = 's';
        delete cell.f;
      }
    });
  }

  function isValidXlsxBytes(buf) {
    if (!buf || buf.byteLength < 4 || buf.byteLength > MAX_FILE_BYTES) return false;
    const u = new Uint8Array(buf, 0, 4);
    return u[0] === 0x50 && u[1] === 0x4b && u[2] === 0x03 && u[3] === 0x04;
  }

  /* ================= THEME ================= */
  function applyTheme(t) {
    document.documentElement.setAttribute('data-theme', t);
    lsSet(LS_THEME, t);
    const b = $('#btnTheme');
    if (b) {
      b.innerHTML = t === 'dark' ? SUN_ICON : MOON_ICON;
      b.title = t === 'dark' ? 'Switch to light theme' : 'Switch to dark theme';
      b.setAttribute('aria-label', b.title);
    }
  }
  function initTheme() {
    const saved = lsGet(LS_THEME);
    if (saved === 'dark' || saved === 'light') { applyTheme(saved); return; }
    applyTheme(window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
  }

  /* ================= INDEXEDDB ================= */
  function idb() {
    return new Promise((res, rej) => {
      const r = indexedDB.open('release-tracker-v2', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('kv');
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  }
  async function kvSet(k, v) {
    try {
      const d = await idb();
      await new Promise((res, rej) => {
        const tx = d.transaction('kv', 'readwrite');
        tx.objectStore('kv').put(v, k);
        tx.oncomplete = res;
        tx.onerror = () => rej(tx.error);
      });
    } catch {}
  }
  async function kvGet(k) {
    try {
      const d = await idb();
      return await new Promise((res, rej) => {
        const tx = d.transaction('kv', 'readonly');
        const q = tx.objectStore('kv').get(k);
        q.onsuccess = () => res(q.result);
        q.onerror = () => rej(q.error);
      });
    } catch { return undefined; }
  }

  async function persistFileHandle(h) {
    await kvSet('handle', h);
    const saved = await kvGet('handle');
    if (!saved || typeof h.isSameEntry !== 'function' || !(await h.isSameEntry(saved))) {
      throw new Error('Could not remember the selected workbook in this browser. Check browser storage permissions and try again.');
    }
  }

  /* ================= DIALOGS ================= */
  function modal(html, wide = false, container = document.body) {
    const ov = document.createElement('div');
    ov.className = 'overlay';
    ov.innerHTML = `<div class="dlg ${wide ? 'dlg-wide' : ''}" role="dialog" aria-modal="true">${html}</div>`;
    container.appendChild(ov);
    return ov;
  }

  function renderAttributes(attributes) {
    return Object.entries(attributes)
      .filter(([, value]) => value !== false && value != null)
      .map(([name, value]) => value === true ? name : `${name}="${esc(value)}"`)
      .join(' ');
  }

  function renderButton({ className = 'btn', icon = '', text = '', attrs = {} } = {}) {
    const attributes = renderAttributes({ type: 'button', class: className, ...attrs });
    return `<button ${attributes}>${icon}${esc(text)}</button>`;
  }

  function renderDismissButton({ attrs = {}, title = 'Dismiss warning', ariaLabel = title } = {}) {
    return renderButton({
      icon: CLOSE_ICON,
      className: 'suggestion-dismiss',
      attrs: { ...attrs, title, 'aria-label': ariaLabel }
    });
  }

  function renderAcceptButton({ attrs = {}, title = 'Correct this JCL name', ariaLabel = title, disabled = false, className = 'warning-accept' } = {}) {
    return renderButton({
      icon: ACCEPT_ICON,
      className,
      attrs: { ...attrs, title, 'aria-label': ariaLabel, disabled }
    });
  }

  function renderSuggestionAcceptButton({ attrs = {}, accepted = false, ariaLabel = 'Accept this suggestion' } = {}) {
    return renderAcceptButton({
      attrs,
      className: `warning-accept suggestion-accept${accepted ? ' accepted' : ''}`,
      title: accepted ? 'Suggestion accepted' : 'Accept this suggestion',
      ariaLabel: accepted ? `Accepted: ${ariaLabel}` : ariaLabel,
      disabled: accepted
    });
  }

  function renderWarningRow(messageHtml, ...actions) {
    return `<div class="prev-warn"><span>⚠ ${messageHtml}</span>${actions.filter(Boolean).join('')}</div>`;
  }

  function checkboxOption(id, label, checked) {
    return `<label class="opt"><input type="checkbox" id="${esc(id)}"${checked ? ' checked' : ''}><span>${esc(label)}</span></label>`;
  }

  function formField({ id, label, value = '', type = 'text', rows = 0, placeholder = '', wrapperClass = '', list = '', autocomplete = '', readOnly = false } = {}) {
    const wrapper = wrapperClass ? `<div class="${esc(wrapperClass)}">` : '';
    const fieldAttrs = { id, placeholder: placeholder || null, list: list || null, autocomplete: autocomplete || null, readonly: readOnly };
    const control = rows
      ? `<textarea ${renderAttributes({ ...fieldAttrs, rows })}>${esc(value)}</textarea>`
      : `<input ${renderAttributes({ ...fieldAttrs, type, value })}>`;
    return `${wrapper}<label for="${esc(id)}">${esc(label)}</label>${control}${wrapperClass ? '</div>' : ''}`;
  }

  function alertBox(title, msg) {
    return new Promise(res => {
      const ov = modal(`
        <h3>${esc(title)}</h3>
        <p>${esc(msg)}</p>
        <div class="dact">${renderButton({ text: 'OK', attrs: { 'data-a': 'ok' } })}</div>
      `);
      const done = () => { document.removeEventListener('keydown', kd); ov.remove(); res(); };
      const kd = e => { if (e.key === 'Escape' || e.key === 'Enter') done(); };
      document.addEventListener('keydown', kd);
      ov.addEventListener('click', e => { if (e.target === ov || e.target.dataset.a === 'ok') done(); });
    });
  }

  function confirmBox(title, line1, line2 = '', okLabel = 'Yes', noLabel = 'No', danger = false) {
    return new Promise(res => {
      const ov = modal(`
        <h3>${esc(title)}</h3>
        <p>${esc(line1)}</p>
        ${line2 ? `<p class="muted-text">${esc(line2)}</p>` : ''}
        <div class="dact">
          ${renderButton({ className: 'btn ghost', text: noLabel, attrs: { 'data-a': 'no' } })}
          ${renderButton({ className: `btn ${danger ? 'danger' : ''}`, text: okLabel, attrs: { 'data-a': 'yes' } })}
        </div>
      `);
      const done = v => { document.removeEventListener('keydown', kd); ov.remove(); res(v); };
      const kd = e => {
        if (e.key === 'Escape') done(false);
        if (e.key === 'Enter') done(true);
      };
      document.addEventListener('keydown', kd);
      ov.addEventListener('click', e => {
        const a = e.target.dataset.a;
        if (a === 'yes') done(true);
        else if (a === 'no' || e.target === ov) done(false);
      });
    });
  }

  async function renameTaskId(oldId, newId) {
    const nextId = String(newId || '').trim();
    if (!nextId) return alertBox('Invalid task number', 'Task number cannot be empty.');
    if (norm(oldId) === norm(nextId)) { renderAll(); return; }
    const duplicate = findTask(nextId);
    if (duplicate) return alertBox('Duplicate task number', `Task ${nextId} already exists in ${duplicate.release}.`);
    const confirmed = await confirmBox(
      'Change task number?',
      `Task #${oldId} will be changed to #${nextId}.`,
      'This will change the task number permanently.',
      'Change task number',
      'Cancel'
    );
    if (!confirmed) { renderAll(); return; }

    try {
      await commit(() => {
        const task = findTask(oldId);
        if (!task) throw new Error(`Task #${oldId} is no longer available.`);
        const existing = findTask(nextId);
        if (existing && norm(existing.id) !== norm(oldId)) {
          throw new Error(`Task ${nextId} already exists in ${existing.release}.`);
        }
        task.id = nextId;
        task.updated = nowStr();
        state.components.forEach(c => { if (norm(c.taskId) === norm(oldId)) c.taskId = nextId; });
        state.images.forEach(i => { if (norm(i.taskId) === norm(oldId)) i.taskId = nextId; });
        (state.comments || []).forEach(c => { if (norm(c.taskId) === norm(oldId)) c.taskId = nextId; });
      });
      if (norm(F_sel) === norm(oldId)) {
        F_sel = nextId;
        if (F_compId) location.hash = `#/task/${encodeURIComponent(nextId)}/comp/${encodeURIComponent(F_compId)}`;
      }
      renderAll();
      toast(
        `Task number changed to #${nextId}.${storageMode === 'idb' ? ' Export .xlsx to save it to Excel.' : ''}`,
        'ok'
      );
    } catch (err) {
      renderAll();
      alertBox('Could not change task number', err.message);
    }
  }

  function openDeleteTaskConfirmation(taskId) {
    const task = findTask(taskId);
    if (!task) return;
    const ov = modal(`
      <h3>Delete task #${esc(task.id)}?</h3>
      <p>Export the task before deleting it. Deleting the task also removes its components, comments, and screenshot references.</p>
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ className: 'btn ghost', icon: EXPORT_ICON, text: 'Export task', attrs: { 'data-a': 'export' } })}
        ${renderButton({ className: 'btn task-delete-btn', text: 'Delete task', attrs: { 'data-a': 'delete' } })}
      </div>
    `);
    ov.addEventListener('click', async e => {
      const action = e.target.dataset.a;
      if (action === 'cancel' || e.target === ov) { ov.remove(); return; }
      if (action === 'export') { openTaskExportPreview(task.id); return; }
      if (action !== 'delete') return;

      try {
        await commit(() => {
          const target = findTask(task.id);
          if (!target) throw new Error(`Task #${task.id} is no longer available.`);
          state.tasks = state.tasks.filter(t => norm(t.id) !== norm(task.id));
          state.components = state.components.filter(c => norm(c.taskId) !== norm(task.id));
          state.images = state.images.filter(i => norm(i.taskId) !== norm(task.id));
          state.comments = (state.comments || []).filter(c => norm(c.taskId) !== norm(task.id));
        });
        if (norm(F_sel) === norm(task.id)) {
          F_sel = null;
          F_compId = null;
          drawerOpen = false;
          location.hash = '';
        }
        ov.remove();
        renderAll();
        toast(`Task #${task.id} deleted.`, 'ok');
      } catch (err) {
        ov.remove();
        alertBox('Could not delete task', err.message);
      }
    });
  }

  /* ================= EXCEL SCHEMA 2 I/O (NO MIGRATION) ================= */
  function checkSheetJs() {
    if (typeof window.XLSX === 'undefined') throw new Error('SheetJS (vendor/xlsx.full.min.js) failed to load.');
  }

  function isSchema2Workbook(wb) {
    const ms = wb.Sheets['Meta'];
    if (!ms) return false;
    const rows = XLSX.utils.sheet_to_json(ms, { defval: '', raw: false });
    const rec = rows.find(r => String(r['Key'] || '').trim().toLowerCase() === 'schema');
    return Boolean(rec && String(rec['Value'] || '').trim() === SCHEMA_VERSION);
  }

  function workbookToState(wb) {
    if (!isSchema2Workbook(wb)) {
      const err = new Error('This Excel file uses a different schema (not Schema 2). No data was modified or deleted. Please choose a Schema 2 Excel file or create a new Excel file.');
      err.code = 'SCHEMA_MISMATCH';
      throw err;
    }

    const out = emptyState();
    extraSheets = new Map();
    wb.SheetNames.forEach(name => {
      if (!KNOWN_SHEETS.has(name.toLowerCase()) && !state.releases.some(r => r.name === name)) {
        extraSheets.set(name, wb.Sheets[name]);
      }
    });

    if (wb.Sheets['Releases']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Releases'], { defval: '', raw: false }).forEach(r => {
        const name = String(r['Release No'] ?? '').trim();
        if (!name || out.releases.some(x => norm(x.name) === norm(name))) return;
        out.releases.push({
          name,
          status: safeRelStatus(r['Status']),
          notes: String(r['Notes'] ?? ''),
          created: String(r['Created'] ?? ''),
          completedOn: String(r['Completed On'] ?? '')
        });
      });
    }
    if (wb.Sheets['Users']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Users'], { defval: '', raw: false }).forEach(r => {
        const name = String(r['User'] ?? '').trim();
        if (!name || out.users.some(x => norm(x.name) === norm(name))) return;
        out.users.push({ name, created: String(r['Added'] ?? '') });
      });
    }
    if (wb.Sheets['Tasks']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Tasks'], { defval: '', raw: false }).forEach(r => {
        const id = String(r['Task ID'] ?? '').trim();
        if (!id || out.tasks.some(x => norm(x.id) === norm(id))) return;
        out.tasks.push({
          release: String(r['Release No'] ?? '').trim(),
          id,
          user: String(r['User'] ?? '').trim(),
          name: String(r['Task Name'] ?? '').trim(),
          desc: String(r['Description'] ?? ''),
          analysis: String(r['Analysis'] ?? ''),
          remarks: String(r['Remarks'] ?? ''),
          status: safeTaskStatus(r['Status']),
          updated: String(r['Last Updated'] ?? '')
        });
      });
    }
    if (wb.Sheets['Components']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Components'], { defval: '', raw: false }).forEach(r => {
        const id = String(r['Comp ID'] ?? '').trim();
        const taskId = String(r['Task ID'] ?? '').trim();
        const type = String(r['Type'] ?? '').trim().toUpperCase();
        const nameRaw = String(r['Name'] ?? '').trim();
        if (!id || !taskId || !COMP_TYPES.includes(type) || !nameRaw) return;
        const env = type === 'JCL' ? String(r['Env'] ?? '').trim().toUpperCase() : '';
        const name = type === 'FILES' ? nameRaw : nameRaw.toUpperCase();
        const isNew = String(r['New'] ?? '').trim().toUpperCase() === 'TRUE';
        const done = String(r['Done'] ?? '').trim().toUpperCase() === 'TRUE';
        out.components.push({
          id, taskId, type, env, name, isNew, done,
          notes: String(r['Change Notes'] ?? ''),
          added: String(r['Added'] ?? ''),
          updated: String(r['Updated'] ?? '')
        });
      });
    }
    if (wb.Sheets['Images']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Images'], { defval: '', raw: false }).forEach(r => {
        const id = String(r['Image ID'] ?? '').trim();
        const taskId = String(r['Task ID'] ?? '').trim();
        if (!id || !taskId) return;
        out.images.push({
          id, taskId,
          where: String(r['Where'] ?? ''),
          fileName: String(r['File Name'] ?? `${id}.png`),
          addedBy: String(r['Added By'] ?? ''),
          addedOn: String(r['Added On'] ?? ''),
          deleted: String(r['Deleted'] ?? '').trim().toUpperCase() === 'TRUE'
        });
      });
    }
    if (wb.Sheets['Comments']) {
      XLSX.utils.sheet_to_json(wb.Sheets['Comments'], { defval: '', raw: false }).forEach(r => {
        const id = String(r['Comment ID'] ?? '').trim();
        const taskId = String(r['Task ID'] ?? '').trim();
        const user = String(r['User'] ?? '').trim();
        const text = String(r['Comment'] ?? '').trim();
        if (!id || !text || !out.tasks.some(t => norm(t.id) === norm(taskId)) ||
            !out.users.some(u => norm(u.name) === norm(user)) ||
            out.comments.some(c => norm(c.id) === norm(id))) return;
        out.comments.push({ id, taskId, user, text, createdAt: String(r['Created At'] ?? '') });
      });
    }
    return out;
  }

  function stateToWorkbook() {
    checkSheetJs();
    const wb = XLSX.utils.book_new();
    const addSheet = (name, head, rows, cols) => {
      const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
      if (cols) ws['!cols'] = cols.map(wch => ({ wch }));
      forceStringCells(ws);
      XLSX.utils.book_append_sheet(wb, ws, name);
    };

    addSheet('Meta', META_HEAD, [['schema', SCHEMA_VERSION]], [16, 16]);
    addSheet('Releases', REL_HEAD, state.releases.map(r => [r.name, r.status, r.notes, r.created, r.completedOn || '']), [18, 14, 34, 22, 22]);
    addSheet('Users', USER_HEAD, state.users.map(u => [u.name, u.created]), [24, 22]);
    addSheet('Tasks', TASK_HEAD, state.tasks.map(t => [t.release, t.id, t.user, t.name, t.desc, t.analysis, t.remarks, t.status, t.updated]), [16, 10, 16, 28, 36, 36, 30, 14, 22]);
    addSheet('Components', COMP_HEAD, state.components.map(c => [c.id, c.taskId, c.type, c.env, c.name, c.isNew ? 'TRUE' : 'FALSE', c.done ? 'TRUE' : 'FALSE', c.notes, c.added, c.updated]), [10, 10, 12, 8, 28, 8, 8, 46, 22, 22]);
    addSheet('Images', IMG_HEAD, state.images.map(i => [i.id, i.taskId, i.where, i.fileName, i.addedBy, i.addedOn, i.deleted ? 'TRUE' : 'FALSE']), [16, 10, 22, 20, 16, 22, 9]);
    addSheet('Comments', COMMENT_HEAD, (state.comments || []).map(c => [c.id, c.taskId, c.user, c.text, c.createdAt]), [16, 12, 20, 60, 26]);

    // Preserve unknown user sheets (except old read-only release tabs we rewrite below)
    const releaseSheetNames = new Set(state.releases.map(r => r.name.toLowerCase()));
    extraSheets.forEach((ws, name) => {
      if (!releaseSheetNames.has(name.toLowerCase()) && !wb.SheetNames.includes(name)) {
        XLSX.utils.book_append_sheet(wb, ws, name);
      }
    });

    // FEATURE: releaseTabs
    if (FEATURES.releaseTabs) {
      const used = new Set(wb.SheetNames.map(n => n.toLowerCase()));
      state.releases.forEach(r => {
        const nm = sanitizeSheetName(r.name, used);
        const relTaskIds = new Set(state.tasks.filter(t => norm(t.release) === norm(r.name)).map(t => norm(t.id)));
        const rows = state.components
          .filter(c => relTaskIds.has(norm(c.taskId)))
          .map(c => [c.taskId, c.type, c.env, c.name, c.isNew ? 'TRUE' : 'FALSE', c.done ? 'TRUE' : 'FALSE']);
        addSheet(nm, ['Task ID', 'Type', 'Env', 'Name', 'New', 'Done'], rows, [10, 12, 8, 30, 8, 8]);
      });
    }
    // /FEATURE: releaseTabs

    return wb;
  }

  function buildXlsxArray() {
    return XLSX.write(stateToWorkbook(), { type: 'array', bookType: 'xlsx' });
  }

  function readWorkbookBuffer(buf) {
    checkSheetJs();
    if (!buf || !buf.byteLength) return emptyState();
    if (!isValidXlsxBytes(buf)) throw new Error('Selected file is not a valid .xlsx Excel workbook.');
    const wb = XLSX.read(buf, { type: 'array', cellFormula: false, cellHTML: false, cellStyles: false });
    return workbookToState(wb);
  }

  /* ================= STORAGE BACKENDS (NODE SERVER / FS / IDB) ================= */
  async function probeLocalServer() {
    if (location.protocol === 'file:') return null;
    try {
      const res = await fetch('/api/health', { cache: 'no-store' });
      if (!res.ok) return null;
      const j = await res.json();
      return (j && j.ok && j.mode === 'local-server') ? j : null;
    } catch { return null; }
  }

  async function ensurePermission(h) {
    try {
      if ((await h.queryPermission({ mode: 'readwrite' })) === 'granted') return true;
      return (await h.requestPermission({ mode: 'readwrite' })) === 'granted';
    } catch { return false; }
  }

  async function loadFromDisk() {
    if (storageMode === 'server') {
      const res = await fetch('/api/workbook', { cache: 'no-store' });
      if (res.status === 404) { state = emptyState(); fileLastModified = null; return; }
      if (!res.ok) throw new Error('Could not read workbook from local server.');
      const buf = new Uint8Array(await res.arrayBuffer());
      state = readWorkbookBuffer(buf);
      fileLastModified = res.headers.get('X-File-Mtime') || null;
      currentFileName = serverInfo ? serverInfo.fileName : currentFileName;
      return;
    }
    if (storageMode === 'fs' && handle) {
      const f = await handle.getFile();
      fileLastModified = f.lastModified;
      currentFileName = f.name;
      const buf = new Uint8Array(await f.arrayBuffer());
      state = readWorkbookBuffer(buf);
      return;
    }
    if (storageMode === 'idb') {
      const saved = await kvGet('workbookState');
      if (saved && saved.meta && saved.meta.schema === SCHEMA_VERSION) {
        state = saved;
        state.comments ||= [];
      } else state = emptyState();
    }
  }

  async function saveToDisk() {
    const data = buildXlsxArray();
    if (storageMode === 'server') {
      const headers = {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'X-RT-Token': serverInfo.token
      };
      if (fileLastModified) headers['X-Expected-Mtime'] = String(fileLastModified);
      const res = await fetch('/api/workbook', { method: 'PUT', headers, body: data });
      const j = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(j.error || MSG.excelLocked);
      fileLastModified = String(j.mtime || '');
      lastSaved = Date.now();
      saveErr = '';
      updateSaveChip();
      return;
    }
    if (storageMode === 'fs' && handle) {
      if (!(await ensurePermission(handle))) throw new Error('Write permission denied.');
      const w = await handle.createWritable();
      try {
        await w.write(data);
        await w.close();
      } catch (e) {
        try { await w.abort(); } catch {}
        throw new Error(MSG.excelLocked);
      }
      const f = await handle.getFile();
      fileLastModified = f.lastModified;
      lastSaved = Date.now();
      saveErr = '';
      updateSaveChip();
      return;
    }
    if (storageMode === 'idb') {
      await kvSet('workbookState', state);
      dirtyCount++;
      lastSaved = Date.now();
      saveErr = '';
      updateSaveChip();
    }
  }

  // Reload-before-write commit(mutator)
  function commit(mutator) {
    const run = async () => {
      try {
        if (storageMode === 'fs' && handle) {
          if (!(await ensurePermission(handle))) throw new Error('Write permission denied.');
          await loadFromDisk();
        } else if (storageMode === 'server' && serverInfo && serverInfo.exists) {
          await loadFromDisk();
        }
        const res = await mutator();
        await saveToDisk();
        if (storageMode === 'server') serverInfo.exists = true;
        return res;
      } catch (err) {
        saveErr = err.message || MSG.excelLocked;
        updateSaveChip();
        throw err;
      }
    };
    const p = commitQueue.then(run, run);
    commitQueue = p.catch(() => {});
    return p;
  }

  function updateSaveChip() {
    const dot = $('#saveDot'), txt = $('#saveText');
    if (!dot || !txt) return;
    if (saveErr) {
      dot.className = 'dot err';
      txt.textContent = 'Not saved!';
      txt.title = saveErr;
      return;
    }
    dot.className = 'dot ok';
    txt.textContent = storageMode === 'idb' ? (dirtyCount ? `${dirtyCount} unexported` : 'Browser copy') : relAgo(lastSaved);
    txt.title = storageMode === 'idb' ? 'Changes are stored in this browser. Use Export .xlsx to save them to Excel.' : '';
  }

  /* ================= SCREENSHOTS (VIA NODE SERVER) ================= */
  async function saveImagePng(taskId, blob) {
    if (storageMode !== 'server') {
      const startNum = nextImageNumForTask(taskId);
      const safeTaskId = String(taskId).replace(/[^A-Za-z0-9_-]/g, '');
      const suffix = typeof crypto !== 'undefined' && crypto.randomUUID ? crypto.randomUUID().replace(/-/g, '') : `${Date.now()}${Math.random().toString(36).slice(2)}`;
      const imageId = `T${safeTaskId}-${String(startNum).padStart(4, '0')}-${suffix}`;
      const fileName = `${imageId}.png`;
      await kvSet(`screenshot:${imageId}`, blob);
      if (!(await kvGet(`screenshot:${imageId}`))) throw new Error('Could not store screenshot in this browser. Check available browser storage.');
      return { imageId, fileName };
    }
    const startNum = nextImageNumForTask(taskId);
    const res = await fetch('/api/images', {
      method: 'POST',
      headers: {
        'Content-Type': 'image/png',
        'X-RT-Token': serverInfo.token,
        'X-Task-Id': taskId,
        'X-Start-Num': String(startNum)
      },
      body: blob
    });
    const j = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(j.error || 'Could not save screenshot.');
    return j; // { ok, imageId, fileName }
  }

  async function canvasToPngBlob(sourceBlob) {
    try {
      const bmp = await createImageBitmap(sourceBlob);
      const c = document.createElement('canvas');
      c.width = bmp.width;
      c.height = bmp.height;
      c.getContext('2d').drawImage(bmp, 0, 0);
      return await new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(new Error('PNG conversion failed.')), 'image/png'));
    } catch {
      const url = URL.createObjectURL(sourceBlob);
      try {
        const img = new Image();
        await new Promise((res, rej) => { img.onload = res; img.onerror = rej; img.src = url; });
        const c = document.createElement('canvas');
        c.width = img.naturalWidth || img.width;
        c.height = img.naturalHeight || img.height;
        c.getContext('2d').drawImage(img, 0, 0);
        return await new Promise((res, rej) => c.toBlob(b => b ? res(b) : rej(new Error('PNG conversion failed.')), 'image/png'));
      } finally {
        URL.revokeObjectURL(url);
      }
    }
  }

  async function handleImagePaste(e, textarea, taskId, whereLabel) {
    const cd = e.clipboardData || window.clipboardData;
    if (!cd) return;
    let raw = null;
    if (cd.items && cd.items.length) {
      const imgItem = [...cd.items].find(it => (it.type && it.type.startsWith('image/')) || (it.kind === 'file' && (!it.type || it.type.startsWith('image/'))));
      if (imgItem) raw = imgItem.getAsFile();
    }
    if (!raw && cd.files && cd.files.length) {
      raw = [...cd.files].find(f => !f.type || f.type.startsWith('image/')) || null;
    }
    if (!raw) return;

    e.preventDefault();
    const start = textarea.selectionStart ?? textarea.value.length;
    const end = textarea.selectionEnd ?? start;
    try {
      const png = raw.type === 'image/png' ? raw : await canvasToPngBlob(raw);
      const saved = await saveImagePng(taskId, png);
      await commit(() => {
        state.images.push({
          id: saved.imageId,
          taskId,
          where: whereLabel,
          fileName: saved.fileName,
          addedBy: isEveryone() ? 'Unknown' : curUser,
          addedOn: nowStr(),
          deleted: false
        });
      });
      const tag = `[img:${saved.imageId}]`;
      textarea.value = textarea.value.slice(0, start) + tag + textarea.value.slice(end);
      textarea.selectionStart = textarea.selectionEnd = start + tag.length;
      textarea.focus();
      textarea.dispatchEvent(new Event('input', { bubbles: true }));
      toast(`Saved screenshot ${saved.fileName}`, 'ok');
    } catch (err) {
      alertBox('Screenshot error', err.message);
    }
  }

  async function browserImageUrl(id, fileName) {
    if (browserImageUrls.has(id)) return browserImageUrls.get(id);
    if (!browserImageLoads.has(id)) {
      browserImageLoads.set(id, (async () => {
        const blob = (await kvGet(`screenshot:${id}`)) || bundledScreenshotBlob(id, fileName);
        if (!blob) return null;
        const url = URL.createObjectURL(blob);
        browserImageUrls.set(id, url);
        return url;
      })());
    }
    try { return await browserImageLoads.get(id); }
    finally { browserImageLoads.delete(id); }
  }

  function renderRichNotesHtml(text) {
    const safe = esc(text || '');
    return safe.replace(/\[img:([A-Za-z0-9_-]+)\]/g, (_, id) => {
      const rec = state.images.find(x => norm(x.id) === norm(id));
      const fileName = rec ? rec.fileName : `${id}.png`;
      if (storageMode === 'server') {
        return `<img class="notes-img" data-img-id="${esc(id)}" src="/api/images/${encodeURIComponent(fileName)}" alt="Screenshot ${esc(id)}" loading="lazy">`;
      }
      const src = browserImageUrls.get(id) || 'data:image/gif;base64,R0lGODlhAQABAAD/ACwAAAAAAQABAAACADs=';
      if (!browserImageUrls.has(id)) browserImageUrl(id, fileName).then(url => {
        document.querySelectorAll('img[data-img-id]').forEach(img => {
          if (img.dataset.imgId !== id) return;
          if (url) img.src = url;
          else {
            const missing = document.createElement('span');
            missing.className = 'img-missing';
            missing.textContent = `Image ${id} is not stored in this browser`;
            img.replaceWith(missing);
          }
        });
      });
      return `<img class="notes-img" data-img-id="${esc(id)}" src="${src}" alt="Screenshot ${esc(id)}" loading="lazy">`;
    });
  }

  function openLightbox(src, alt) {
    const fullscreenPanel = document.fullscreenElement?.matches('.dpanel') ? document.fullscreenElement : null;
    const ov = modal(`<div class="lightbox-content">
      <div class="lightbox-stage"><div class="lightbox-canvas"><img class="lightbox-img" src="${esc(src)}" alt="${esc(alt)}"></div></div>
      <div class="dact lightbox-controls">
        <button type="button" class="btn ghost sm" data-lightbox-zoom-out aria-label="Zoom out" title="Zoom out">−</button>
        <span class="lightbox-zoom-level" data-lightbox-zoom-level aria-live="polite">100%</span>
        <button type="button" class="btn ghost sm" data-lightbox-zoom-in aria-label="Zoom in" title="Zoom in">+</button>
        <button type="button" class="btn ghost sm" data-lightbox-zoom-reset title="Fit to screen">Fit</button>
        <span class="grow"></span>
        <button type="button" class="btn ghost sm lightbox-fullscreen" data-lightbox-fullscreen aria-label="Full screen" title="Full screen"></button>
        ${renderButton({ className: 'btn ghost sm', text: 'Close', attrs: { 'data-a': 'close' } })}
      </div>
    </div>`, true, fullscreenPanel || document.body);
    ov.classList.add('overlay-lightbox');
    const content = ov.querySelector('.lightbox-content');
    const zoomCanvas = ov.querySelector('.lightbox-canvas');
    const fullscreenBtn = ov.querySelector('[data-lightbox-fullscreen]');
    const zoomOutBtn = ov.querySelector('[data-lightbox-zoom-out]');
    const zoomInBtn = ov.querySelector('[data-lightbox-zoom-in]');
    const zoomResetBtn = ov.querySelector('[data-lightbox-zoom-reset]');
    const zoomLevel = ov.querySelector('[data-lightbox-zoom-level]');
    let zoom = 1;
    const updateZoom = () => {
      zoomCanvas.dataset.zoom = String(Math.round(zoom * 100));
      zoomLevel.textContent = `${Math.round(zoom * 100)}%`;
      zoomOutBtn.disabled = zoom <= 1;
      zoomInBtn.disabled = zoom >= 5;
    };
    const updateFullscreenButton = () => {
      const active = document.fullscreenElement === content;
      const label = active ? 'Exit full screen' : 'Full screen';
      fullscreenBtn.setAttribute('aria-label', label);
      fullscreenBtn.title = label;
      fullscreenBtn.innerHTML = active ? EXIT_FULLSCREEN_ICON : FULLSCREEN_ICON;
    };
    const handleFullscreenChange = () => {
      updateFullscreenButton();
      updateZoom();
    };
    const done = async () => {
      document.removeEventListener('keydown', kd);
      document.removeEventListener('fullscreenchange', handleFullscreenChange);
      if (document.fullscreenElement === content) {
        try {
          await document.exitFullscreen();
        } catch (err) {
          toast(`Could not exit full screen: ${err.message}`, 'err');
        }
      }
      ov.remove();
    };
    const kd = e => {
      if (e.key !== 'Escape') return;
      if (document.fullscreenElement === content) {
        document.exitFullscreen().catch(err => toast(`Could not exit full screen: ${err.message}`, 'err'));
        return;
      }
      done();
    };
    fullscreenBtn.addEventListener('click', async () => {
      try {
        if (document.fullscreenElement === content) await document.exitFullscreen();
        else if (typeof content.requestFullscreen === 'function') await content.requestFullscreen();
        else throw new Error('Full screen is not supported by this browser.');
      } catch (err) {
        toast(`Could not change full screen: ${err.message}`, 'err');
      }
    });
    zoomOutBtn.addEventListener('click', () => { zoom = Math.max(1, zoom - 0.25); updateZoom(); });
    zoomInBtn.addEventListener('click', () => { zoom = Math.min(5, zoom + 0.25); updateZoom(); });
    zoomResetBtn.addEventListener('click', () => { zoom = 1; updateZoom(); });
    zoomOutBtn.disabled = true;
    updateZoom();
    document.addEventListener('keydown', kd);
    document.addEventListener('fullscreenchange', handleFullscreenChange);
    updateFullscreenButton();
    ov.addEventListener('click', e => { if (e.target === ov || e.target.dataset.a === 'close') done(); });
  }

  function updateTaskFullscreenButton() {
    const btn = $('[data-task-fullscreen]');
    if (!btn) return;
    const active = document.fullscreenElement === btn.closest('.dpanel');
    const label = active ? 'Exit full screen' : 'Full screen';
    btn.setAttribute('aria-label', label);
    btn.title = label;
    btn.innerHTML = active ? EXIT_FULLSCREEN_ICON : FULLSCREEN_ICON;
  }

  /* ================= GATE & CONNECT ================= */
  function showSchemaWarning(msg) {
    const w = $('#gateWarn');
    if (!w) return;
    w.classList.remove('hidden');
    w.innerHTML = `<b>⚠ Different Excel Schema Detected</b>${esc(msg)}`;
  }

  async function showGate() {
    $('#gatePage').classList.remove('hidden');
    $('#app').classList.add('hidden');
    $('#tabs').classList.add('hidden');
    $('#fileChip').classList.add('hidden');
    $('#userChip').classList.add('hidden');
    $('#btnSettings').classList.add('hidden');
    if ($('#globalFindWrap')) $('#globalFindWrap').classList.add('hidden');

    const btnRec = $('#btnReconnect');
    if (storageMode === 'server') {
      $('#gateBadge').textContent = 'Node Local Server · Schema 2';
      $('#gateTitle').textContent = serverInfo.exists ? 'Open your Release Tracker' : 'Create your Schema 2 Excel';
      $('#gateText').innerHTML = `Connected to <code>${esc(serverInfo.fileName)}</code>. Screenshots save in <code>data/${esc(serverInfo.screenshotDir || 'screenshots')}/</code>.`;
      btnRec.classList.toggle('hidden', !serverInfo.exists);
      btnRec.textContent = `▶ Continue with ${serverInfo.fileName}`;
    } else if (storageMode === 'fs') {
      $('#gateBadge').textContent = 'Excel File Access · Schema 2';
      const h = await kvGet('handle');
      btnRec.classList.toggle('hidden', !h);
      $('#gateTitle').textContent = h ? 'Workbook remembered' : 'Choose an Excel workbook';
      $('#gateText').textContent = h
        ? `Your selected workbook, ${h.name}, is remembered. Continue with it to restore access, or open another workbook to change it.`
        : 'Open an existing workbook to save changes directly to that file, or create a new workbook and choose where to save it.';
      if (h) btnRec.textContent = `▶ Continue with ${h.name}`;
      const card = $('#gateModeCard');
      card.classList.remove('hidden');
      card.textContent = serverInfo
        ? 'Changes are saved to the Excel file you choose. The local server remains available for screenshot storage.'
        : 'Changes are saved to the Excel file you choose. Screenshots are stored locally in this browser.';
    } else {
      btnRec.classList.add('hidden');
      $('#gateBadge').textContent = 'Browser Mode (Export .xlsx)';
      $('#gateTitle').textContent = 'Choose an Excel workbook';
      $('#gateText').textContent = 'Open an existing workbook or create a new one. Changes are kept in this browser; use Export .xlsx to save them as a workbook.';
      const card = $('#gateModeCard');
      card.classList.remove('hidden');
      card.textContent = serverInfo
        ? 'This browser cannot save directly to a chosen file. Use Export .xlsx to download your changes; the local server remains available for screenshot storage.'
        : 'This browser cannot save directly to a chosen file. Use Export .xlsx to download your changes. Screenshots are stored locally in this browser.';
    }
  }

  async function enterApp(fileName) {
    currentFileName = fileName;
    $('#fileName').textContent = fileName;
    $('#gateWarn').classList.add('hidden');
    $('#gatePage').classList.add('hidden');
    $('#app').classList.remove('hidden');
    $('#tabs').classList.remove('hidden');
    $('#fileChip').classList.remove('hidden');
    $('#userChip').classList.remove('hidden');
    $('#btnSettings').classList.remove('hidden');
    $('#btnExportHeader').classList.toggle('hidden', storageMode !== 'idb');
    if (FEATURES.globalFind && $('#globalFindWrap')) $('#globalFindWrap').classList.remove('hidden');
    updateSaveChip();

    await ensureUser();
    pickDefaultRelease();
    showTab('home');
    renderAll();
  }

  async function createNewExcel() {
    try {
      if (storageMode === 'server') {
        if (serverInfo.exists) {
          const ok = await confirmBox('Replace existing workbook?', `${serverInfo.fileName} already exists. Creating a new Schema 2 workbook will overwrite it.`, 'Only continue if you want to start fresh.', 'Create new', 'Cancel', true);
          if (!ok) return;
        }
        state = emptyState();
        extraSheets = new Map();
        await saveToDisk();
        serverInfo.exists = true;
        await enterApp(serverInfo.fileName);
        return;
      }
      if (hasFS) {
        const h = await window.showSaveFilePicker({
          suggestedName: 'Release_Tracker.xlsx',
          types: [{ description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }]
        });
        await persistFileHandle(h);
        storageMode = 'fs';
        handle = h;
        state = emptyState();
        extraSheets = new Map();
        await saveToDisk();
        await enterApp(h.name);
        return;
      }
      state = emptyState();
      extraSheets = new Map();
      await kvSet('workbookState', state);
      await kvSet('workbookName', 'Release_Tracker.xlsx');
      await kvSet('workbookSource', null);
      await enterApp('Release_Tracker.xlsx');
    } catch (err) {
      if (err.name !== 'AbortError') toast(err.message, 'err');
    }
  }

  async function openExistingExcel() {
    try {
      if (storageMode === 'server') {
        await loadFromDisk();
        await enterApp(serverInfo.fileName);
        return;
      }
      if (hasFS) {
        const [h] = await window.showOpenFilePicker({
          types: [{ description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }]
        });
        const previous = {
          storageMode, handle, state, fileLastModified, currentFileName
        };
        storageMode = 'fs';
        handle = h;
        try {
          await loadFromDisk();
          await persistFileHandle(h);
          await enterApp(h.name);
        } catch (err) {
          storageMode = previous.storageMode;
          handle = previous.handle;
          state = previous.state;
          fileLastModified = previous.fileLastModified;
          currentFileName = previous.currentFileName;
          if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
          else toast(err.message, 'err');
        }
        return;
      }
      $('#fileFallback').click();
    } catch (err) {
      if (err.name !== 'AbortError') toast(err.message, 'err');
    }
  }

  async function reconnectExcel() {
    try {
      if (storageMode === 'server') {
        await loadFromDisk();
        await enterApp(serverInfo.fileName);
        return;
      }
      if (storageMode === 'fs') {
        const h = await kvGet('handle');
        if (!h) return;
        if (!(await ensurePermission(h))) return toast('Permission denied.', 'err');
        handle = h;
        await loadFromDisk();
        await enterApp(h.name);
      }
    } catch (err) {
      if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
      else toast(err.message, 'err');
    }
  }

  /* ================= USERS ================= */
  async function ensureUser() {
    const saved = lsGet(LS_USER);
    if (saved && findUser(saved)) {
      curUser = findUser(saved).name;
      fillUserSelect();
      return;
    }
    await askWho();
  }

  function askWho() {
    return new Promise(res => {
      const ov = modal(`
        <h3>Who is using this?</h3>
        <p>Select the person using this site. Their name will be shown on comments.</p>
        <div class="dlg-row">${state.users.map(u => renderButton({ className: 'btn ghost sm', icon: USER_ICON, text: u.name, attrs: { 'data-pick-u': u.name } })).join('')}</div>
        <label for="whoNew">Or enter a new name</label>
        <input id="whoNew" type="text" placeholder="e.g. Asha">
        <div class="dact">
          ${renderButton({ text: 'Continue', attrs: { 'data-a': 'add' } })}
        </div>
      `);
      const done = async v => {
        ov.remove();
        curUser = v;
        lsSet(LS_USER, v);
        fillUserSelect();
        res();
      };
      ov.addEventListener('click', async e => {
        const pu = e.target.closest('[data-pick-u]');
        if (pu) { done(pu.dataset.pickU); return; }
        if (e.target.dataset.a === 'add') {
          const nm = ov.querySelector('#whoNew').value.trim();
          if (!nm) return toast('Enter your name or choose an existing user.', 'err');
          await commit(() => { if (!findUser(nm)) state.users.push({ name: nm, created: nowStr() }); });
          done(nm);
        }
      });
    });
  }

  function fillUserSelect() {
    const sel = $('#userSelect');
    if (!sel) return;
    sel.innerHTML = [
      ...state.users.map(u => `<option value="${esc(u.name)}">${esc(u.name)}</option>`),
      `<option value="__add">➕ Add new person…</option>`
    ].join('');
    sel.value = curUser;
  }

  /* ================= PROGRESS & CLASH DETECTION ================= */
  function taskProgress(t) {
    const cs = compsOfTask(t.id);
    if (!cs.length) return { done: 0, total: 0, pct: 0 };
    const done = cs.filter(c => c.done).length;
    return { done, total: cs.length, pct: Math.round(done * 100 / cs.length) };
  }

  function releaseProgress(relName) {
    const ts = state.tasks.filter(t => norm(t.release) === norm(relName));
    const ps = ts.map(taskProgress).filter(p => p.total > 0);
    if (!ps.length) return { total: 0, pct: 0 };
    return { total: ps.length, pct: Math.round(ps.reduce((s, p) => s + p.pct, 0) / ps.length) };
  }

  function barHtml(pct, total) {
    if (!total) return `<span class="none">No components</span>`;
    return `<div class="prog"><progress class="pbar ${pct === 100 ? 'full' : ''}" max="100" value="${pct}"></progress><span>${pct}%</span></div>`;
  }

  function findClashes(type, env, name, excludeTaskId) {
    if (!CLASH_TYPES.has(type)) return [];
    const targetName = String(name || '').trim().toUpperCase();
    const targetEnv = type === 'JCL' ? String(env || '').trim().toUpperCase() : '';
    const hits = [];
    state.components.forEach(c => {
      if (norm(c.taskId) === norm(excludeTaskId)) return;
      if (c.type !== type) return;
      if (type === 'JCL' && c.env !== targetEnv) return;
      if (String(c.name || '').trim().toUpperCase() !== targetName) return;
      const otherTask = findTask(c.taskId);
      if (!otherTask) return;
      const otherRel = relOfTask(otherTask);
      if (!otherRel || (otherRel.status !== 'In Progress' && otherRel.status !== 'On Hold')) return;
      hits.push({ comp: c, task: otherTask, rel: otherRel, isOpen: otherTask.status !== 'Completed' });
    });
    return hits;
  }

  function clashText(h, compName) {
    if (h.isOpen) return `⚠ ${compName} is also changed in task ${h.task.id} (${h.task.user || 'Unassigned'}, ${h.rel.name} – ${h.rel.status})`;
    return `ℹ ${compName} was changed in task ${h.task.id} (Completed, ${h.rel.name} – ${h.rel.status})`;
  }

  /* ================= TAG PARSER ================= */
  function parseTagInput(rawText) {
    const lines = String(rawText || '').split(/[\n\r]+/);
    let curType = null;
    let curEnvs = [];
    let inJcl = false;
    let curIsNew = false;
    const items = [];
    const errors = [];
    const warnings = [];
    const seen = new Set();

    lines.forEach((rawLine, idx) => {
      const line = rawLine.trim();
      if (!line) return;
      const lineNo = idx + 1;

      if (line.startsWith('#')) {
        const toks = line.split(/\s+/);
        const lowerToks = toks.map(t => t.toLowerCase());
        const envToks = [];
        let handled = true;
        for (const t of lowerToks) {
          if (t === '#cobol') { curType = 'COBOL'; inJcl = false; curEnvs = []; curIsNew = false; }
          else if (t === '#copybook' || t === '#copybooks') { curType = 'COPYBOOK'; inJcl = false; curEnvs = []; curIsNew = false; }
          else if (t === '#table') { curType = 'TABLE'; inJcl = false; curEnvs = []; curIsNew = false; }
          else if (t === '#files' || t === '#file') { curType = 'FILES'; inJcl = false; curEnvs = []; curIsNew = false; }
          else if (t === '#compile') { curType = 'COMPILE'; inJcl = false; curEnvs = []; curIsNew = false; }
          else if (t === '#jcl') { curType = 'JCL'; inJcl = true; curEnvs = []; curIsNew = false; }
          else if (t === '#new') {
            if (!curType) {
              errors.push(`Line ${lineNo}: Add a component tag before #new.`);
              curEnvs = []; inJcl = false; curIsNew = false; handled = false;
            } else if (curType === 'COMPILE') {
              warnings.push(`Line ${lineNo}: New programs are compiled automatically. Do not add #new under #compile.`);
              curIsNew = false;
            } else curIsNew = true;
          } else if (t === '#dwlg') { envToks.push('DWLG'); curIsNew = false; }
          else if (t === '#ddlg') { envToks.push('DDLG'); curIsNew = false; }
          else if (t === '#dilg') { envToks.push('DILG'); curIsNew = false; }
          else if (t === '#prod' || t === '#dplg') { envToks.push('PROD'); curIsNew = false; }
          else {
            errors.push(`Line ${lineNo}: Unknown tag ${toks[lowerToks.indexOf(t)]}`);
            curType = null; curEnvs = []; inJcl = false; handled = false;
          }
        }
        if (handled && envToks.length) {
          curType = 'JCL'; inJcl = true; curEnvs = [...new Set(envToks)];
        }
        return;
      }

      if (!curType) {
        errors.push(`Line ${lineNo}: Add a tag first (e.g. #cobol).`);
        return;
      }
      if (inJcl && !curEnvs.length) {
        errors.push(`Line ${lineNo}: Add an environment tag (#DWLG, #DDLG, #DILG, #PROD) before JCL names.`);
        return;
      }

      if (curType === 'FILES') {
        const k = `FILES||${line.toLowerCase()}`;
        if (!seen.has(k)) { seen.add(k); items.push({ type: 'FILES', env: '', name: line, isNew: curIsNew }); }
        return;
      }

      const loadJob = curType === 'JCL' ? /^(\S+)\s+-\s+(.+)$/i.exec(line) : null;
      const nmTable = loadJob && /^[A-Z0-9]{2}TB\d*?\d{2}$/i.test(loadJob[2].trim())
        ? loadJob[2].trim().toUpperCase() : '';
      const names = loadJob
        ? [loadJob[1].trim().toUpperCase()]
        : line.split(/[\s,;]+/).map(x => x.trim().toUpperCase()).filter(Boolean);
      names.forEach(nm => {
        if (!NAME_RE.test(nm)) warnings.push(`Line ${lineNo}: "${nm}" doesn't match 1–8 chars (A-Z, 0-9, @, #, $, §).`);
        if (curType === 'JCL') {
          curEnvs.forEach(env => {
            warnings.push(...jclEnvironmentWarnings(nm, env));
            const k = `JCL|${env}|${nm}`;
            if (!seen.has(k)) { seen.add(k); items.push({ type: 'JCL', env, name: nm, isNew: curIsNew, loadJobTable: nmTable }); }
          });
        } else {
          const k = `${curType}||${nm}`;
          if (!seen.has(k)) { seen.add(k); items.push({ type: curType, env: '', name: nm, isNew: curIsNew }); }
        }
      });
    });

    return { items, errors, warnings };
  }

  /* ================= RELEASE PICKER & RENDER ================= */
  function visibleReleases() {
    return state.releases.filter(r => {
      if (!F_assignee) return true;
      const ts = state.tasks.filter(t => norm(t.release) === norm(r.name));
      return ts.length === 0 || ts.some(assigneeMatch);
    });
  }

  function pickDefaultRelease() {
    if (F_rel && (F_rel === '__all' || findRelease(F_rel))) return;
    const vis = visibleReleases();
    const ip = [...vis].reverse().find(r => r.status === 'In Progress');
    if (ip) { F_rel = ip.name; return; }
    const open = [...vis].reverse().find(r => r.status !== 'Completed');
    if (open) { F_rel = open.name; return; }
    F_rel = vis.length ? vis[vis.length - 1].name : '__all';
  }

  function showTab(t) {
    $('#tab-home').classList.toggle('hidden', t !== 'home');
    $('#tab-report').classList.toggle('hidden', t !== 'report');
    document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('active', b.dataset.tab === t));
    if (t === 'report') renderReportTab();
  }

  function renderAll() {
    fillUserSelect();
    fillAssigneeSelect();
    renderSidebar();
    renderReleaseDropdown();
    renderMain();
    if (!$('#tab-report').classList.contains('hidden')) renderReportTab();
  }

  function renderSidebar() {
    const query = norm($('#search').value);
    const vis = visibleReleases().filter(r => !query || norm(r.name).startsWith(query));
    const open = vis.filter(r => r.status !== 'Completed').reverse(); // newest first
    const comp = vis.filter(r => r.status === 'Completed').reverse();
    const renderItem = r => {
      const cnt = state.tasks.filter(t => norm(t.release) === norm(r.name) && assigneeMatch(t)).length;
      const p = releaseProgress(r.name);
      return `<button type="button" class="ritem ${norm(F_rel) === norm(r.name) ? 'on' : ''}" data-rel="${esc(r.name)}">
        <div class="rt"><b>${esc(r.name)}</b><span class="rel-badge ${REL_BADGE.get(r.status) || 'rb-up'}">${esc(r.status)}</span></div>
        <div class="rm">${cnt} task${cnt === 1 ? '' : 's'}</div>
        ${barHtml(p.pct, p.total)}
      </button>`;
    };

    const allCnt = state.tasks.filter(assigneeMatch).length;
    let h = `<button type="button" class="ritem ${F_rel === '__all' ? 'on' : ''}" data-rel="__all">
      <div class="rt all-releases-row"><b>All releases</b><span class="release-count">${allCnt}</span></div>
    </button>`;
    if (query && !vis.length) h += `<div class="none">No matching releases.</div>`;
    h += open.map(renderItem).join('');
    if (comp.length) {
      h += `<button type="button" class="side-group-toggle" id="btnToggleComp">
        <span>Completed (${comp.length})</span><span>${F_completedOpen ? '▾' : '▸'}</span>
      </button>`;
      if (F_completedOpen) h += `<div class="side-completed-list">${comp.map(renderItem).join('')}</div>`;
    }
    $('#relList').innerHTML = h;
  }

  function renderReleaseDropdown() {
    const sel = $('#fReleaseSel');
    const vis = visibleReleases();
    sel.innerHTML = [
      `<option value="__all">All releases </option>`,
      ...vis.map(r => `<option value="${esc(r.name)}">${esc(r.name)} (${esc(r.status)})</option>`),
      `<option value="__new_rel">＋ New release</option>`
    ].join('');
    sel.value = F_rel || '__all';
  }

  function fillAssigneeSelect() {
    const sel = $('#fAssignedSel');
    if (!sel) return;
    const names = [...new Set([
      ...state.users.map(u => u.name),
      ...state.tasks.map(t => String(t.user || '').trim()).filter(Boolean)
    ])].sort(natural);
    sel.innerHTML = [
      '<option value="">All assignees</option>',
      ...names.map(name => `<option value="${esc(name)}">${esc(name)}</option>`)
    ].join('');
    sel.value = F_assignee;
  }

  function getFilteredTasks() {
    return state.tasks
      .filter(assigneeMatch)
      .filter(t => F_rel === '__all' || !F_rel || norm(t.release) === norm(F_rel))
      .filter(t => !F_status || t.status === F_status)
      .sort((a, b) => natural(a.id, b.id));
  }

  function renderMain() {
    const relObj = F_rel && F_rel !== '__all' ? findRelease(F_rel) : null;
    const tasks = getFilteredTasks();

    // Release Header
    if (relObj) {
      const rp = releaseProgress(relObj.name);
      const rTasks = state.tasks.filter(t => norm(t.release) === norm(relObj.name) && assigneeMatch(t));
      const ip = rTasks.filter(t => t.status === 'In Progress').length;
      const cm = rTasks.filter(t => t.status === 'Completed').length;
      const showReopen = relObj.status === 'Completed';
      $('#mhead').innerHTML = `
        <div class="mhead-row">
          <h2>${esc(relObj.name)}</h2>
          <select id="relStatusSel" class="rel-status-sel" aria-label="Release status">
            ${['Upcoming', 'In Progress', 'On Hold'].map(s => `<option value="${s}" ${relObj.status === s ? 'selected' : ''}>${s}</option>`).join('')}
            ${relObj.status === 'In Progress' ? `<option value="Completed">Completed (Done)</option>` : ''}
            ${relObj.status === 'Completed' ? `<option value="Completed" selected disabled>Completed</option>` : ''}
          </select>
          <button type="button" class="btn sm" id="btnAddTask">＋ Task</button>
          ${showReopen ? `<button type="button" class="btn ghost sm" id="btnRelReopen">↺ Reopen</button>` : ''}
        </div>
        <div class="mhead-sub">
          <span>${rTasks.length} task${rTasks.length === 1 ? '' : 's'} · ${ip} in progress · ${cm} completed</span>
          ${barHtml(rp.pct, rp.total)}
        </div>`;
    } else {
      $('#mhead').innerHTML = `<div class="mhead-row"><h2>All releases </h2></div>`;
    }

    // View toggle active state
    document.querySelectorAll('#viewSeg button').forEach(b => b.classList.toggle('on', b.dataset.view === view));

    // Task list / Board / Table
    const content = $('#content');
    const detail = $('#detail');
    const mbody = $('#mbody');
    const inline = view === 'list' && window.innerWidth >= 1000;
    mbody.className = inline ? 'mbody m-inline' : 'mbody';
    if (view === 'board' && FEATURES.boardView) {
      content.innerHTML = `<div class="board">${TASK_STATUSES.map(s => {
        const cs = tasks.filter(t => t.status === s);
        return `<div class="col" data-status="${esc(s)}"><h4><span>${esc(s)}</span><span class="badge ${STATUS_BADGE.get(s)}">${cs.length}</span></h4>
          ${cs.map(t => {
            const p = taskProgress(t);
            return `<div class="bcard ${norm(t.id) === norm(F_sel) ? 'sel' : ''}" draggable="true" data-card="${esc(t.id)}" data-pick="${esc(t.id)}">
              <div class="trow"><span class="tid task-id-edit" data-task-id-edit="${esc(t.id)}" title="Double-click to rename">#${esc(t.id)}</span><span class="tag">${esc(t.user || '—')}</span></div>
              <div class="tdesc">${esc(t.name || t.desc || '(no name)')}</div>
              ${barHtml(p.pct, p.total)}
            </div>`;
          }).join('') || `<div class="none">Drop a task here</div>`}
        </div>`;
      }).join('')}</div>`;
    } else if (view === 'table' && FEATURES.tableView) {
      const envCell = (t, env) => {
        const cs = compsOfTask(t.id).filter(c => c.type === 'JCL' && c.env === env);
        if (!cs.length) return `<td class="ec na">–</td>`;
        const dn = cs.filter(c => c.done).length;
        return `<td class="ec ${dn === cs.length ? 'on' : ''}">${dn === cs.length ? '✓' : `${dn}/${cs.length}`}</td>`;
      };
      content.innerHTML = `<div class="twrap"><table><thead><tr><th>TASK</th><th>NAME</th><th>OWNER</th><th>STATUS</th><th>PROGRESS</th>${ENVS.map(e => `<th class="ec">${e}</th>`).join('')}</tr></thead><tbody>
        ${tasks.map(t => {
          const p = taskProgress(t);
          return `<tr class="trw ${norm(t.id) === norm(F_sel) ? 'sel' : ''}" data-pick="${esc(t.id)}">
            <td><span class="tid task-id-edit" data-task-id-edit="${esc(t.id)}" title="Double-click to rename">#${esc(t.id)}</span></td>
            <td>${esc(t.name || t.desc || '')}</td>
            <td>${esc(t.user || '—')}</td>
            <td><button type="button" class="badge statusbtn ${STATUS_BADGE.get(t.status)}" data-tid="${esc(t.id)}">${esc(t.status)} ▾</button></td>
            <td>${barHtml(p.pct, p.total)}</td>
            ${ENVS.map(e => envCell(t, e)).join('')}
          </tr>`;
        }).join('')}
      </tbody></table></div>`;
    } else {
      content.innerHTML = tasks.length
        ? tasks.map(t => {
            const p = taskProgress(t);
            return `<div class="tcard ${norm(t.id) === norm(F_sel) ? 'sel' : ''}" data-pick="${esc(t.id)}">
              <div class="trow"><span class="tid task-id-edit" data-task-id-edit="${esc(t.id)}" title="Double-click to rename">#${esc(t.id)}</span><button type="button" class="badge statusbtn ${STATUS_BADGE.get(t.status)}" data-tid="${esc(t.id)}">${esc(t.status)} ▾</button></div>
              <div class="tdesc">${esc(t.name || t.desc || '(no name)')}</div>
              ${barHtml(p.pct, p.total)}
            </div>`;
          }).join('')
        : `<div class="empty"><h3>No tasks here</h3><p>Click <b>＋ Task</b> to add a task to this release.</p></div>`;
    }

    // Detail pane (Task page or Component page)
    const selTask = F_sel ? findTask(F_sel) : null;
    if (!selTask || (!inline && !drawerOpen)) {
      detail.innerHTML = inline ? `<div class="dempty">Select a task to view its components and notes.</div>` : '';
      detail.className = '';
      $('#scrim').classList.add('hidden');
      return;
    }

    detail.className = inline ? '' : 'detail-drawer';
    $('#scrim').classList.toggle('hidden', inline);
    if (F_compId && findComp(F_compId)) {
      detail.innerHTML = renderComponentPageHtml(selTask, findComp(F_compId));
    } else {
      F_compId = null;
      F_editCompNotes = false;
      detail.innerHTML = renderTaskPageHtml(selTask);
    }
  }

  function startTaskIdEdit(label) {
    if (!label || label.dataset.editing === 'true') return;
    const oldId = label.dataset.taskIdEdit;
    const wrapper = document.createElement('span');
    wrapper.className = 'task-id-edit-editor';
    wrapper.innerHTML = `
      <input type="text" aria-label="Task number" value="${esc(oldId)}">
      <button type="button" class="btn sm" data-task-id-save>Save</button>
      <button type="button" class="btn ghost sm" data-task-id-cancel>Cancel</button>
    `;
    wrapper.addEventListener('click', e => e.stopPropagation());
    const input = wrapper.querySelector('input');
    const cancel = () => renderAll();
    const save = () => renameTaskId(oldId, input.value);
    wrapper.querySelector('[data-task-id-save]').addEventListener('click', save);
    wrapper.querySelector('[data-task-id-cancel]').addEventListener('click', cancel);
    input.addEventListener('keydown', e => {
      if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); save(); }
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cancel(); }
    });
    label.replaceWith(wrapper);
    input.focus();
    input.select();
  }

  /* ================= TASK PAGE ================= */
  function renderTaskCommentsHtml(taskId) {
    const comments = (state.comments || [])
      .filter(c => norm(c.taskId) === norm(taskId))
      .sort((a, b) => Date.parse(a.createdAt) - Date.parse(b.createdAt));
    const groups = [];
    comments.forEach(comment => {
      const last = groups[groups.length - 1];
      if (last && norm(last.user) === norm(comment.user)) last.items.push(comment);
      else groups.push({ user: comment.user, items: [comment] });
    });
    const commentGroups = groups.length
      ? groups.map(group => `<div class="task-comment-group">
          <div class="task-comment-author">${esc(group.user)}</div>
          ${group.items.map(comment => `<div class="task-comment-entry">
            <div class="task-comment-text">${esc(comment.text)}</div>
            <time datetime="${esc(comment.createdAt)}">${esc(formatCommentTime(comment.createdAt))}</time>
          </div>`).join('')}
        </div>`).join('')
      : '<div class="task-comments-empty">No comments yet.</div>';
    return `<section class="task-comments" aria-label="Task comments">
      <div class="task-comments-heading"><h4>Comments</h4><span>${comments.length}</span></div>
      <div class="task-comments-list">${commentGroups}</div>
      <div class="task-comment-compose">
        <textarea id="taskCommentInput" rows="2" maxlength="2000" placeholder="Add a comment…" aria-label="Add a comment"></textarea>
        <div class="task-comment-compose-footer">
          <span>${isEveryone() ? 'Choose a user above to comment.' : `Commenting as ${esc(curUser)}`}</span>
          <button type="button" class="btn sm" data-add-comment="${esc(taskId)}">Comment</button>
        </div>
      </div>
    </section>`;
  }

  async function addTaskComment(taskId, button) {
    if (isEveryone()) {
      alertBox('Choose a user', 'Select your name from the user list before adding a comment.');
      return;
    }
    const user = findUser(curUser);
    if (!user) {
      alertBox('Choose a user', 'Select a valid user before adding a comment.');
      return;
    }
    const input = $('#taskCommentInput');
    const text = input ? input.value.trim() : '';
    if (!text) {
      toast('Write a comment first.', 'err');
      input?.focus();
      return;
    }
    if (!findTask(taskId)) {
      alertBox('Comment failed', 'This task no longer exists.');
      return;
    }

    button.disabled = true;
    try {
      await commit(() => {
        state.comments ||= [];
        state.comments.push({
          id: nextCommentId(),
          taskId,
          user: user.name,
          text,
          createdAt: new Date().toISOString()
        });
      });
      renderMain();
      toast('Comment added.', 'ok');
    } catch (err) {
      alertBox('Comment failed', err.message);
      button.disabled = false;
    }
  }

  function renderTaskPageHtml(t) {
    const p = taskProgress(t);
    const rel = relOfTask(t);
    const canTick = rel && rel.status === 'In Progress' && t.status === 'In Progress';
    const componentBlock = rel ? relBlockedMsg(rel, 'changes') : 'Task release could not be found.';
    const canEditComponents = !componentBlock;
    const comps = compsOfTask(t.id);

    const countParts = COMP_TYPES.map(tp => {
      const list = comps.filter(c => c.type === tp);
      const dn = list.filter(c => c.done).length;
      return `<span>${TYPE_LABEL[tp]} <b>${dn}/${list.length}</b></span>`;
    }).join(' · ');

    let tabBody = '';
    if (F_taskTab === 'components') {
      const rowHtml = c => {
        const clashes = findClashes(c.type, c.env, c.name, t.id);
        const topClash = clashes.find(x => x.isOpen) || clashes[0];
        const clashMsg = clashes.map(x => clashText(x, c.name)).join('\n');
        const clashIco = topClash
          ? `<button type="button" class="clash-ico ${topClash.isOpen ? 'open' : 'done'}" data-clash-msg="${esc(clashMsg)}" title="${esc(clashText(topClash, c.name))}" aria-label="View clash warning">${topClash.isOpen ? '⚠' : 'ℹ'}</button>`
          : '';
        return `<div class="comp-row ${c.done ? 'is-ticked' : ''}">
          <input type="checkbox" class="comp-chk" data-comp-chk="${esc(c.id)}" ${c.done ? 'checked' : ''} ${canTick ? '' : `disabled title="${esc(MSG.chkDisabled)}"`}>
          <button type="button" class="comp-name-btn" data-open-comp="${esc(c.id)}">${esc(c.name)}</button>
          ${c.isNew ? '<span class="tag new-tag">NEW</span>' : ''}
          ${clashIco}
          <button type="button" class="comp-delete-btn" data-delete-component="${esc(c.id)}"
            title="${canEditComponents ? 'Delete component' : esc(componentBlock)}"
            aria-label="Delete ${esc(c.name)}" ${canEditComponents ? '' : 'disabled'}>
            <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m4 4v6m4-6v6"/></svg>
          </button>
        </div>`;
      };

      const sections = ['COBOL', 'COPYBOOK'].map(tp => {
        const list = comps.filter(c => c.type === tp).sort((a, b) => natural(a.name, b.name));
        if (!list.length) return '';
        return `<div class="comp-sec">
          <div class="comp-sec-head"><span>${TYPE_LABEL[tp]} (${list.length})</span>${renderButton({ className: 'btn ghost sm', text: 'Copy', attrs: { 'data-copy-names': list.map(c => c.name).join('\n') } })}</div>
          <div class="comp-list">${list.map(rowHtml).join('')}</div>
        </div>`;
      }).join('');

      const jclAll = comps.filter(c => c.type === 'JCL');
      const jclHtml = jclAll.length ? `<div class="comp-sec">
        <div class="comp-sec-head"><span>JCL (${jclAll.length})</span></div>
        <div class="jcl-env-grid">${ENVS.map(env => {
          const list = jclAll.filter(c => c.env === env).sort((a, b) => natural(a.name, b.name));
          if (!list.length) return '';
          return `<div class="jcl-env-col">
            <div class="jcl-env-hdr"><span class="envtag">${env}</span>${renderButton({ className: 'btn ghost sm', text: 'Copy', attrs: { 'data-copy-names': list.map(c => c.name).join('\n') } })}</div>
            <div class="comp-list">${list.map(rowHtml).join('')}</div>
          </div>`;
        }).join('')}</div>
      </div>` : '';

      const otherSecs = ['TABLE', 'FILES', 'COMPILE'].map(tp => {
        const list = comps.filter(c => c.type === tp).sort((a, b) => natural(a.name, b.name));
        if (!list.length) return '';
        return `<div class="comp-sec">
          <div class="comp-sec-head"><span>${TYPE_LABEL[tp]} (${list.length})</span>${renderButton({ className: 'btn ghost sm', text: 'Copy', attrs: { 'data-copy-names': list.map(c => c.name).join('\n') } })}</div>
          <div class="comp-list">${list.map(rowHtml).join('')}</div>
        </div>`;
      }).join('');

      tabBody = `
        <div class="dact-top component-actions">
          <button type="button" class="btn sm" data-add-changes="${esc(t.id)}">＋ Add changes</button>
        </div>
        <div class="comp-counts">${countParts}</div>
        ${sections}${jclHtml}${otherSecs}
        ${!comps.length ? `<div class="none">No components yet. Click <b>＋ Add changes</b> to add components under tags.</div>` : ''}
        ${String(t.remarks || '').trim() ? `<div class="comp-sec task-remarks"><div class="comp-sec-head">Remarks</div><div class="task-remarks-body">${esc(t.remarks)}</div></div>` : ''}
        ${renderTaskCommentsHtml(t.id)}`;
    } else if (F_taskTab === 'analysis') {
      if (!isOwnerOfTask(t)) {
        tabBody = `<div class="notes-view none">Analysis is visible to the task owner.</div>`;
      } else {
        tabBody = `
          <div class="notes-view" id="analysisView">${t.analysis ? renderRichNotesHtml(t.analysis) : '<span class="none">No analysis notes yet.</span>'}</div>
          <textarea id="analysisEdit" class="notes-edit hidden" placeholder="Write analysis notes… Paste screenshots with Ctrl+V.">${esc(t.analysis)}</textarea>
          <div class="dact-top">
            ${renderButton({ className: 'btn sm', icon: EDIT_ICON, text: 'Edit analysis', attrs: { id: 'btnEditAnalysis' } })}
            <button type="button" class="btn sm hidden" id="btnSaveAnalysis">💾 Save</button>
            <span class="autosave-hint" id="analysisSaveHint"></span>
          </div>`;
      }
    } else {
      const withNotes = comps.filter(c => String(c.notes || '').trim());
      if (!withNotes.length) {
        tabBody = `<div class="none">No change notes recorded on any component yet.</div>`;
      } else {
        const plain = withNotes.map(c => `${componentExportTitle(c)} → ${c.name}\n${c.notes}`).join('\n\n');
        tabBody = `
          <div class="dact-top all-changes-actions">
            ${renderButton({ className: 'btn ghost sm', icon: COPY_ICON, text: 'Copy all changes', attrs: { 'data-copy-names': plain } })}
          </div>
          ${withNotes.map(c => `<div class="allch-item">
            <div class="allch-head">
              <span>${esc(componentExportTitle(c))} → ${esc(c.name)}</span>
              ${renderButton({ className: 'comp-note-edit', icon: EDIT_ICON, attrs: { 'data-edit-notes-comp': c.id, title: 'Edit change notes', 'aria-label': `Edit change notes for ${c.name}` } })}
            </div>
            <div class="allch-body">${renderRichNotesHtml(c.notes)}</div>
          </div>`).join('')}`;
      }
    }

    return `<div class="dpanel">
      <div class="dtitle">
        <h3><span class="tid task-id-edit" data-task-id-edit="${esc(t.id)}" title="Double-click to rename">#${esc(t.id)}</span> ${esc(t.name || '(no name)')}</h3>
        <button type="button" class="badge statusbtn ${STATUS_BADGE.get(t.status)}" data-tid="${esc(t.id)}">${esc(t.status)} ▾</button>
        <button type="button" class="dclose" data-close>✕ Close</button>
      </div>
      <div class="dmeta">${esc(t.release)} · ${USER_ICON}${esc(t.user || 'Unassigned')} · updated ${esc(t.updated || '—')}</div>
      ${t.desc ? `<div class="dmeta task-description">${esc(t.desc)}</div>` : ''}
      <div class="dprog"><b>${p.total ? `Progress · ${p.done}/${p.total}` : 'Progress'}</b>${barHtml(p.pct, p.total)}</div>
      <div class="dact-top">
        ${renderButton({ className: 'btn ghost sm', icon: EDIT_ICON, text: 'Edit task', attrs: { 'data-edit-task': t.id } })}
        ${FEATURES.copyTask ? renderButton({ className: 'btn ghost sm', icon: COPY_ICON, text: 'Copy task', attrs: { 'data-copy-task': t.id } }) : ''}
        ${FEATURES.oneNoteExport && showTaskExport ? renderButton({ className: 'btn ghost sm', icon: EXPORT_ICON, text: 'Export task', attrs: { 'data-export-task': t.id, title: 'Preview and export task details' } }) : ''}
        ${renderButton({ className: 'btn task-delete-btn sm', icon: DELETE_ICON, text: 'Delete task', attrs: { 'data-delete-task': t.id } })}
      </div>
      <div class="dtabs" role="tablist">
        <button type="button" data-ttab="components" class="${F_taskTab === 'components' ? 'active' : ''}">Components</button>
        <button type="button" data-ttab="analysis" class="${F_taskTab === 'analysis' ? 'active' : ''}">Analysis</button>
        <button type="button" data-ttab="allchanges" class="${F_taskTab === 'allchanges' ? 'active' : ''}">All changes</button>
        ${F_taskTab !== 'components' ? `<button type="button" class="task-view-fullscreen" data-task-fullscreen title="Full screen" aria-label="Full screen">${FULLSCREEN_ICON}</button>` : ''}
      </div>
      ${tabBody}
    </div>`;
  }

  /* ================= COMPONENT PAGE ================= */
  function renderComponentPageHtml(t, c) {
    const rel = relOfTask(t);
    const canTick = rel && rel.status === 'In Progress' && t.status === 'In Progress';
    const clashes = findClashes(c.type, c.env, c.name, t.id);
    const editingNotes = F_editCompNotes;
    return `<div class="dpanel">
      <button type="button" class="comp-page-back" data-back-task>← Back to task #${esc(t.id)}</button>
      <div class="comp-page-head">
        <input type="checkbox" class="comp-chk" data-comp-chk="${esc(c.id)}" ${c.done ? 'checked' : ''} ${canTick ? '' : `disabled title="${esc(MSG.chkDisabled)}"`}>
        <span class="envtag">${esc(c.type)}${c.env ? ` · ${esc(c.env)}` : ''}</span>
        ${c.isNew ? '<span class="tag new-tag">NEW</span>' : ''}
        <h3>${esc(c.name)}</h3>
      </div>
      ${clashes.map(h => `<div class="clash-box ${h.isOpen ? 'open' : 'done'}">${esc(clashText(h, c.name))}</div>`).join('')}
      <div class="comp-notes-header">
        <h4>Change notes</h4>
        ${renderButton({ className: `comp-note-edit ${editingNotes ? 'hidden' : ''}`, icon: EDIT_ICON, attrs: { id: 'btnEditCompNotes', title: 'Edit change notes', 'aria-label': 'Edit change notes' } })}
      </div>
      <div class="notes-view ${editingNotes ? 'hidden' : ''}" id="compNotesView">${c.notes ? renderRichNotesHtml(c.notes) : '<span class="none">No change notes yet.</span>'}</div>
      <textarea id="compNotesEdit" class="notes-edit ${editingNotes ? '' : 'hidden'}" data-comp-edit="${esc(c.id)}" placeholder="Describe what changed… Paste screenshots with Ctrl+V.">${esc(c.notes)}</textarea>
      <div class="dact-top">
        <button type="button" class="btn sm ${editingNotes ? '' : 'hidden'}" id="btnSaveCompNotes">💾 Save</button>
        <span class="autosave-hint" id="compSaveHint"></span>
      </div>
    </div>`;
  }

  /* ================= DIALOGS: NEW RELEASE, NEW TASK, EDIT TASK, ADD CHANGES, COPY TASK, SETTINGS ================= */
  function openNewReleaseDialog() {
    const ov = modal(`
      <h3>New Release</h3>
      <label for="nrName">Release Number *</label>
      <input id="nrName" type="text" placeholder="e.g. Release 04" autocomplete="off">
      <div id="nrHint" class="hint hidden"></div>
      <label for="nrNotes">Notes (optional)</label>
      <input id="nrNotes" type="text" placeholder="Optional release notes">
      <label for="nrStatus">Status</label>
      <select id="nrStatus">
        <option value="Upcoming" selected>Upcoming</option>
        <option value="In Progress">In Progress</option>
        <option value="On Hold">On Hold</option>
      </select>
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ text: 'Create release', attrs: { 'data-a': 'save' } })}
      </div>
    `);
    const inp = ov.querySelector('#nrName'), hint = ov.querySelector('#nrHint');
    inp.addEventListener('input', () => {
      const v = inp.value.trim();
      if (!v) { hint.classList.add('hidden'); return; }
      hint.classList.remove('hidden');
      if (findRelease(v)) { hint.className = 'hint err'; hint.textContent = 'This release already exists.'; }
      else { hint.className = 'hint new'; hint.textContent = `${v} does not exist – it will be created.`; }
    });
    const done = () => ov.remove();
    ov.addEventListener('click', async e => {
      if (e.target === ov || e.target.dataset.a === 'cancel') { done(); return; }
      if (e.target.dataset.a === 'save') {
        const name = inp.value.trim();
        if (!name) return toast('Release name is required.', 'err');
        if (findRelease(name)) return toast('This release already exists.', 'err');
        const notes = ov.querySelector('#nrNotes').value.trim();
        const status = safeRelStatus(ov.querySelector('#nrStatus').value);
        try {
          await commit(() => { state.releases.push({ name, status, notes, created: nowStr(), completedOn: '' }); });
          F_rel = name; F_sel = null; F_compId = null;
          done(); renderAll(); toast(`Release "${name}" created.`, 'ok');
        } catch (err) { toast(err.message, 'err'); }
      }
    });
    inp.focus();
  }

  function openNewTaskDialog(relName) {
    const rel = findRelease(relName);
    if (!rel) return alertBox('Select a release', 'Please choose a release first before adding a task.');
    if (rel.status === 'Completed') return alertBox('Release is Completed', MSG.addCompleted);

    const ov = modal(`
      <h3>＋ Add Task</h3>
      <p>This task will be added to <b>${esc(rel.name)}</b>.</p>
      ${formField({ id: 'ntId', label: 'Task Number *', placeholder: 'e.g. 3169', autocomplete: 'off' })}
      <div id="ntHint" class="hint hidden"></div>
      ${formField({ id: 'ntName', label: 'Task Name *', placeholder: 'Short task title' })}
      ${formField({ id: 'ntDesc', label: 'Description', rows: 3, placeholder: 'Optional details…' })}
      ${formField({ id: 'ntUser', label: 'Assigned To *', list: 'ntUserList', value: isEveryone() ? '' : curUser, placeholder: 'e.g. Asha' })}
      <datalist id="ntUserList">${state.users.map(u => `<option value="${esc(u.name)}">`).join('')}</datalist>
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ text: 'Save task', attrs: { 'data-a': 'save' } })}
      </div>
    `);
    const idInp = ov.querySelector('#ntId'), hint = ov.querySelector('#ntHint');
    idInp.addEventListener('input', () => {
      const v = idInp.value.trim();
      const ex = v ? findTask(v) : null;
      hint.classList.toggle('hidden', !ex);
      if (ex) { hint.className = 'hint err'; hint.textContent = `Task ${ex.id} already exists in ${ex.release}.`; }
    });
    const done = () => ov.remove();
    ov.addEventListener('click', async e => {
      if (e.target === ov || e.target.dataset.a === 'cancel') { done(); return; }
      if (e.target.dataset.a === 'save') {
        const id = idInp.value.trim();
        const name = ov.querySelector('#ntName').value.trim();
        const desc = ov.querySelector('#ntDesc').value.trim();
        const user = ov.querySelector('#ntUser').value.trim();
        if (!id || !name || !user) return toast('Task number, name, and assigned person are required.', 'err');
        if (findTask(id)) return alertBox('Duplicate task', `Task ${id} already exists in ${findTask(id).release}.`);
        try {
          await commit(() => {
            if (!findUser(user)) state.users.push({ name: user, created: nowStr() });
            state.tasks.push({ release: rel.name, id, user, name, desc, analysis: '', remarks: '', status: 'Not Started', updated: nowStr() });
          });
          F_sel = id; F_compId = null; F_taskTab = 'components'; drawerOpen = true;
          done(); renderAll(); toast(`Task #${id} created.`, 'ok');
        } catch (err) { toast(err.message, 'err'); }
      }
    });
    idInp.focus();
  }

  function openAddChangesDialog(taskId) {
    const t = findTask(taskId);
    if (!t) return;
    const rel = relOfTask(t);
    const blk = relBlockedMsg(rel, 'changes');
    if (blk) return alertBox('Cannot add changes', blk);

    const tags = ['#cobol', '#copybook', '#jcl', '#DWLG', '#DDLG', '#DILG', '#PROD', '#table', '#files', '#compile', '#new'];
    const ov = modal(`
      <h3>＋ Add changes — Task #${esc(t.id)}</h3>
      <div class="tag-bar">${tags.map(tg => `<button type="button" class="tag-btn" data-ins-tag="${tg}">${tg}</button>`).join('')}</div>
      <div class="addch-grid">
        <div class="ghost-wrap">
          <div class="ghost-box">
            <pre class="ghost-mirror" id="acMirror"></pre>
            <textarea class="ghost-input" id="acInput" spellcheck="false" placeholder="#cobol&#10;EP0KU990&#10;#jcl&#10;#DWLG&#10;EW0KU990&#10;#table&#10;TABLE01&#10;#new&#10;NEWPROG"></textarea>
          </div>
          <div class="ghost-hint">Press <b>Tab</b> to accept grey suggestion · <b>Esc</b> to dismiss · <b>↑/↓</b> to cycle.</div>
        </div>
        <div class="preview-pane" id="acPreview"><h4>Live preview</h4><div class="none">Start typing under a tag…</div></div>
      </div>
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ text: 'Save changes', attrs: { 'data-a': 'save' } })}
      </div>
    `, true);

    const inp = ov.querySelector('#acInput');
    const mirror = ov.querySelector('#acMirror');
    const prev = ov.querySelector('#acPreview');
    let ghostList = [];
    let ghostIdx = 0;
    let ghostTargetIsNew = false;
    let ghostInsertedNew = false;
    let ghostDismissed = false;
    const suggestedNames = new Map();
    const approvedNames = new Set();
    const dismissedSuggestionNames = new Set();
    const dismissedWarningNames = new Set();
    const dismissedParserWarnings = new Set();
    const dismissedEnvironmentWarnings = new Set();
    const suggestionKey = (env, name) => `JCL|${env}|${norm(name)}`;

    function getCurrentSuggestion() {
      ghostTargetIsNew = false;
      if (!showSuggestions || ghostDismissed) return [];
      const pos = inp.selectionStart ?? inp.value.length;
      const before = inp.value.slice(0, pos);
      const after = inp.value.slice(pos);
      const lineStart = before.lastIndexOf('\n') + 1;
      const curLine = before.slice(lineStart);
      if (after.length && after[0] !== '\n') return [];

      const prefix = before.slice(0, lineStart);
      const aboveParsed = parseTagInput(prefix);
      let curType = null, curEnv = '';
      const aboveLines = prefix.split('\n').reverse();
      for (const rl of aboveLines) {
        const s = rl.trim().toLowerCase();
        if (!s.startsWith('#')) continue;
        const toks = s.split(/\s+/);
        if (toks.includes('#dwlg')) { curType = 'JCL'; curEnv = 'DWLG'; break; }
        if (toks.includes('#ddlg')) { curType = 'JCL'; curEnv = 'DDLG'; break; }
        if (toks.includes('#dilg')) { curType = 'JCL'; curEnv = 'DILG'; break; }
        if (toks.includes('#prod') || toks.includes('#dplg')) { curType = 'JCL'; curEnv = 'PROD'; break; }
        if (toks.includes('#cobol')) { curType = 'COBOL'; break; }
        if (toks.includes('#copybook') || toks.includes('#copybooks')) { curType = 'COPYBOOK'; break; }
        if (toks.includes('#table')) { curType = 'TABLE'; break; }
        if (toks.includes('#files') || toks.includes('#file')) { curType = 'FILES'; break; }
        if (toks.includes('#compile')) { curType = 'COMPILE'; break; }
      }
      if (!curType) return [];

      if (curType === 'JCL' && curEnv && !curLine.trim()) {
        const probe = parseTagInput(`${prefix}__RT_SUGGESTION__`).items.find(x =>
          x.type === 'JCL' && x.env === curEnv && x.name === '__RT_SUGGESTION__'
        );
        ghostTargetIsNew = Boolean(probe?.isNew);
        return getJclSuggestions(curEnv, aboveParsed.items);
      }

      const typedPrefix = curLine.trim().toUpperCase();
      if (typedPrefix.length < 2 || curType === 'FILES') return [];
      const seen = new Set(), out = [];
      state.components
        .filter(c => c.type === curType && (curType !== 'JCL' || c.env === curEnv))
        .forEach(c => {
          const nm = c.name.toUpperCase();
          if (nm.startsWith(typedPrefix) && nm !== typedPrefix && !seen.has(nm)) {
            seen.add(nm);
            out.push({ name: nm, label: '', isNew: false, env: '' });
          }
        });
      return out.slice(0, 8);
    }

    function getJclSuggestions(targetEnv, typedItems = []) {
      const existing = compsOfTask(t.id);
      const targetNames = new Set([
        ...existing.filter(c => c.type === 'JCL' && c.env === targetEnv).map(c => norm(c.name)),
        ...typedItems.filter(x => x.type === 'JCL' && x.env === targetEnv).map(x => norm(x.name))
      ]);
      const sourcePriority = { PROD: 0, DDLG: 1 };
      const sources = [
        ...typedItems.filter(x => x.type === 'JCL'),
        ...existing.filter(x => x.type === 'JCL')
      ].filter(x => Object.prototype.hasOwnProperty.call(sourcePriority, x.env))
        .sort((a, b) => sourcePriority[a.env] - sourcePriority[b.env]);
      const out = [];
      const seen = new Set(targetNames);
      const add = suggestion => {
        const key = norm(suggestion.name);
        if (seen.has(key) || dismissedSuggestionNames.has(suggestionKey(targetEnv, suggestion.name))) return;
        seen.add(key);
        out.push({ ...suggestion, env: targetEnv });
      };
      sources.forEach(source => {
        if (source.env === targetEnv) return;
        const converted = convertJcl(source.name, source.env, targetEnv);
        if (!converted) return;
        add({
          name: converted.name,
          label: source.loadJobTable ? `load job · ${source.loadJobTable}` : `from ${source.name}`,
          isNew: Boolean(source.isNew),
          optional: targetEnv === 'DWLG'
        });
      });
      const tables = [
        ...typedItems.filter(x => x.type === 'TABLE').map(x => x.name),
        ...existing.filter(x => x.type === 'TABLE').map(x => x.name)
      ];
      tables.forEach(table => {
        const prodName = loadJobFromTable(table);
        const converted = prodName && convertJcl(prodName, 'PROD', targetEnv);
        if (!converted) return;
        add({
          name: converted.name,
          label: `load job · ${table}`,
          isNew: false,
          optional: targetEnv === 'DWLG'
        });
      });
      return out;
    }
    function transformJclInputLines(targetEnv, transformLine) {
      const typeTags = {
        '#cobol': 'COBOL', '#copybook': 'COPYBOOK', '#copybooks': 'COPYBOOK',
        '#table': 'TABLE', '#files': 'FILES', '#file': 'FILES', '#compile': 'COMPILE'
      };
      const envTags = { '#dwlg': 'DWLG', '#ddlg': 'DDLG', '#dilg': 'DILG', '#prod': 'PROD', '#dplg': 'PROD' };
      let currentType = '', currentEnvs = [], changed = false;
      const sourceLines = inp.value.split(/\r?\n/);
      const lines = [];
      const applyTransform = raw => {
        const result = transformLine(raw);
        return {
          value: result.value ?? raw,
          keep: result.keep !== false,
          changed: Boolean(result.changed)
        };
      };
      for (let i = 0; i < sourceLines.length; i++) {
        const raw = sourceLines[i];
        const line = raw.trim();
        if (line.startsWith('#')) {
          const tokens = line.toLowerCase().split(/\s+/);
          const envs = [...new Set(tokens.map(token => envTags[token]).filter(Boolean))];
          if (envs.length > 1 && envs.includes(targetEnv)) {
            let end = i + 1;
            while (end < sourceLines.length) {
              const next = sourceLines[end].trim();
              if (next.startsWith('#') && next.toLowerCase() !== '#new') {
                const nextTokens = next.toLowerCase().split(/\s+/);
                if (nextTokens.some(token => envTags[token] || token === '#jcl' || typeTags[token])) break;
              }
              end++;
            }
            const body = sourceLines.slice(i + 1, end);
            const transformedBody = body.map(applyTransform);
            if (transformedBody.some(result => result.changed)) {
              envs.forEach(env => {
                lines.push(`#${env}`);
                const results = env === targetEnv ? transformedBody : body.map(value => ({ value, keep: true }));
                results.forEach(result => { if (result.keep) lines.push(result.value); });
              });
              changed = true;
              currentType = 'JCL';
              currentEnvs = envs;
              i = end - 1;
              continue;
            }
          }
          if (envs.length) {
            currentType = 'JCL';
            currentEnvs = envs;
          } else if (tokens.includes('#jcl')) {
            currentType = 'JCL';
            currentEnvs = [];
          } else {
            const typeTag = tokens.find(token => typeTags[token]);
            if (typeTag) {
              currentType = typeTags[typeTag];
              currentEnvs = [];
            }
          }
          lines.push(raw);
          continue;
        }
        if (currentType !== 'JCL' || !currentEnvs.includes(targetEnv)) {
          lines.push(raw);
          continue;
        }
        const result = applyTransform(raw);
        if (result.changed) changed = true;
        if (result.keep) lines.push(result.value);
      }
      if (changed) inp.value = lines.join('\n');
      return changed;
    }

    function removeJclSuggestionFromInput(targetEnv, targetName) {
      const changed = transformJclInputLines(targetEnv, raw => {
        const line = raw.trim();
        const loadJob = /^(\S+)\s+-\s+(.+)$/i.exec(line);
        const names = loadJob ? [loadJob[1]] : line.split(/[\s,;]+/).filter(Boolean);
        const remaining = names.filter(name => norm(name) !== norm(targetName));
        if (remaining.length === names.length) return { value: raw };
        return {
          value: remaining.length ? (loadJob ? `${remaining[0]} - ${loadJob[2]}` : remaining.join(' ')) : '',
          keep: remaining.length > 0,
          changed: true
        };
      });
      if (changed) {
        inp.dispatchEvent(new Event('input', { bubbles: true }));
      }
    }

    function correctJclNameInInput(targetEnv, oldName, correctedName) {
      return transformJclInputLines(targetEnv, raw => replaceJclNameTokens(raw, oldName, correctedName));
    }
    function updatePreviewAndGhost() {
      const parsed = parseTagInput(inp.value);
      const existing = compsOfTask(t.id);
      const isDup = it => existing.some(c => c.type === it.type && c.env === it.env && norm(c.name) === norm(it.name));
      const toAdd = parsed.items.filter(it => !isDup(it));
      const skipped = parsed.items.filter(isDup);

      let h = `<h4>Live preview (${toAdd.length} new${skipped.length ? `, ${skipped.length} duplicate skipped` : ''})</h4>`;
      parsed.errors.forEach(e => { h += `<div class="prev-err">✖ ${esc(e)}</div>`; });
      if (showWarnings) {
        const environmentWarnings = jclEnvironmentWarningGroups(parsed.items);
        const environmentMessages = new Set(environmentWarnings.flatMap(warning => warning.messages));
        parsed.warnings.forEach(w => {
          if (environmentMessages.has(w) || dismissedParserWarnings.has(w)) return;
          h += renderWarningRow(
            esc(w),
            renderDismissButton({ attrs: { 'data-dismiss-parser-warning': true, 'data-warning': w } })
          );
        });
        const visibleEnvironmentWarnings = environmentWarnings.filter(warning => !dismissedEnvironmentWarnings.has(warning.key));
        visibleEnvironmentWarnings.forEach(warning => {
          const corrected = correctJclNameForEnv(warning.name, warning.env);
          const acceptButton = showAcceptWarningChanges
            ? renderAcceptButton({
              attrs: { 'data-accept-jcl-warning': true, 'data-warning-env': warning.env, 'data-warning-name': warning.name },
              title: corrected ? 'Correct this JCL name' : 'This name cannot be safely corrected automatically',
              ariaLabel: `Correct ${warning.name} for ${warning.env}`,
              disabled: !corrected
            })
            : '';
          h += renderWarningRow(
            `<b>${esc(warning.env)} · ${corrected ? `Use ${esc(corrected)}` : esc(warning.name)}</b> — ${warning.messages.map(esc).join(' ')}`,
            acceptButton,
            renderDismissButton({
              attrs: { 'data-dismiss-jcl-warning': true, 'data-warning-key': warning.key },
              ariaLabel: `Dismiss ${warning.env} naming warning`
            })
          );
        });
        if (showAcceptWarningChanges && visibleEnvironmentWarnings.some(warning => correctJclNameForEnv(warning.name, warning.env))) {
          h += renderButton({ className: 'btn ghost sm', text: '✓ Accept all naming corrections', attrs: { 'data-accept-all-jcl-warnings': true } });
        }
      }
      const presentKeys = new Set(parsed.items.filter(x => x.type === 'JCL').map(x => suggestionKey(x.env, x.name)));
      for (const key of suggestedNames.keys()) {
        if (!presentKeys.has(key)) { suggestedNames.delete(key); approvedNames.delete(key); }
      }
      const renderPreviewItem = it => {
        const dup = isDup(it);
        const clashes = dup ? [] : findClashes(it.type, it.env, it.name, t.id);
        const top = clashes.find(c => c.isOpen) || clashes[0];
        const clashMsg = clashes.map(x => clashText(x, it.name)).join('\n');
        const key = it.type === 'JCL' ? suggestionKey(it.env, it.name) : '';
        const removeSuggestion = key && suggestedNames.has(key)
          ? renderDismissButton({
            attrs: { 'data-dismiss-add-suggestion': true, 'data-suggestion-env': it.env, 'data-suggestion-name': it.name },
            title: 'Remove suggested name',
            ariaLabel: `Remove suggested name ${it.name}`
          })
          : '';
        return `<div class="prev-item ${dup ? 'prev-skip' : ''}">${esc(it.name)}${it.loadJobTable ? ` <small>load job · ${esc(it.loadJobTable)}</small>` : ''} ${dup ? '<small>(exists)</small>' : top ? `<button type="button" class="clash-ico ${top.isOpen ? 'open' : 'done'}" data-clash-msg="${esc(clashMsg)}" title="${esc(clashText(top, it.name))}" aria-label="View clash warning">${top.isOpen ? '⚠' : 'ℹ'}</button>` : ''}${removeSuggestion}</div>`;
      };
      COMP_TYPES.forEach(tp => {
        const typeItems = parsed.items.filter(x => x.type === tp);
        if (!typeItems.length) return;
        if (tp === 'JCL') {
          h += `<div class="prev-grp"><b>JCL (${typeItems.length})</b>`;
          ENVS.forEach(env => {
            const envItems = typeItems.filter(x => x.env === env);
            if (!envItems.length) return;
            h += `<div class="prev-env">${env}</div>`;
            envItems.filter(x => !x.isNew).forEach(it => { h += renderPreviewItem(it); });
            const newItems = envItems.filter(x => x.isNew);
            if (newItems.length) {
              h += `<div class="prev-new-label">${componentNewLabel('JCL')}</div>`;
              newItems.forEach(it => { h += renderPreviewItem(it); });
            }
          });
          h += `</div>`;
          return;
        }
        const groups = [
          { title: TYPE_LABEL[tp], list: typeItems.filter(x => !x.isNew) },
          { title: componentNewLabel(tp), list: typeItems.filter(x => x.isNew) }
        ];
        groups.forEach(group => {
          if (!group.list.length) return;
          h += `<div class="prev-grp"><b>${group.title} (${group.list.length})</b>`;
          group.list.forEach(it => { h += renderPreviewItem(it); });
          h += `</div>`;
        });
      });

      if (showSuggestions) {
        const pending = [...suggestedNames.entries()].filter(([key]) => !approvedNames.has(key));
        const available = ENVS.flatMap(env => getJclSuggestions(env, parsed.items));
        h += `<div class="suggestion-block"><h4>Suggested names</h4>`;
        if (pending.length) {
          if (showWarnings && pending.some(([key]) => !dismissedWarningNames.has(key))) {
            h += `<div class="suggestion-hint"><span>Suggested names — please check them, then press “Approve”.</span>
              ${renderDismissButton({ attrs: { 'data-dismiss-suggestion-warning': true }, ariaLabel: 'Dismiss suggestion warning' })}</div>`;
          }
          h += renderButton({ className: 'btn ghost sm suggestion-approve', text: '✓ Approve suggested names', attrs: { 'data-approve-suggestions': true } });
        }
        if (available.length) {
          ENVS.forEach(env => {
            const envSuggestions = available.filter(x => x.env === env);
            if (!envSuggestions.length) return;
            h += `<div class="suggestion-env"><b>${env}</b>${envSuggestions.map(x => {
              const acceptButton = renderSuggestionAcceptButton({
                attrs: { 'data-accept-add-suggestion': true, 'data-suggestion-env': x.env, 'data-suggestion-name': x.name },
                ariaLabel: `Accept suggestion ${x.name}`
              });
              const dismissButton = renderDismissButton({
                attrs: { 'data-dismiss-add-suggestion': true, 'data-suggestion-env': x.env, 'data-suggestion-name': x.name },
                title: 'Ignore this suggestion',
                ariaLabel: `Ignore suggestion ${x.name}`
              });
              return `<div class="suggestion-row"><code>${esc(x.name)}</code><span>${esc(x.label)}</span>${x.optional ? '<small>optional – not every job exists in DWLG</small>' : ''}${x.isNew ? '<small>Create new JCL</small>' : ''}<span class="suggestion-actions">${acceptButton}${dismissButton}</span></div>`;
            }).join('')}</div>`;
          });
          h += renderButton({ className: 'btn ghost sm', text: 'Add all to the box', attrs: { 'data-add-all-suggestions': true } });
        } else {
          h += `<div class="none">No other environment names to suggest.</div>`;
        }
        h += `</div>`;
      }
      prev.innerHTML = h;

      // Ghost mirror
      ghostList = getCurrentSuggestion();
      if (ghostIdx >= ghostList.length) ghostIdx = 0;
      const pos = inp.selectionStart ?? inp.value.length;
      const before = inp.value.slice(0, pos);
      const lineStart = before.lastIndexOf('\n') + 1;
      const typed = before.slice(lineStart).trim();
      const sug = ghostList[ghostIdx];
      const ghostSuffix = sug ? (typed ? sug.name.slice(typed.length) : sug.name) : '';
      const ghostLabel = sug ? `${sug.label}${sug.optional ? ' · optional – not every job exists in DWLG' : ''}` : '';
      mirror.innerHTML = `${esc(before)}<span class="ghost-text">${esc(ghostSuffix)}</span>${ghostLabel ? `<span class="ghost-label"> ${esc(ghostLabel)}</span>` : ''}${esc(inp.value.slice(pos))}`;
    }

    inp.addEventListener('input', () => { ghostIdx = 0; ghostDismissed = false; ghostInsertedNew = false; updatePreviewAndGhost(); });
    inp.addEventListener('keyup', updatePreviewAndGhost);
    inp.addEventListener('scroll', () => { mirror.scrollTop = inp.scrollTop; });
    inp.addEventListener('keydown', e => {
      if (e.key === 'Tab' && ghostList.length) {
        e.preventDefault();
        const sug = ghostList[ghostIdx];
        const pos = inp.selectionStart ?? inp.value.length;
        const before = inp.value.slice(0, pos);
        const lineStart = before.lastIndexOf('\n') + 1;
        const after = inp.value.slice(pos);
        let prefixTag = '';
        let acceptedIsNew = ghostTargetIsNew;
        if (sug.env && sug.isNew && !ghostTargetIsNew) {
          prefixTag = '#new\n';
          acceptedIsNew = true;
          ghostInsertedNew = true;
        } else if (sug.env && !sug.isNew && ghostTargetIsNew && ghostInsertedNew) {
          prefixTag = `#${sug.env}\n`;
          acceptedIsNew = false;
          ghostInsertedNew = false;
        }
        const insertion = `${prefixTag}${sug.name}\n`;
        inp.value = before.slice(0, lineStart) + insertion + after;
        inp.selectionStart = inp.selectionEnd = lineStart + insertion.length;
        if (sug.env) {
          const accepted = { ...sug, isNew: Boolean(sug.isNew || acceptedIsNew) };
          suggestedNames.set(suggestionKey(sug.env, sug.name), accepted);
        }
        ghostIdx = 0;
        updatePreviewAndGhost();
      } else if (e.key === 'Escape' && ghostList.length) {
        e.stopPropagation();
        ghostDismissed = true;
        ghostList = [];
        mirror.innerHTML = '';
      } else if (e.key === 'ArrowDown' && ghostList.length > 1) {
        e.preventDefault(); ghostIdx = (ghostIdx + 1) % ghostList.length; updatePreviewAndGhost();
      } else if (e.key === 'ArrowUp' && ghostList.length > 1) {
        e.preventDefault(); ghostIdx = (ghostIdx - 1 + ghostList.length) % ghostList.length; updatePreviewAndGhost();
      }
    });

    ov.querySelectorAll('[data-ins-tag]').forEach(b => b.addEventListener('click', () => {
      const tg = b.dataset.insTag;
      const pos = inp.selectionStart ?? inp.value.length;
      const pre = pos > 0 && inp.value[pos - 1] !== '\n' ? '\n' : '';
      const ins = `${pre}${tg}\n`;
      inp.value = inp.value.slice(0, pos) + ins + inp.value.slice(pos);
      inp.selectionStart = inp.selectionEnd = pos + ins.length;
      ghostInsertedNew = false;
      inp.focus();
      updatePreviewAndGhost();
    }));

    const insertSuggestionsIntoInput = (suggestions, approve = false) => {
      const chunks = [];
      ENVS.forEach(env => {
        const list = suggestions.filter(suggestion => suggestion.env === env);
        if (!list.length) return;
        const ordinary = list.filter(suggestion => !suggestion.isNew);
        const newlyCreated = list.filter(suggestion => suggestion.isNew);
        chunks.push(`#${env}${ordinary.length ? `\n${ordinary.map(suggestion => suggestion.name).join('\n')}` : ''}${newlyCreated.length ? `\n#new\n${newlyCreated.map(suggestion => suggestion.name).join('\n')}` : ''}`);
        list.forEach(suggestion => {
          const key = suggestionKey(env, suggestion.name);
          suggestedNames.set(key, suggestion);
          if (approve) approvedNames.add(key);
        });
      });
      if (!chunks.length) return;
      const addition = chunks.join('\n');
      inp.value = `${inp.value.trimEnd()}${inp.value.trim() ? '\n' : ''}${addition}\n`;
      inp.selectionStart = inp.selectionEnd = inp.value.length;
      ghostInsertedNew = false;
      inp.focus();
      updatePreviewAndGhost();
    };

    prev.addEventListener('click', e => {
      if (e.target.closest('[data-accept-all-jcl-warnings]')) {
        const warnings = jclEnvironmentWarningGroups(parseTagInput(inp.value).items)
          .filter(warning => !dismissedEnvironmentWarnings.has(warning.key));
        let changed = false;
        warnings.forEach(warning => {
          const corrected = correctJclNameForEnv(warning.name, warning.env);
          if (corrected) changed = correctJclNameInInput(warning.env, warning.name, corrected) || changed;
          dismissedEnvironmentWarnings.delete(warning.key);
        });
        if (changed) inp.dispatchEvent(new Event('input', { bubbles: true }));
        return;
      }
      const acceptWarningBtn = e.target.closest('[data-accept-jcl-warning]');
      if (acceptWarningBtn) {
        const env = acceptWarningBtn.dataset.warningEnv;
        const name = acceptWarningBtn.dataset.warningName;
        const corrected = correctJclNameForEnv(name, env);
        if (corrected && correctJclNameInInput(env, name, corrected)) {
          dismissedEnvironmentWarnings.delete(`${env}|${norm(name)}`);
          inp.dispatchEvent(new Event('input', { bubbles: true }));
        }
        return;
      }
      const dismissJclWarningBtn = e.target.closest('[data-dismiss-jcl-warning]');
      if (dismissJclWarningBtn) {
        dismissedEnvironmentWarnings.add(dismissJclWarningBtn.dataset.warningKey);
        updatePreviewAndGhost();
        return;
      }
      const parserWarningBtn = e.target.closest('[data-dismiss-parser-warning]');
      if (parserWarningBtn) {
        dismissedParserWarnings.add(parserWarningBtn.dataset.warning);
        updatePreviewAndGhost();
        return;
      }
      if (e.target.closest('[data-dismiss-suggestion-warning]')) {
        suggestedNames.forEach((_, key) => {
          if (!approvedNames.has(key)) dismissedWarningNames.add(key);
        });
        updatePreviewAndGhost();
        return;
      }
      const acceptSuggestionBtn = e.target.closest('[data-accept-add-suggestion]');
      if (acceptSuggestionBtn) {
        const env = acceptSuggestionBtn.dataset.suggestionEnv;
        const name = acceptSuggestionBtn.dataset.suggestionName;
        const parsed = parseTagInput(inp.value);
        const suggestion = ENVS.flatMap(suggestionEnv => getJclSuggestions(suggestionEnv, parsed.items))
          .find(item => item.env === env && norm(item.name) === norm(name));
        if (suggestion) insertSuggestionsIntoInput([suggestion], true);
        return;
      }
      const removeSuggestionBtn = e.target.closest('[data-dismiss-add-suggestion]');
      if (removeSuggestionBtn) {
        const env = removeSuggestionBtn.dataset.suggestionEnv;
        const name = removeSuggestionBtn.dataset.suggestionName;
        const key = suggestionKey(env, name);
        dismissedSuggestionNames.add(key);
        const wasInserted = suggestedNames.has(key);
        suggestedNames.delete(key);
        approvedNames.delete(key);
        if (wasInserted) removeJclSuggestionFromInput(env, name);
        updatePreviewAndGhost();
        return;
      }
      if (e.target.closest('[data-approve-suggestions]')) {
        suggestedNames.forEach((_, key) => approvedNames.add(key));
        updatePreviewAndGhost();
        return;
      }
      if (e.target.closest('[data-add-all-suggestions]')) {
        const parsed = parseTagInput(inp.value);
        const available = ENVS.flatMap(env => getJclSuggestions(env, parsed.items));
        insertSuggestionsIntoInput(available);
      }
    });

    const done = () => ov.remove();
    ov.addEventListener('click', async e => {
      if (e.target === ov || e.target.dataset.a === 'cancel') { done(); return; }
      if (e.target.dataset.a === 'save') {
        const parsed = parseTagInput(inp.value);
        if (!parsed.items.length) return toast('No valid components to add.', 'err');
        const pending = [...suggestedNames.keys()].filter(key => !approvedNames.has(key));
        if (pending.length) {
          const approved = await confirmBox(
            'Approve suggested names?',
            `${pending.length} suggested names are not approved yet. Approve them and save?`,
            '',
            'Approve and save',
            'Go back'
          );
          if (!approved) return;
          pending.forEach(key => approvedNames.add(key));
        }
        try {
          let added = 0;
          await commit(() => {
            const target = findTask(t.id);
            const tRel = relOfTask(target);
            const block = relBlockedMsg(tRel, 'changes');
            if (block) throw new Error(block);
            const cur = compsOfTask(t.id);
            parsed.items.forEach(it => {
              if (cur.some(c => c.type === it.type && c.env === it.env && norm(c.name) === norm(it.name))) return;
              const rec = { id: nextCompId(), taskId: t.id, type: it.type, env: it.env, name: it.name, isNew: Boolean(it.isNew), done: false, notes: '', added: nowStr(), updated: nowStr() };
              state.components.push(rec);
              cur.push(rec);
              added++;
            });
            target.updated = nowStr();
          });
          done(); renderAll(); toast(`Added ${added} component${added === 1 ? '' : 's'}.`, 'ok');
        } catch (err) { alertBox('Could not save', err.message); }
      }
    });
    inp.focus();
  }

  function openEditTaskDialog(taskId) {
    const t = findTask(taskId);
    if (!t) return;
    const rel = relOfTask(t);
    const compRO = !rel || rel.status !== 'In Progress';
    const comps = compsOfTask(t.id);
    const namesOf = (type, env = '') => {
      const list = comps.filter(c => c.type === type && c.env === env);
      const ordinary = list.filter(c => type === 'COMPILE' || !c.isNew).map(c => c.name);
      const newlyCreated = type === 'COMPILE' ? [] : list.filter(c => c.isNew).map(c => c.name);
      return `${ordinary.join('\n')}${newlyCreated.length ? `${ordinary.length ? '\n' : ''}#new\n${newlyCreated.join('\n')}` : ''}`;
    };

    const ov = modal(`
      <h3>Edit Task #${esc(t.id)}</h3>
      <div class="form">
        ${formField({ id: 'etTaskNumber', label: 'Task Number', value: t.id, readOnly: true, wrapperClass: 'form-field' })}
        ${formField({ id: 'etRelease', label: 'Release', value: t.release, readOnly: true, wrapperClass: 'form-field' })}
        ${formField({ id: 'etName', label: 'Task Name *', value: t.name, wrapperClass: 'full' })}
        ${formField({ id: 'etDesc', label: 'Description', value: t.desc, rows: 2, wrapperClass: 'full' })}
        ${formField({ id: 'etUser', label: 'Assigned To', value: t.user, wrapperClass: 'form-field' })}
        <div><label for="etStatus">Status</label><select id="etStatus">${TASK_STATUSES.map(s => `<option ${t.status === s ? 'selected' : ''}>${s}</option>`).join('')}</select></div>
        <div class="edit-component-field">
          <div class="edit-field-head"><label for="etCOBOL">COBOL</label><button type="button" class="tag-btn edit-insert-new" data-edit-insert-new="#etCOBOL" ${compRO ? 'disabled' : ''}>#new</button></div>
          <textarea id="etCOBOL" ${compRO ? 'readonly' : ''}>${esc(namesOf('COBOL'))}</textarea>
        </div>
        <div class="edit-component-field">
          <div class="edit-field-head"><label for="etCOPYBOOK">Copybooks</label><button type="button" class="tag-btn edit-insert-new" data-edit-insert-new="#etCOPYBOOK" ${compRO ? 'disabled' : ''}>#new</button></div>
          <textarea id="etCOPYBOOK" ${compRO ? 'readonly' : ''}>${esc(namesOf('COPYBOOK'))}</textarea>
        </div>
        <div class="edit-component-field">
          <div class="edit-field-head"><label for="etTABLE">Tables</label><button type="button" class="tag-btn edit-insert-new" data-edit-insert-new="#etTABLE" ${compRO ? 'disabled' : ''}>#new</button></div>
          <textarea id="etTABLE" ${compRO ? 'readonly' : ''}>${esc(namesOf('TABLE'))}</textarea>
        </div>
        <div class="full jclgroup">
          <div class="edit-jcl-heading">
            <label>JCL Environments</label>
            <button type="button" class="btn ghost sm" id="btnFillEnvs" ${compRO ? 'disabled' : ''} ${showSuggestions ? '' : 'hidden'}>Fill other environments</button>
          </div>
          <div id="editSuggestionBanner"></div>
          <div class="fenv">
            ${ENVS.map(env => `<div class="edit-component-field">
              <div class="edit-field-head"><span class="envtag">${env}</span><button type="button" class="tag-btn edit-insert-new" data-edit-insert-new="#etJCL_${env}" ${compRO ? 'disabled' : ''}>#new</button></div>
              <textarea id="etJCL_${env}" ${compRO ? 'readonly' : ''}>${esc(namesOf('JCL', env))}</textarea>
            </div>`).join('')}
          </div>
        </div>
        <div class="edit-component-field">
          <div class="edit-field-head"><label for="etFILES">Files / Datasets</label><button type="button" class="tag-btn edit-insert-new" data-edit-insert-new="#etFILES" ${compRO ? 'disabled' : ''}>#new</button></div>
          <textarea id="etFILES" ${compRO ? 'readonly' : ''}>${esc(namesOf('FILES'))}</textarea>
        </div>
        <div class="edit-component-field">
          <div class="edit-field-head"><label for="etCOMPILE">Compile</label></div>
          <textarea id="etCOMPILE" ${compRO ? 'readonly' : ''}>${esc(namesOf('COMPILE'))}</textarea>
          <div class="hint warn hidden" id="editCompileNewWarning" role="alert">New programs are compiled automatically. Do not add a #new tag in Compile.</div>
        </div>
        <div class="full"><label for="etRemarks">Remarks</label><textarea id="etRemarks" rows="2">${esc(t.remarks)}</textarea></div>
      </div>
      ${compRO ? `<div class="hint err edit-blocked-message">${esc(relBlockedMsg(rel, 'changes'))}</div>` : ''}
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ text: 'Save changes', attrs: { 'data-a': 'save' } })}
      </div>
    `, true);

    const editSuggestedNames = new Map();
    const editApprovedNames = new Set();
    const editInsertedSuggestions = new Set();
    const editDismissedSuggestions = new Set();
    const editDismissedWarnings = new Set();
    const editDismissedNameWarnings = new Set();
    const editAcceptedNameWarnings = new Map();
    const editNameWarningOrder = new Map();
    let nextEditNameWarningOrder = 0;
    const editSuggestionKey = (env, name) => `${env}|${norm(name)}`;
    const parseJclBoxLine = line => {
      const clean = String(line || '').trim();
      if (!clean || clean.toLowerCase() === '#new') return { name: '', loadJobTable: '' };
      const match = /^(\S+)\s+-\s+(.+)$/i.exec(clean);
      return {
        name: (match ? match[1] : clean).toUpperCase(),
        loadJobTable: match && /^[A-Z0-9]{2}TB\d*?\d{2}$/i.test(match[2].trim()) ? match[2].trim().toUpperCase() : ''
      };
    };
    const parseEditJclBox = env => {
      let isNew = false;
      const seen = new Set(), out = [];
      ov.querySelector(`#etJCL_${env}`).value.split(/[\n\r]+/).forEach(line => {
        if (line.trim().toLowerCase() === '#new') { isNew = true; return; }
        const parsed = parseJclBoxLine(line);
        const key = norm(parsed.name);
        if (!key || seen.has(key)) return;
        seen.add(key);
        out.push({ ...parsed, isNew });
      });
      return out;
    };
    const appendEditJclSuggestions = (box, items) => {
      const lines = box.value.split(/\r?\n/);
      while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
      const normalNames = items.filter(x => !x.isNew).map(x => x.name);
      const newNames = items.filter(x => x.isNew).map(x => x.name);
      let markerIndex = lines.findIndex(line => line.trim().toLowerCase() === '#new');
      if (normalNames.length) lines.splice(markerIndex < 0 ? lines.length : markerIndex, 0, ...normalNames);
      markerIndex = lines.findIndex(line => line.trim().toLowerCase() === '#new');
      if (newNames.length) {
        if (markerIndex < 0) lines.push('#new');
        lines.splice(lines.length, 0, ...newNames);
      }
      box.value = lines.join('\n');
    };
    const removeEditJclSuggestion = (env, name) => {
      const box = ov.querySelector(`#etJCL_${env}`);
      box.value = box.value.split(/\r?\n/).filter(line => {
        if (line.trim().toLowerCase() === '#new') return true;
        if (norm(parseJclBoxLine(line).name) !== norm(name)) return true;
        return false;
      }).join('\n');
    };
    const correctEditJclName = (env, oldName, correctedName) => {
      const box = ov.querySelector(`#etJCL_${env}`);
      let changed = false;
      box.value = box.value.split(/\r?\n/).map(line => {
        if (line.trim().toLowerCase() === '#new') return line;
        const replacement = replaceJclNameTokens(line, oldName, correctedName);
        changed ||= replacement.changed;
        return replacement.value;
      }).join('\n');
      return changed;
    };
    const refreshEditSuggestionBanner = () => {
      editSuggestedNames.forEach((suggestion, key) => {
        if (!editApprovedNames.has(key) || !editInsertedSuggestions.has(key)) return;
        const isPresent = parseEditJclBox(suggestion.env).some(item => norm(item.name) === norm(suggestion.name));
        if (!isPresent) {
          editApprovedNames.delete(key);
          editInsertedSuggestions.delete(key);
        }
      });
      const allSuggestions = showSuggestions ? [...editSuggestedNames.entries()] : [];
      const pending = allSuggestions.filter(([key]) => !editApprovedNames.has(key));
      const banner = ov.querySelector('#editSuggestionBanner');
      const editJclItems = ENVS.flatMap(env =>
        parseEditJclBox(env).map(item => ({ ...item, type: 'JCL', env }))
      );
      const nameWarnings = [
        ...jclEnvironmentWarningGroups(editJclItems),
        ...editJclItems.filter(item => !NAME_RE.test(item.name)).map(item => ({
          key: `${item.env}|${norm(item.name)}|length`,
          env: item.env,
          name: item.name,
          messages: [`"${item.name}" doesn't match 1–8 chars (A-Z, 0-9, @, #, $, §).`],
          notEnvironmentCorrection: true
        }))
      ];
      nameWarnings.forEach(warning => {
        if (!editNameWarningOrder.has(warning.key)) {
          editNameWarningOrder.set(warning.key, nextEditNameWarningOrder++);
        }
      });
      editAcceptedNameWarnings.forEach((warning, key) => {
        const names = parseEditJclBox(warning.env).map(item => norm(item.name));
        if (names.includes(norm(warning.name)) || !names.includes(norm(warning.correctedName))) {
          editAcceptedNameWarnings.delete(key);
        }
      });
      const warningsByKey = new Map(nameWarnings.map(warning => [
        warning.key,
        { ...warning, order: editNameWarningOrder.get(warning.key) }
      ]));
      editAcceptedNameWarnings.forEach(warning => {
        if (!warningsByKey.has(warning.key)) {
          warningsByKey.set(warning.key, {
            ...warning,
            accepted: true,
            order: editNameWarningOrder.get(warning.key) ?? nextEditNameWarningOrder++
          });
        }
      });
      const visibleNameWarnings = showWarnings
        ? [...warningsByKey.values()]
          .sort((a, b) => a.order - b.order)
          .filter(warning => !editDismissedNameWarnings.has(warning.key))
        : [];
      let bannerHtml = visibleNameWarnings.map(warning => {
        const corrected = warning.notEnvironmentCorrection ? null : correctJclNameForEnv(warning.name, warning.env);
        const recommendedName = warning.correctedName || corrected;
        const canCorrect = Boolean(corrected) && !compRO;
        const acceptButton = warning.accepted
          ? renderSuggestionAcceptButton({
            accepted: true,
            ariaLabel: `Accepted correction for ${warning.name} in ${warning.env}`
          })
          : showAcceptWarningChanges && !warning.notEnvironmentCorrection
            ? renderAcceptButton({
              attrs: { 'data-accept-edit-jcl-warning': true, 'data-warning-env': warning.env, 'data-warning-name': warning.name },
              title: compRO ? 'Changes are read-only in this release' : canCorrect ? 'Correct this JCL name' : 'This name cannot be safely corrected automatically',
              ariaLabel: `Correct ${warning.name} for ${warning.env}`,
              disabled: !canCorrect
            })
            : '';
        return renderWarningRow(
          `<b>${esc(warning.env)} · ${recommendedName ? `Use ${esc(recommendedName)}` : esc(warning.name)}</b> — ${warning.messages.map(esc).join(' ')}`,
          acceptButton,
          renderDismissButton({
            attrs: { 'data-dismiss-edit-name-warning': true, 'data-warning-key': warning.key },
            ariaLabel: `Dismiss ${warning.env} JCL naming warning`
          })
        );
      }).join('');
      const correctableWarnings = nameWarnings.filter(warning =>
        !warning.notEnvironmentCorrection && !editDismissedNameWarnings.has(warning.key) &&
        correctJclNameForEnv(warning.name, warning.env)
      );
      if (showWarnings && showAcceptWarningChanges && !compRO && correctableWarnings.length) {
        bannerHtml += renderButton({ className: 'btn ghost sm', text: '✓ Accept all naming corrections', attrs: { 'data-accept-all-edit-jcl-warnings': true } });
      }
      if (allSuggestions.length) {
        const suggestionWarning = showWarnings && pending.some(([key]) => !editDismissedWarnings.has(key))
          ? `<div class="suggestion-hint"><span>Review suggested names. Accept to add them, or reject to ignore them.</span>
            ${renderDismissButton({ attrs: { 'data-dismiss-edit-warning': true }, ariaLabel: 'Dismiss suggestion warning' })}</div>`
          : '';
        bannerHtml += `${suggestionWarning}
        ${ENVS.map(env => {
          const items = allSuggestions.map(([, suggestion]) => suggestion).filter(x => x.env === env);
          return items.length ? `<div class="edit-suggestion-env"><b>${env}</b>${items.map(x =>
            `<div class="suggestion-row"><code>${esc(x.name)}</code><span>${esc(x.label)}</span>${x.optional ? '<small>optional – not every job exists in DWLG</small>' : ''}${x.isNew ? '<small>Create new JCL</small>' : ''}<span class="suggestion-actions">${renderSuggestionAcceptButton({
              accepted: editApprovedNames.has(editSuggestionKey(x.env, x.name)),
              attrs: { 'data-accept-edit-suggestion': true, 'data-suggestion-env': x.env, 'data-suggestion-name': x.name },
              ariaLabel: `Accept suggestion ${x.name}`
            })}${renderDismissButton({ attrs: { 'data-dismiss-edit-suggestion': true, 'data-suggestion-env': x.env, 'data-suggestion-name': x.name }, title: 'Reject suggestion', ariaLabel: `Reject suggestion ${x.name}` })}</span></div>`
          ).join('')}</div>` : '';
        }).join('')}
        <div class="edit-suggestion-actions">
          ${renderButton({ className: 'btn ghost sm', text: 'Accept all', attrs: { 'data-accept-all-edit-suggestions': true } })}
          ${renderButton({ className: 'btn ghost sm', text: 'Reject all', attrs: { 'data-reject-all-edit-suggestions': true } })}
        </div>`;
      }
      const hasApprovedRows = editApprovedNames.size > 0 || editAcceptedNameWarnings.size > 0;
      if (showApproveSelected && (allSuggestions.length || visibleNameWarnings.length)) {
        bannerHtml += `<div class="edit-suggestion-actions">${renderButton({
          className: 'btn ghost sm',
          text: 'Approve selected',
          attrs: { 'data-approve-selected-edit-suggestions': true, disabled: !hasApprovedRows }
        })}</div>`;
      }
      banner.innerHTML = bannerHtml ? `<div class="edit-suggestions-panel">${bannerHtml}</div>` : '';
    };
    ENVS.forEach(env => ov.querySelector(`#etJCL_${env}`).addEventListener('input', refreshEditSuggestionBanner));
    refreshEditSuggestionBanner();
    ov.querySelectorAll('[data-edit-insert-new]').forEach(button => button.addEventListener('click', () => {
      const box = ov.querySelector(button.dataset.editInsertNew);
      const lines = box.value.split(/\r?\n/);
      const markerLine = lines.findIndex(line => line.trim().toLowerCase() === '#new');
      if (markerLine >= 0) {
        if (!box.value.endsWith('\n')) {
          box.value += '\n';
          box.dispatchEvent(new Event('input', { bubbles: true }));
        }
        box.focus();
        box.selectionStart = box.selectionEnd = box.value.length;
        return;
      }
      const value = box.value.trimEnd();
      box.value = `${value}${value ? '\n' : ''}#new\n`;
      box.focus();
      box.selectionStart = box.selectionEnd = box.value.length;
      box.dispatchEvent(new Event('input', { bubbles: true }));
    }));
    const compileBox = ov.querySelector('#etCOMPILE');
    const compileNewWarning = ov.querySelector('#editCompileNewWarning');
    const refreshCompileNewWarning = () => {
      compileNewWarning.classList.toggle('hidden', !compileBox.value.split(/[\n\r]+/).some(line => line.trim().toLowerCase() === '#new'));
    };
    compileBox.addEventListener('input', refreshCompileNewWarning);
    refreshCompileNewWarning();

    const fillBtn = ov.querySelector('#btnFillEnvs');
    if (fillBtn) fillBtn.addEventListener('click', () => {
      const sources = ['PROD', 'DDLG'].flatMap(env => {
        return parseEditJclBox(env).map(line => ({
          env,
          name: line.name,
          loadJobTable: line.loadJobTable,
          isNew: line.isNew
        }));
      });
      const tables = [
        ...ov.querySelector('#etTABLE').value.split(/[\n\r]+/).map(x => x.trim().toUpperCase()).filter(Boolean)
      ].filter((name, i, all) => all.findIndex(x => norm(x) === norm(name)) === i);
      if (!sources.length && !tables.length) return toast('Type JCL or table names first.', 'warn');

      const present = new Map(ENVS.map(env => [env, new Set(
        parseEditJclBox(env).map(x => norm(x.name))
      )]));
      const suggestions = [];
      const addSuggestion = suggestion => {
        const key = editSuggestionKey(suggestion.env, suggestion.name);
        if (present.get(suggestion.env).has(norm(suggestion.name)) || editSuggestedNames.has(key) || editDismissedSuggestions.has(key)) return;
        present.get(suggestion.env).add(norm(suggestion.name));
        suggestions.push(suggestion);
      };
      sources.forEach(source => ENVS.forEach(env => {
        if (env === source.env) return;
        const converted = convertJcl(source.name, source.env, env);
        if (!converted) return;
        addSuggestion({
          env,
          name: converted.name,
          label: source.loadJobTable ? `load job · ${source.loadJobTable}` : `from ${source.name}`,
          isNew: source.isNew,
          optional: env === 'DWLG'
        });
      }));
      tables.forEach(table => {
        const prodName = loadJobFromTable(table);
        if (!prodName) return;
        ENVS.forEach(env => {
          const converted = convertJcl(prodName, 'PROD', env);
          if (!converted) return;
          addSuggestion({ env, name: converted.name, label: `load job · ${table}`, isNew: false, optional: env === 'DWLG' });
        });
      });
      if (!suggestions.length) return toast('No new names to suggest.', 'info');

      ENVS.forEach(env => {
        const items = suggestions.filter(x => x.env === env);
        if (!items.length) return;
        items.forEach(x => editSuggestedNames.set(editSuggestionKey(env, x.name), x));
      });
      refreshEditSuggestionBanner();
    });

    const done = () => ov.remove();
    ov.addEventListener('click', async e => {
      if (e.target === ov || e.target.dataset.a === 'cancel') { done(); return; }
      if (e.target.closest('[data-accept-all-edit-jcl-warnings]')) {
        if (compRO) return;
        const items = ENVS.flatMap(env => parseEditJclBox(env).map(item => ({ ...item, type: 'JCL', env })));
        jclEnvironmentWarningGroups(items)
          .filter(warning => !editDismissedNameWarnings.has(warning.key))
          .forEach(warning => {
            const corrected = correctJclNameForEnv(warning.name, warning.env);
            if (corrected && correctEditJclName(warning.env, warning.name, corrected) && showApproveSelected) {
              editAcceptedNameWarnings.set(warning.key, {
                ...warning,
                correctedName: corrected,
                order: editNameWarningOrder.get(warning.key),
                accepted: true
              });
            }
            editDismissedNameWarnings.delete(warning.key);
          });
        refreshEditSuggestionBanner();
        return;
      }
      const acceptEditJclWarningBtn = e.target.closest('[data-accept-edit-jcl-warning]');
      if (acceptEditJclWarningBtn) {
        if (compRO) return;
        const env = acceptEditJclWarningBtn.dataset.warningEnv;
        const name = acceptEditJclWarningBtn.dataset.warningName;
        const corrected = correctJclNameForEnv(name, env);
        if (corrected && correctEditJclName(env, name, corrected)) {
          const key = `${env}|${norm(name)}`;
          editDismissedNameWarnings.delete(key);
          if (showApproveSelected) {
            editAcceptedNameWarnings.set(key, {
              key,
              env,
              name,
              messages: jclEnvironmentWarnings(name, env),
              correctedName: corrected,
              order: editNameWarningOrder.get(key),
              accepted: true
            });
          }
          refreshEditSuggestionBanner();
        }
        return;
      }
      const editNameWarningBtn = e.target.closest('[data-dismiss-edit-name-warning]');
      if (editNameWarningBtn) {
        editDismissedNameWarnings.add(editNameWarningBtn.dataset.warningKey);
        editAcceptedNameWarnings.delete(editNameWarningBtn.dataset.warningKey);
        refreshEditSuggestionBanner();
        return;
      }
      if (e.target.closest('[data-dismiss-edit-warning]')) {
        editSuggestedNames.forEach((_, key) => {
          if (!editApprovedNames.has(key)) editDismissedWarnings.add(key);
        });
        refreshEditSuggestionBanner();
        return;
      }
      const acceptSuggestionBtn = e.target.closest('[data-accept-edit-suggestion]');
      if (acceptSuggestionBtn) {
        if (compRO) return;
        const key = editSuggestionKey(acceptSuggestionBtn.dataset.suggestionEnv, acceptSuggestionBtn.dataset.suggestionName);
        const suggestion = editSuggestedNames.get(key);
        if (suggestion) {
          const alreadyPresent = parseEditJclBox(suggestion.env).some(item => norm(item.name) === norm(suggestion.name));
          if (!alreadyPresent) {
            appendEditJclSuggestions(ov.querySelector(`#etJCL_${suggestion.env}`), [suggestion]);
            editInsertedSuggestions.add(key);
          }
          if (showApproveSelected) {
            editApprovedNames.add(key);
          } else {
            editSuggestedNames.delete(key);
            editApprovedNames.delete(key);
            editInsertedSuggestions.delete(key);
          }
          refreshEditSuggestionBanner();
        }
        return;
      }
      const removeSuggestionBtn = e.target.closest('[data-dismiss-edit-suggestion]');
      if (removeSuggestionBtn) {
        const env = removeSuggestionBtn.dataset.suggestionEnv;
        const name = removeSuggestionBtn.dataset.suggestionName;
        const key = editSuggestionKey(env, name);
        editDismissedSuggestions.add(key);
        editSuggestedNames.delete(key);
        editApprovedNames.delete(key);
        if (editInsertedSuggestions.delete(key)) removeEditJclSuggestion(env, name);
        refreshEditSuggestionBanner();
        return;
      }
      if (e.target.closest('[data-accept-all-edit-suggestions]')) {
        editSuggestedNames.forEach((suggestion, key) => {
          const alreadyPresent = parseEditJclBox(suggestion.env).some(item => norm(item.name) === norm(suggestion.name));
          if (!alreadyPresent) {
            appendEditJclSuggestions(ov.querySelector(`#etJCL_${suggestion.env}`), [suggestion]);
            editInsertedSuggestions.add(key);
          }
          editApprovedNames.add(key);
        });
        if (!showApproveSelected) {
          editSuggestedNames.clear();
          editApprovedNames.clear();
          editInsertedSuggestions.clear();
        }
        refreshEditSuggestionBanner();
        return;
      }
      if (e.target.closest('[data-approve-selected-edit-suggestions]')) {
        editSuggestedNames.forEach((_, key) => {
          if (!editApprovedNames.has(key)) return;
          editSuggestedNames.delete(key);
          editApprovedNames.delete(key);
          editInsertedSuggestions.delete(key);
        });
        editAcceptedNameWarnings.clear();
        refreshEditSuggestionBanner();
        return;
      }
      if (e.target.closest('[data-reject-all-edit-suggestions]')) {
        editSuggestedNames.forEach((suggestion, key) => {
          editDismissedSuggestions.add(key);
          if (editInsertedSuggestions.delete(key)) removeEditJclSuggestion(suggestion.env, suggestion.name);
        });
        editSuggestedNames.clear();
        editApprovedNames.clear();
        refreshEditSuggestionBanner();
        return;
      }
      if (e.target.dataset.a === 'save') {
        const newName = ov.querySelector('#etName').value.trim();
        const newDesc = ov.querySelector('#etDesc').value.trim();
        const newUser = ov.querySelector('#etUser').value.trim();
        const newRemarks = ov.querySelector('#etRemarks').value.trim();
        const newStatus = ov.querySelector('#etStatus').value;
        if (!newName || !newUser) return toast('Task name and owner are required.', 'err');

        if (newStatus !== t.status) {
          const ok = await changeTaskStatus(t.id, newStatus, true);
          if (!ok) return;
        }

        // Sync components if editable
        if (!compRO) {
          const parseTaggedBox = (id, upper = true, allowNew = true) => {
            let isNew = false;
            const seen = new Set(), out = [];
            ov.querySelector(id).value.split(/[\n\r]+/).forEach(raw => {
              const line = raw.trim();
              if (!line) return;
              if (line.toLowerCase() === '#new') { isNew = allowNew; return; }
              const name = upper ? line.toUpperCase() : line;
              const key = name.toLowerCase();
              if (!seen.has(key)) { seen.add(key); out.push({ name, isNew }); }
            });
            return out;
          };
          const desired = [
            ...parseTaggedBox('#etCOBOL').map(x => ({ type: 'COBOL', env: '', ...x })),
            ...parseTaggedBox('#etCOPYBOOK').map(x => ({ type: 'COPYBOOK', env: '', ...x })),
            ...parseTaggedBox('#etTABLE').map(x => ({ type: 'TABLE', env: '', ...x })),
            ...ENVS.flatMap(env => parseEditJclBox(env).map(x => ({ type: 'JCL', env, name: x.name, isNew: x.isNew }))),
            ...parseTaggedBox('#etFILES', false).map(x => ({ type: 'FILES', env: '', ...x })),
            ...parseTaggedBox('#etCOMPILE', true, false).map(x => ({ type: 'COMPILE', env: '', ...x }))
          ];
          const toRemove = comps.filter(c => !desired.some(d => d.type === c.type && d.env === c.env && norm(d.name) === norm(c.name)));
          for (const rm of toRemove) {
            if (rm.notes.trim() || rm.done) {
              const ok = await confirmBox('Remove component?', `${rm.name} has ${rm.notes.trim() ? 'change notes' : 'a tick'}. Remove it and its notes?`, '', 'Yes', 'No', true);
              if (!ok) return;
            }
          }
          try {
            await commit(() => {
              const target = findTask(t.id);
              Object.assign(target, { name: newName, desc: newDesc, user: newUser, remarks: newRemarks, updated: nowStr() });
              if (!findUser(newUser)) state.users.push({ name: newUser, created: nowStr() });
              const rmIds = new Set(toRemove.map(x => x.id));
              state.components = state.components.filter(c => !rmIds.has(c.id));
              const keep = compsOfTask(t.id);
              desired.forEach(d => {
                const existing = keep.find(c => c.type === d.type && c.env === d.env && norm(c.name) === norm(d.name));
                if (existing) {
                  const isNew = Boolean(d.isNew);
                  if (Boolean(existing.isNew) !== isNew) {
                    existing.isNew = isNew;
                    existing.updated = nowStr();
                  }
                } else {
                  state.components.push({ id: nextCompId(), taskId: t.id, type: d.type, env: d.env, name: d.name, isNew: Boolean(d.isNew), done: false, notes: '', added: nowStr(), updated: nowStr() });
                }
              });
            });
            done(); renderAll(); toast(`Task #${t.id} updated.`, 'ok');
          } catch (err) { alertBox('Could not save', err.message); }
        } else {
          try {
            await commit(() => {
              const target = findTask(t.id);
              Object.assign(target, { name: newName, desc: newDesc, user: newUser, remarks: newRemarks, updated: nowStr() });
            });
            done(); renderAll(); toast(`Task #${t.id} updated.`, 'ok');
          } catch (err) { alertBox('Could not save', err.message); }
        }
      }
    });
  }

  async function openDeleteComponentConfirmation(compId) {
    const component = findComp(compId);
    const task = component && findTask(component.taskId);
    if (!component || !task) return;
    const release = relOfTask(task);
    const blocked = release ? relBlockedMsg(release, 'changes') : 'Task release could not be found.';
    if (blocked) return alertBox('Read-only', blocked);

    const details = [
      String(component.notes || '').trim() ? 'its change notes' : '',
      component.done ? 'its completion tick' : ''
    ].filter(Boolean);
    const extra = details.length ? ` This will also remove ${details.join(' and ')}.` : '';
    const label = `${TYPE_LABEL[component.type] || component.type}${component.env ? ` (${component.env})` : ''} ${component.name}`;
    const confirmed = await confirmBox(
      'Delete component?',
      `Delete ${label}?${extra}`,
      '',
      'Delete',
      'Cancel',
      true
    );
    if (!confirmed) return;

    try {
      await commit(() => {
        const current = findComp(compId);
        const currentTask = current && findTask(current.taskId);
        if (!current || !currentTask) throw new Error('This component is no longer available.');
        const currentRelease = relOfTask(currentTask);
        const currentBlock = currentRelease ? relBlockedMsg(currentRelease, 'changes') : 'Task release could not be found.';
        if (currentBlock) throw new Error(currentBlock);
        state.components = state.components.filter(c => norm(c.id) !== norm(compId));
        currentTask.updated = nowStr();
      });
      if (norm(F_compId) === norm(compId)) {
        F_compId = null;
        F_editCompNotes = false;
        location.hash = '';
      }
      renderAll();
      toast(`${label} deleted.`, 'ok');
    } catch (err) {
      alertBox('Could not delete component', err.message);
    }
  }

  /* ================= STATUS & RELEASE ACTIONS ================= */
  async function changeTaskStatus(taskId, newStatus, skipConfirmIfOff = false) {
    const t = findTask(taskId);
    if (!t || t.status === newStatus) return true;
    const rel = relOfTask(t);
    const comps = compsOfTask(t.id);

    if (newStatus === 'In Progress' && (!rel || rel.status !== 'In Progress')) {
      await alertBox('Cannot start task', MSG.startTaskBlocked);
      return false;
    }
    if (newStatus === 'Not Started' && comps.some(c => c.done)) {
      await alertBox('Cannot set Not Started', MSG.notStartedWithTicks);
      return false;
    }
    if (newStatus === 'Completed') {
      const unticked = comps.filter(c => !c.done).length;
      if (unticked > 0) {
        const ok = await confirmBox('Confirm status change', `${unticked} component${unticked === 1 ? '' : 's'} are not ticked. Mark the task Completed anyway?`, '', 'Yes', 'No');
        if (!ok) return false;
      }
    } else if (confirmStatus || !skipConfirmIfOff && confirmStatus) {
      const ok = await confirmBox('Confirm status change', 'This will change the status permanently.', `Do you want to change the status of task #${t.id} to “${newStatus}”?`, 'Yes', 'No');
      if (!ok) return false;
    }

    const prevStatus = t.status;
    try {
      await commit(() => {
        const target = findTask(taskId);
        if (target) { target.status = newStatus; target.updated = nowStr(); }
      });
      renderAll();
      if (!confirmStatus) {
        toastUndo(`Task #${t.id} → ${newStatus}`, async () => {
          await commit(() => { const x = findTask(taskId); if (x) x.status = prevStatus; });
          renderAll();
        });
      } else toast(`Task #${t.id} → ${newStatus}`, 'ok');
      return true;
    } catch (err) {
      alertBox('Could not save', err.message);
      return false;
    }
  }

  async function markReleaseDone(relName) {
    const rel = findRelease(relName);
    if (!rel) return;
    const tasks = state.tasks.filter(t => norm(t.release) === norm(relName));
    let m = 0, k = 0;
    tasks.forEach(t => {
      const u = compsOfTask(t.id).filter(c => !c.done).length;
      if (u > 0) { m += u; k++; }
    });
    const ok = await confirmBox('Complete release?', `${tasks.length} tasks will be marked Completed. ${m} components in ${k} tasks are not ticked; their ticks will not be changed.`, '', 'Yes', 'No');
    if (!ok) return;
    try {
      await commit(() => {
        const r = findRelease(relName);
        if (r) { r.status = 'Completed'; r.completedOn = nowStr(); }
        state.tasks.filter(t => norm(t.release) === norm(relName)).forEach(t => { t.status = 'Completed'; t.updated = nowStr(); });
      });
      renderAll(); toast(`Release "${relName}" marked Completed.`, 'ok');
    } catch (err) { alertBox('Could not save', err.message); }
  }

  // FEATURE: copyTask
  function openCopyTaskDialog(taskId) {
    const src = findTask(taskId);
    if (!src) return;
    const targetRels = state.releases.filter(r => r.status !== 'Completed');
    if (!targetRels.length) return alertBox('No open releases', 'Reopen or create a release before copying a task.');

    const ov = modal(`
      <h3>${COPY_ICON}Copy Task #${esc(src.id)}</h3>
      <label for="cpId">New Task Number *</label>
      <input id="cpId" type="text" placeholder="e.g. ${esc(src.id)}A">
      <label for="cpRel">Target Release</label>
      <select id="cpRel">${targetRels.map(r => `<option value="${esc(r.name)}" ${norm(r.name) === norm(src.release) ? 'selected' : ''}>${esc(r.name)} (${r.status})</option>`).join('')}</select>
      <label for="cpName">New Task Name</label>
      <input id="cpName" type="text" value="${esc(src.name)} (copy)">
      <div id="cpWarn" class="hint err hidden">Upcoming release can only have tasks, not changes.</div>
      <div class="copy-opts" id="cpOpts">
        <label><input type="checkbox" data-co="desc" checked> Description</label>
        <label><input type="checkbox" data-co="COBOL" checked> COBOL</label>
        <label><input type="checkbox" data-co="COPYBOOK" checked> Copybook</label>
        <label><input type="checkbox" data-co="TABLE" checked> Table</label>
        <label><input type="checkbox" data-co="DWLG" checked> JCL – DWLG</label>
        <label><input type="checkbox" data-co="DDLG" checked> JCL – DDLG</label>
        <label><input type="checkbox" data-co="DILG" checked> JCL – DILG</label>
        <label><input type="checkbox" data-co="PROD" checked> JCL – PROD</label>
        <label><input type="checkbox" data-co="FILES" checked> Files</label>
        <label><input type="checkbox" data-co="COMPILE" checked> Compile</label>
        <label><input type="checkbox" data-co="analysis" checked> Analysis</label>
        <label><input type="checkbox" data-co="notes" checked> Change notes</label>
        <label><input type="checkbox" data-co="imgs" checked> Screenshots</label>
        <label><input type="checkbox" data-co="ticks"> Tick marks</label>
      </div>
      <div class="dact">
        ${renderButton({ className: 'btn ghost', text: 'Cancel', attrs: { 'data-a': 'cancel' } })}
        ${renderButton({ text: 'Copy task', attrs: { 'data-a': 'save' } })}
      </div>
    `);
    const relSel = ov.querySelector('#cpRel');
    const syncOpts = () => {
      const r = findRelease(relSel.value);
      const dis = !r || r.status !== 'In Progress';
      ov.querySelector('#cpWarn').classList.toggle('hidden', !dis);
      ov.querySelectorAll('[data-co]').forEach(cb => {
        if (!['desc', 'analysis'].includes(cb.dataset.co)) cb.disabled = dis;
      });
    };
    relSel.addEventListener('change', syncOpts);
    syncOpts();

    ov.addEventListener('click', async e => {
      if (e.target === ov || e.target.dataset.a === 'cancel') { ov.remove(); return; }
      if (e.target.dataset.a === 'save') {
        const newId = ov.querySelector('#cpId').value.trim();
        const tRel = relSel.value;
        const newName = ov.querySelector('#cpName').value.trim();
        if (!newId) return toast('Enter a new task number.', 'err');
        if (findTask(newId)) return alertBox('Duplicate task', `Task ${newId} already exists.`);
        const checked = k => { const el = ov.querySelector(`[data-co="${k}"]`); return el && !el.disabled && el.checked; };
        const copyNotes = checked('notes'), copyImgs = checked('imgs'), copyTicks = checked('ticks');

        try {
          const imgMap = new Map();
          if (copyImgs) {
            const srcImgs = state.images.filter(i => norm(i.taskId) === norm(src.id) && !i.deleted);
            for (const si of srcImgs) {
              try {
                let blob;
                if (storageMode === 'server') {
                  const resp = await fetch(`/api/images/${encodeURIComponent(si.fileName)}`);
                  if (!resp.ok) continue;
                  blob = await resp.blob();
                } else blob = (await kvGet(`screenshot:${si.id}`)) || bundledScreenshotBlob(si.id, si.fileName);
                if (!blob) continue;
                const saved = await saveImagePng(newId, blob);
                imgMap.set(si.id, { saved, where: si.where });
              } catch {}
            }
          }
          const rewriteTags = txt => txt.replace(/\[img:([A-Za-z0-9_-]+)\]/g, (m, id) => imgMap.has(id) ? `[img:${imgMap.get(id).saved.imageId}]` : m);

          await commit(() => {
            state.tasks.push({
              release: tRel, id: newId, user: isEveryone() ? src.user : curUser,
              name: newName || `${src.name} (copy)`,
              desc: checked('desc') ? src.desc : '',
              analysis: checked('analysis') ? rewriteTags(src.analysis) : '',
              remarks: src.remarks, status: 'Not Started', updated: nowStr()
            });
            compsOfTask(src.id).forEach(c => {
              const inc = c.type === 'JCL' ? checked(c.env) : checked(c.type);
              if (!inc) return;
              state.components.push({
                id: nextCompId(), taskId: newId, type: c.type, env: c.env, name: c.name,
                isNew: Boolean(c.isNew),
                done: copyTicks ? c.done : false,
                notes: copyNotes ? rewriteTags(c.notes) : '',
                added: nowStr(), updated: nowStr()
              });
            });
            imgMap.forEach(({ saved, where }) => {
              state.images.push({ id: saved.imageId, taskId: newId, where, fileName: saved.fileName, addedBy: isEveryone() ? 'Unknown' : curUser, addedOn: nowStr(), deleted: false });
            });
          });
          F_rel = tRel; F_sel = newId; F_compId = null;
          ov.remove(); renderAll(); toast(`Copied to task #${newId}.`, 'ok');
        } catch (err) { alertBox('Copy failed', err.message); }
      }
    });
  }
  // /FEATURE: copyTask

  function taskExportPlainNotes(text) {
    return String(text || '').replace(/\[img:([A-Za-z0-9_-]+)\]/g, '[Screenshot $1]');
  }

  function taskExportComponentGroups(comps) {
    const groups = [];
    const addGroup = (title, items) => { if (items.length) groups.push({ title, items }); };
    COMP_TYPES.forEach(type => {
      if (type === 'JCL') {
        ENVS.forEach(env => {
          const envItems = comps.filter(c => c.type === type && c.env === env);
          addGroup(`JCL – ${env}`, envItems.filter(c => !c.isNew));
          addGroup(`${componentNewLabel(type)} – ${env}`, envItems.filter(c => c.isNew));
        });
        return;
      }
      const items = comps.filter(c => c.type === type);
      addGroup(TYPE_LABEL[type], items.filter(c => !c.isNew));
      addGroup(componentNewLabel(type), items.filter(c => c.isNew));
    });
    return groups;
  }

  function buildTaskExport(t, selected) {
    const comps = compsOfTask(t.id);
    const progress = taskProgress(t);
    const sections = [];

    if (selected.details) {
      const description = String(t.desc || '').trim();
      const remarks = String(t.remarks || '').trim();
      const lines = [
        `Task #${t.id} – ${t.name || '(no name)'}`,
        `Release: ${t.release} | Owner: ${t.user || 'Unassigned'} | Status: ${t.status}`,
        `Progress: ${progress.total ? `${progress.done}/${progress.total} (${progress.pct}%)` : 'No components'}`,
        ...(description ? [`Description: ${description}`] : []),
        ...(remarks ? [`Remarks: ${remarks}`] : [])
      ];
      sections.push({
        html: `<section class="task-export-section">
          <h1>Task #${esc(t.id)} – ${esc(t.name || '(no name)')}</h1>
          <p class="task-export-meta"><b>Release:</b> ${esc(t.release)} · <b>Owner:</b> ${esc(t.user || 'Unassigned')} · <b>Status:</b> ${esc(t.status)} · <b>Updated:</b> ${esc(t.updated || '—')}</p>
          <p class="task-export-meta"><b>Progress:</b> ${progress.total ? `${progress.done}/${progress.total} (${progress.pct}%)` : 'No components'}</p>
          ${description ? `<p><b>Description</b><br>${esc(description)}</p>` : ''}
          ${remarks ? `<p><b>Remarks</b><br>${esc(remarks)}</p>` : ''}
        </section>`,
        text: lines.join('\n')
      });
    }

    if (selected.components) {
      const componentGroups = taskExportComponentGroups(comps);
      const componentLines = componentGroups.flatMap(group => [group.title, ...group.items.map(c => `${c.done ? '☑' : '☐'} ${c.name}`)]);
      sections.push({
        html: `<section class="task-export-section">
          <h2>Components</h2>
          ${componentGroups.length
            ? componentGroups.map(group => `<div class="task-export-component-group"><h3>${esc(group.title)}</h3><ul class="task-export-components">${group.items.map(c => `<li><span class="task-export-check">${c.done ? '☑' : '☐'}</span><span>${esc(c.name)}</span></li>`).join('')}</ul></div>`).join('')
            : '<p class="none">No components.</p>'}
        </section>`,
        text: ['Components', ...(componentLines.length ? componentLines : ['No components.'])].join('\n')
      });
    }

    if (selected.analysis && isOwnerOfTask(t)) {
      const analysis = String(t.analysis || '').trim();
      sections.push({
        html: `<section class="task-export-section"><h2>Analysis</h2>${analysis ? `<div class="task-export-rich">${renderRichNotesHtml(t.analysis)}</div>` : '<p class="none">No analysis notes.</p>'}</section>`,
        text: `Analysis\n${analysis ? taskExportPlainNotes(t.analysis) : 'No analysis notes.'}`
      });
    }

    if (selected.changes) {
      const changed = comps.filter(c => String(c.notes || '').trim());
      sections.push({
        html: `<section class="task-export-section">
          <h2>All changes</h2>
          ${changed.length
            ? changed.map(c => `<div class="task-export-change"><h3>${esc(componentExportTitle(c))} → ${esc(c.name)}</h3><div class="task-export-rich">${renderRichNotesHtml(c.notes)}</div></div>`).join('')
            : '<p class="none">No change notes recorded.</p>'}
        </section>`,
        text: `All changes\n${changed.length
          ? changed.map(c => `${componentExportTitle(c)} → ${c.name}\n${taskExportPlainNotes(c.notes)}`).join('\n\n')
          : 'No change notes recorded.'}`
      });
    }

    return {
      html: sections.map(section => section.html).join(''),
      text: sections.map(section => section.text).join('\n\n')
    };
  }

  async function taskExportHtmlWithImages(html) {
    const holder = document.createElement('div');
    holder.innerHTML = html;
    const unavailable = holder.querySelector('.img-missing');
    if (unavailable) throw new Error(unavailable.textContent || 'A screenshot is unavailable.');
    for (const img of holder.querySelectorAll('img[data-img-id]')) {
      const id = img.dataset.imgId;
      const rec = state.images.find(x => norm(x.id) === norm(id));
      if (!rec) throw new Error(`Screenshot ${id} is not registered.`);
      let blob;
      if (storageMode === 'server') {
        const res = await fetch(`/api/images/${encodeURIComponent(rec.fileName)}`);
        if (!res.ok) throw new Error(`Could not load screenshot ${id} (HTTP ${res.status}).`);
        blob = await res.blob();
      } else {
        blob = (await kvGet(`screenshot:${id}`)) || bundledScreenshotBlob(id, rec.fileName);
        if (!blob) throw new Error(`Screenshot ${id} is not stored in this browser.`);
      }
      const dataUri = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => typeof reader.result === 'string' ? resolve(reader.result) : reject(new Error(`Could not encode screenshot ${id}.`));
        reader.onerror = () => reject(reader.error || new Error(`Could not read screenshot ${id}.`));
        reader.readAsDataURL(blob);
      });
      img.src = dataUri;
      img.removeAttribute('class');
      img.removeAttribute('data-img-id');
      img.removeAttribute('loading');
    }
    return holder.innerHTML;
  }

  function copyRichHtml(html) {
    const holder = document.createElement('div');
    holder.className = 'copy-helper';
    holder.contentEditable = 'true';
    holder.innerHTML = html;
    document.body.appendChild(holder);
    const selection = window.getSelection();
    const previousRanges = selection ? [...Array(selection.rangeCount)].map((_, i) => selection.getRangeAt(i).cloneRange()) : [];
    let copied = false;
    try {
      if (!selection) return false;
      holder.focus();
      const range = document.createRange();
      range.selectNodeContents(holder);
      selection.removeAllRanges();
      selection.addRange(range);
      copied = document.execCommand('copy');
    } finally {
      selection?.removeAllRanges();
      previousRanges.forEach(range => selection?.addRange(range));
      holder.remove();
    }
    return copied;
  }

  async function copyTaskExport(preview, destination) {
    const selected = Object.fromEntries([...preview.querySelectorAll('[data-export-section]')].map(input => [input.dataset.exportSection, input.checked]));
    const t = findTask(preview.dataset.taskId);
    if (!t) throw new Error('The task is no longer available.');
    const content = buildTaskExport(t, selected);
    if (!content.html) return toast('Select at least one section to export.', 'warn');
    const htmlBlob = taskExportHtmlWithImages(content.html).then(html => new Blob([html], { type: 'text/html' }));
    try {
      const item = new ClipboardItem({
        'text/html': htmlBlob,
        'text/plain': new Blob([content.text], { type: 'text/plain' })
      });
      await navigator.clipboard.write([item]);
    } catch (err) {
      if (content.html.includes('data-img-id=')) {
        const html = await htmlBlob;
        if (copyRichHtml(await html.text())) {
          toast(destination === 'onenote' ? 'Copied. Paste it into OneNote.' : 'Task details copied.', 'ok');
          return;
        }
        throw new Error(`Could not copy the selected screenshots: ${err.message}`);
      }
      if (!await copyText(content.text)) throw new Error(`Copy failed: ${err.message}`);
    }
    toast(destination === 'onenote' ? 'Copied. Paste it into OneNote.' : 'Task details copied.', 'ok');
  }

  function openTaskExportPreview(taskId) {
    const t = findTask(taskId);
    if (!t) return;
    const analysisAllowed = isOwnerOfTask(t);
    const ov = modal(`<div class="task-export-preview" data-task-id="${esc(t.id)}">
      <header class="task-export-toolbar">
        <div><h2>Export task #${esc(t.id)}</h2><p>${esc(t.name || '(no name)')}</p></div>
        <div class="task-export-actions">
          ${renderButton({ className: 'btn ghost sm', icon: COPY_ICON, text: 'Copy', attrs: { 'data-export-copy': true } })}
          <button type="button" class="btn sm" data-export-pdf>Save as PDF</button>
          ${renderButton({ className: 'btn ghost sm', icon: EXPORT_ICON, text: 'Export to OneNote', attrs: { 'data-export-onenote': true } })}
          <button type="button" class="btn ghost sm task-export-fullscreen" data-export-fullscreen title="Full screen" aria-label="Full screen">${FULLSCREEN_ICON}</button>
          <button type="button" class="btn ghost sm" data-export-close>Close</button>
        </div>
      </header>
      <div class="task-export-body">
        <aside class="task-export-options">
          <h3>Include in export</h3>
          <label><input type="checkbox" data-export-section="details" checked><span>Task details &amp; name</span></label>
          <label><input type="checkbox" data-export-section="components" checked><span>Components</span></label>
          <label class="${analysisAllowed ? '' : 'disabled'}"><input type="checkbox" data-export-section="analysis" ${analysisAllowed ? 'checked' : 'disabled'}><span>Analysis${analysisAllowed ? '' : ' (task owner only)'}</span></label>
          <label><input type="checkbox" data-export-section="changes" checked><span>All changes</span></label>
        </aside>
        <article class="task-export-content" aria-live="polite"></article>
      </div>
    </div>`, true);
    ov.classList.add('task-export-overlay');
    const preview = ov.querySelector('.task-export-preview');
    const contentEl = preview.querySelector('.task-export-content');
    const fullScreenBtn = preview.querySelector('[data-export-fullscreen]');
    const updateContent = () => {
      const selected = Object.fromEntries([...preview.querySelectorAll('[data-export-section]')].map(input => [input.dataset.exportSection, input.checked]));
      const content = buildTaskExport(t, selected);
      contentEl.innerHTML = content.html || '<p class="none">Select at least one section to preview.</p>';
    };
    const updateFullscreenButton = () => {
      const active = document.fullscreenElement === preview;
      const label = active ? 'Exit full screen' : 'Full screen';
      fullScreenBtn.setAttribute('aria-label', label);
      fullScreenBtn.title = label;
      fullScreenBtn.innerHTML = active ? EXIT_FULLSCREEN_ICON : FULLSCREEN_ICON;
    };
    const close = async () => {
      document.removeEventListener('keydown', onKeyDown);
      document.removeEventListener('fullscreenchange', updateFullscreenButton);
      if (document.fullscreenElement === preview) {
        try { await document.exitFullscreen(); }
        catch (err) { toast(`Could not exit full screen: ${err.message}`, 'err'); }
      }
      ov.remove();
    };
    const onKeyDown = e => {
      if (e.key !== 'Escape') return;
      if (document.fullscreenElement === preview) {
        document.exitFullscreen().catch(err => toast(`Could not exit full screen: ${err.message}`, 'err'));
      } else {
        close();
      }
    };

    preview.querySelectorAll('[data-export-section]').forEach(input => input.addEventListener('change', updateContent));
    preview.addEventListener('error', e => {
      const img = e.target;
      if (!(img instanceof HTMLImageElement) || !img.matches('img[data-img-id]')) return;
      const missing = document.createElement('span');
      missing.className = 'img-missing';
      missing.textContent = `Screenshot ${img.dataset.imgId} could not be loaded.`;
      img.replaceWith(missing);
    }, true);
    preview.querySelector('[data-export-copy]').addEventListener('click', async () => {
      try { await copyTaskExport(preview, 'copy'); }
      catch (err) { toast(`Export copy failed: ${err.message}`, 'err'); }
    });
    preview.querySelector('[data-export-onenote]').addEventListener('click', async () => {
      try { await copyTaskExport(preview, 'onenote'); }
      catch (err) { toast(`OneNote copy failed: ${err.message}`, 'err'); }
    });
    preview.querySelector('[data-export-pdf]').addEventListener('click', async () => {
      const printArea = $('#printArea');
      printArea.innerHTML = `<div class="task-export-document">${contentEl.innerHTML}</div>`;
      const images = [...printArea.querySelectorAll('img')];
      images.forEach(img => { img.loading = 'eager'; });
      try {
        await Promise.all(images.map(img => new Promise((resolve, reject) => {
          if (img.complete) return img.naturalWidth ? resolve() : reject(new Error(`Screenshot ${img.alt || ''} failed to load.`));
          img.addEventListener('load', resolve, { once: true });
          img.addEventListener('error', () => reject(new Error(`Screenshot ${img.alt || ''} failed to load.`)), { once: true });
        })));
        window.print();
      } catch (err) {
        toast(`Could not prepare PDF: ${err.message}`, 'err');
      }
    });
    fullScreenBtn.addEventListener('click', async () => {
      try {
        if (document.fullscreenElement === preview) await document.exitFullscreen();
        else if (typeof preview.requestFullscreen === 'function') await preview.requestFullscreen();
        else throw new Error('Full screen is not supported by this browser.');
      } catch (err) {
        toast(`Could not change full screen: ${err.message}`, 'err');
      }
    });
    preview.querySelector('[data-export-close]').addEventListener('click', close);
    ov.addEventListener('click', e => { if (e.target === ov) close(); });
    document.addEventListener('keydown', onKeyDown);
    document.addEventListener('fullscreenchange', updateFullscreenButton);
    updateContent();
    updateFullscreenButton();
  }

  /* ================= REPORT TAB (VIEW-AWARE: LIST / BOARD / TABLE) ================= */
  function renderReportTab() {
    const rSel = $('#rptRelSel'), aSel = $('#rptAssignedSel'), tSel = $('#rptTaskSel');
    const subEl = document.querySelector('#tab-report .sub');
    const prevR = rSel.value || (F_rel && F_rel !== '__all' ? F_rel : '__open');
    const prevA = aSel.value || '';
    const openRels = state.releases.filter(r => r.status !== 'Completed');
    rSel.innerHTML = [
      `<option value="__open">All open releases</option>`,
      ...state.releases.map(r => `<option value="${esc(r.name)}">${esc(r.name)} (${esc(r.status)})</option>`)
    ].join('');
    rSel.value = [...rSel.options].some(o => o.value === prevR) ? prevR : (openRels[0]?.name || '__open');

    const assignees = [...new Set([
      ...state.users.map(u => u.name),
      ...state.tasks.map(t => String(t.user || '').trim()).filter(Boolean)
    ])].sort(natural);
    aSel.innerHTML = [
      '<option value="">All assignees</option>',
      ...assignees.map(name => `<option value="${esc(name)}">${esc(name)}</option>`)
    ].join('');
    aSel.value = [...aSel.options].some(o => o.value === prevA) ? prevA : '';

    const chosenRel = rSel.value;
    const relTasks = state.tasks.filter(t => {
      if (chosenRel === '__open') {
        const r = relOfTask(t);
        return r && r.status !== 'Completed';
      }
      return norm(t.release) === norm(chosenRel);
    }).sort((a, b) => natural(a.id, b.id));
    const assignedTasks = relTasks.filter(t => !aSel.value || norm(t.user) === norm(aSel.value));

    const prevT = tSel.value || '__all';
    tSel.innerHTML = [`<option value="__all">All tasks</option>`, ...assignedTasks.map(t => `<option value="${esc(t.id)}">#${esc(t.id)} – ${esc(t.name)}</option>`)].join('');
    tSel.value = [...tSel.options].some(o => o.value === prevT) ? prevT : '__all';

    const scopedTasks = tSel.value === '__all'
      ? assignedTasks
      : assignedTasks.filter(t => norm(t.id) === norm(tSel.value));
    const out = $('#reportOutput');

    if (view === 'board' && FEATURES.boardView) {
      if (subEl) subEl.textContent = 'Board view report showing the tasks visible on screen grouped by status column.';
      out.className = 'rpt-out rpt-out-full';
      const lines = [];
      const colsHtml = TASK_STATUSES.map(s => {
        const cs = scopedTasks.filter(t => t.status === s);
        lines.push(`${s} (${cs.length}):`);
        if (cs.length) cs.forEach(t => {
          const p = taskProgress(t);
          lines.push(`  - #${t.id} ${t.name || t.desc || '(no name)'} | ${t.user || '—'} | ${p.total ? `${p.pct}%` : 'No components'}`);
        });
        else lines.push('  (none)');
        lines.push('');
        return `<div class="rpt-board-col">
          <div class="rpt-board-col-head"><b>${esc(s)}</b><span>${cs.length}</span></div>
          ${cs.length
            ? `<ul class="rpt-board-list">${cs.map(t => {
                const p = taskProgress(t);
                return `<li><div><b>#${esc(t.id)}</b> ${esc(t.name || t.desc || '(no name)')}</div><div class="rpt-board-meta">${esc(t.user || '—')} · ${p.total ? `${p.pct}% (${p.done}/${p.total})` : 'No components'}</div></li>`;
              }).join('')}</ul>`
            : `<div class="none padded">No tasks</div>`}
        </div>`;
      }).join('');
      out.dataset.copyAll = lines.join('\n').trim();
      out.innerHTML = `<div class="rpt-board-grid">${colsHtml}</div>`;
      return;
    }

    if (view === 'table' && FEATURES.tableView) {
      if (subEl) subEl.textContent = 'Table view report showing the exact rows and JCL environment status visible on screen.';
      out.className = 'rpt-out rpt-out-full';
      if (!scopedTasks.length) { out.innerHTML = `<div class="none">No tasks for this selection.</div>`; out.dataset.copyAll = ''; return; }
      const envCellTxt = (t, env) => {
        const cs = compsOfTask(t.id).filter(c => c.type === 'JCL' && c.env === env);
        if (!cs.length) return '–';
        const dn = cs.filter(c => c.done).length;
        return dn === cs.length ? '✓' : `${dn}/${cs.length}`;
      };
      const lines = scopedTasks.map(t => {
        const p = taskProgress(t);
        return `#${t.id} | ${t.name || ''} | ${t.user || '—'} | ${t.status} | ${p.total ? `${p.pct}%` : 'No components'} | ${ENVS.map(e => `${e}:${envCellTxt(t, e)}`).join(' ')}`;
      });
      out.dataset.copyAll = lines.join('\n');
      out.innerHTML = `<div class="twrap"><table class="rpt-full-tbl"><thead><tr>
        <th>TASK</th><th>NAME</th><th>OWNER</th><th>STATUS</th><th>PROGRESS</th>${ENVS.map(e => `<th class="ec">${e}</th>`).join('')}
      </tr></thead><tbody>
        ${scopedTasks.map(t => {
          const p = taskProgress(t);
          return `<tr>
            <td class="tid">#${esc(t.id)}</td>
            <td>${esc(t.name || t.desc || '')}</td>
            <td>${esc(t.user || '—')}</td>
            <td><span class="badge ${STATUS_BADGE.get(t.status)}">${esc(t.status)}</span></td>
            <td>${p.total ? `${p.pct}% (${p.done}/${p.total})` : 'No components'}</td>
            ${ENVS.map(e => `<td class="ec">${envCellTxt(t, e)}</td>`).join('')}
          </tr>`;
        }).join('')}
      </tbody></table></div>`;
      return;
    }

    if (subEl) subEl.textContent = 'Copy-ready list of unique component names only — no release number, no task numbers, no change notes.';
    out.className = 'rpt-out';
    const targetIds = new Set(scopedTasks.map(t => norm(t.id)));
    const targetComps = state.components.filter(c => targetIds.has(norm(c.taskId)));

    const typeGroups = (key, title, type) => [
      { key, title, list: targetComps.filter(c => c.type === type && !c.isNew) },
      { key: `${key}_NEW`, title: componentNewLabel(type), list: targetComps.filter(c => c.type === type && c.isNew) }
    ];
    const groups = [
      ...typeGroups('COBOL', 'COBOL', 'COBOL'),
      ...typeGroups('COPYBOOK', 'COPYBOOK', 'COPYBOOK'),
      ...ENVS.flatMap(env => [
        { key: `JCL_${env}`, title: `JCL – ${env}`, list: targetComps.filter(c => c.type === 'JCL' && c.env === env && !c.isNew) },
        { key: `JCL_NEW_${env}`, title: `${componentNewLabel('JCL')} – ${env}`, list: targetComps.filter(c => c.type === 'JCL' && c.env === env && c.isNew) }
      ]),
      ...typeGroups('TABLE', 'TABLE', 'TABLE'),
      ...typeGroups('FILES', 'FILES', 'FILES'),
      ...typeGroups('COMPILE', 'COMPILE', 'COMPILE')
    ].map(g => ({ ...g, names: [...new Set(g.list.map(c => c.name))].sort(natural) })).filter(g => g.names.length);

    if (!groups.length) { out.innerHTML = `<div class="none">No components for this selection.</div>`; out.dataset.copyAll = ''; return; }
    out.dataset.copyAll = groups.map(g => `${g.title}\n${g.names.join('\n')}`).join('\n\n');
    out.innerHTML = groups.map(g => `<div class="rpt-group">
      <div class="rpt-group-head"><span>${esc(g.title)}</span>${renderButton({ className: 'btn ghost sm', text: 'Copy', attrs: { 'data-copy-names': g.names.join('\n') } })}</div>
      <pre class="rpt-group-body">${esc(g.names.join('\n'))}</pre>
    </div>`).join('');
  }

  /* ================= FEATURE: globalFind ================= */
  function renderGlobalFind() {
    if (!FEATURES.globalFind) return;
    const q = $('#globalFindInput').value.trim().toLowerCase();
    const drop = $('#globalFindResults');
    if (!q) { drop.classList.add('hidden'); return; }
    const taskHits = state.tasks.filter(t => `${t.id} ${t.name}`.toLowerCase().includes(q)).slice(0, 12);
    const compHits = state.components.filter(c => `${c.name} ${c.notes}`.toLowerCase().includes(q)).slice(0, 20);
    if (!taskHits.length && !compHits.length) {
      drop.innerHTML = `<div class="gf-empty">No matches across all releases.</div>`;
      drop.classList.remove('hidden'); return;
    }
    let h = '';
    if (taskHits.length) {
      h += `<div class="gf-grp">Tasks</div>`;
      h += taskHits.map(t => `<button type="button" class="gf-item" data-gf-task="${esc(t.id)}">
        <div class="gf-top"><b>#${esc(t.id)} ${esc(t.name)}</b><span class="tag">${esc(t.release)}</span><span class="tag">${esc(t.user)}</span><span class="badge ${STATUS_BADGE.get(t.status)}">${esc(t.status)}</span></div>
      </button>`).join('');
    }
    if (compHits.length) {
      h += `<div class="gf-grp">Components</div>`;
      h += compHits.map(c => {
        const t = findTask(c.taskId);
        const idx = c.notes.toLowerCase().indexOf(q);
        const snip = idx >= 0 ? c.notes.slice(Math.max(0, idx - 25), idx + q.length + 35).replace(/\n/g, ' ') : '';
        return `<button type="button" class="gf-item" data-gf-comp="${esc(c.id)}" data-gf-tid="${esc(c.taskId)}">
          <div class="gf-top"><b>${esc(c.type)}${c.env ? ` · ${esc(c.env)}` : ''} ${esc(c.name)}</b>${t ? `<span class="tag">#${esc(t.id)} · ${esc(t.release)}</span>` : ''}</div>
          ${snip ? `<div class="gf-sub">…${esc(snip)}…</div>` : ''}
        </button>`;
      }).join('');
    }
    drop.innerHTML = h;
    drop.classList.remove('hidden');
  }
  /* /FEATURE: globalFind */

  /* ================= SETTINGS & STATUS MENU ================= */
  function openSettings() {
    const ov = modal(`
      <h3>⚙ Settings</h3>
      ${checkboxOption('stConfirm', 'Ask for confirmation before changing task status', confirmStatus)}
      ${FEATURES.oneNoteExport ? checkboxOption('stOneNote', 'Show task export button on task page', showTaskExport) : ''}
      ${checkboxOption('stShowWarnings', 'Show warning', showWarnings)}
      ${checkboxOption('stShowAcceptWarningChanges', 'Show accept warning changes', showAcceptWarningChanges)}
      ${checkboxOption('stShowSuggestions', 'Show suggestions', showSuggestions)}
      ${checkboxOption('stApproveSelected', 'Show Approve selected in Edit Task', showApproveSelected)}
      <div class="dact">${renderButton({ text: 'Done', attrs: { 'data-a': 'close' } })}</div>
    `);
    bindLocalToggle(ov.querySelector('#stConfirm'), LS_CONFIRM, value => { confirmStatus = value; });
    const onEl = ov.querySelector('#stOneNote');
    if (onEl) bindLocalToggle(onEl, LS_ONENOTE, value => { showTaskExport = value; renderMain(); });
    bindLocalToggle(ov.querySelector('#stShowWarnings'), LS_SHOW_WARNINGS, value => { showWarnings = value; });
    bindLocalToggle(ov.querySelector('#stShowAcceptWarningChanges'), LS_SHOW_ACCEPT_WARNING_CHANGES, value => { showAcceptWarningChanges = value; });
    bindLocalToggle(ov.querySelector('#stShowSuggestions'), LS_SHOW_SUGGESTIONS, value => { showSuggestions = value; });
    bindLocalToggle(ov.querySelector('#stApproveSelected'), LS_APPROVE_SELECTED, value => { showApproveSelected = value; });
    ov.addEventListener('click', e => { if (e.target === ov || e.target.dataset.a === 'close') ov.remove(); });
  }

  function closeStatusMenu() { const m = $('#statusMenu'); if (m) m.remove(); }
  function openStatusMenu(btn) {
    closeStatusMenu();
    const tid = btn.dataset.tid, t = findTask(tid);
    if (!t) return;
    const m = document.createElement('div');
    m.id = 'statusMenu';
    m.innerHTML = TASK_STATUSES.map(s => `<button type="button" data-s="${esc(s)}" class="${t.status === s ? 'cur' : ''}"><span class="sdot ${STATUS_BADGE.get(s)}"></span>${esc(s)}</button>`).join('');
    document.body.appendChild(m);
    const r = btn.getBoundingClientRect();
    m.style.top = Math.min(window.innerHeight - 200, r.bottom + 4) + 'px';
    m.style.left = Math.min(window.innerWidth - 200, r.left) + 'px';
    m.addEventListener('click', async e => {
      const b = e.target.closest('[data-s]');
      if (!b) return;
      closeStatusMenu();
      await changeTaskStatus(tid, b.dataset.s);
    });
  }

  /* ================= HASH ROUTING ================= */
  function syncFromHash() {
    const m = /^#\/task\/([^/]+)\/comp\/([^/]+)$/.exec(location.hash);
    if (m) {
      const t = findTask(decodeURIComponent(m[1]));
      const c = findComp(decodeURIComponent(m[2]));
      if (t && c) { F_rel = t.release; F_sel = t.id; F_compId = c.id; drawerOpen = true; renderAll(); }
    } else if (F_compId) {
      F_compId = null;
      renderMain();
    }
  }

  /* ================= EVENT BINDING ================= */
  function bindEvents() {
    document.addEventListener('fullscreenchange', updateTaskFullscreenButton);
    $('#btnTheme').addEventListener('click', () => applyTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark'));
    $('#btnSettings').addEventListener('click', openSettings);
    $('#btnOpen').addEventListener('click', openExistingExcel);
    $('#btnNew').addEventListener('click', createNewExcel);
    $('#btnReconnect').addEventListener('click', reconnectExcel);
    $('#btnSwitch').addEventListener('click', showGate);
    $('#btnExportHeader').addEventListener('click', () => {
      triggerBlobDownload(new Blob([buildXlsxArray()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), currentFileName);
      dirtyCount = 0; updateSaveChip();
    });
    $('#fileFallback').addEventListener('change', async e => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      try {
        const imported = readWorkbookBuffer(new Uint8Array(await f.arrayBuffer()));
        const saved = await kvGet('workbookState');
        const source = await kvGet('workbookSource');
        const sameWorkbook = source && source.name === f.name &&
          source.size === f.size && source.lastModified === f.lastModified;
        const hasSavedData = saved && saved.meta?.schema === SCHEMA_VERSION &&
          (saved.releases?.length || saved.tasks?.length || saved.users?.length);
        let useSaved = Boolean(sameWorkbook && hasSavedData);
        if (!source && hasSavedData) {
          useSaved = await confirmBox(
            'Restore browser changes?',
            'This browser has saved Release Tracker data from an earlier session.',
            'Use it to keep your previous changes, or import the selected workbook instead.',
            'Use saved browser data',
            'Import selected workbook'
          );
        }
        state = useSaved ? saved : imported;
        state.comments ||= [];
        await kvSet('workbookState', state);
        await kvSet('workbookName', f.name);
        await kvSet('workbookSource', { name: f.name, size: f.size, lastModified: f.lastModified });
        await enterApp(f.name);
      } catch (err) {
        if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
        else toast(err.message, 'err');
      }
      e.target.value = '';
    });

    $('#tabs').addEventListener('click', e => {
      const b = e.target.closest('[data-tab]');
      if (b) showTab(b.dataset.tab);
    });
    $('#userSelect').addEventListener('change', async e => {
      if (e.target.value === '__add') { await askWho(); renderAll(); return; }
      curUser = e.target.value; lsSet(LS_USER, curUser); F_sel = null; F_compId = null; renderAll();
    });

    $('#btnQuickAddRel').addEventListener('click', openNewReleaseDialog);
    $('#fReleaseSel').addEventListener('change', e => {
      if (e.target.value === '__new_rel') { e.target.value = F_rel || '__all'; openNewReleaseDialog(); return; }
      F_rel = e.target.value; F_sel = null; F_compId = null; drawerOpen = false; renderAll();
    });
    $('#search').addEventListener('input', renderSidebar);
    $('#fStatusSel').addEventListener('change', e => { F_status = e.target.value; renderMain(); });
    $('#fAssignedSel').addEventListener('change', e => {
      F_assignee = e.target.value;
      if (F_rel && F_rel !== '__all' && !visibleReleases().some(r => norm(r.name) === norm(F_rel))) F_rel = '__all';
      F_sel = null; F_compId = null; drawerOpen = false;
      renderAll();
    });
    $('#btnRefresh').addEventListener('click', async () => {
      try { await loadFromDisk(); renderAll(); toast('Reloaded from Excel.', 'ok'); }
      catch (err) { toast(err.message, 'err'); }
    });
    document.querySelectorAll('#viewSeg button').forEach(b => b.addEventListener('click', () => {
      view = b.dataset.view; lsSet(LS_VIEW, view); drawerOpen = false; renderMain();
    }));
    $('#scrim').addEventListener('click', () => { drawerOpen = false; renderMain(); });

    // Report tab
    $('#rptRelSel').addEventListener('change', renderReportTab);
    $('#rptAssignedSel').addEventListener('change', renderReportTab);
    $('#rptTaskSel').addEventListener('change', renderReportTab);
    $('#btnRptCopyAll').addEventListener('click', async () => {
      const txt = $('#reportOutput').dataset.copyAll || '';
      if (!txt) return toast('Nothing to copy.', 'err');
      toast(await copyText(txt) ? 'Report copied.' : 'Copy failed.', 'ok');
    });
    $('#btnRptPrint').addEventListener('click', () => {
      $('#printArea').innerHTML = $('#reportOutput').innerHTML;
      setTimeout(() => window.print(), 60);
    });

    // Global find
    if (FEATURES.globalFind) {
      $('#globalFindInput').addEventListener('input', renderGlobalFind);
      document.addEventListener('click', e => {
        if (!e.target.closest('#globalFindWrap')) $('#globalFindResults').classList.add('hidden');
      });
    }

    // Main delegated click handler
    document.addEventListener('dblclick', e => {
      const taskId = e.target.closest('[data-task-id-edit]');
      if (taskId) {
        clearTimeout(taskIdClickTimer);
        taskIdClickTimer = null;
        e.preventDefault();
        e.stopPropagation();
        startTaskIdEdit(taskId);
      }
    });
    document.addEventListener('click', async e => {
      if (!e.target.closest('#statusMenu') && !e.target.closest('.statusbtn')) closeStatusMenu();

      if (e.target.closest('.task-id-edit-editor')) { e.stopPropagation(); return; }
      const taskIdLabel = e.target.closest('[data-task-id-edit]');
      if (taskIdLabel) {
        clearTimeout(taskIdClickTimer);
        const pick = taskIdLabel.closest('[data-pick]');
        taskIdClickTimer = pick ? setTimeout(() => {
          F_sel = pick.dataset.pick;
          F_compId = null;
          drawerOpen = true;
          renderMain();
          taskIdClickTimer = null;
        }, 250) : null;
        e.stopPropagation();
        return;
      }
      clearTimeout(taskIdClickTimer);
      taskIdClickTimer = null;
      const deleteTaskBtn = e.target.closest('[data-delete-task]');
      if (deleteTaskBtn) { openDeleteTaskConfirmation(deleteTaskBtn.dataset.deleteTask); return; }
      const deleteComponentBtn = e.target.closest('[data-delete-component]');
      if (deleteComponentBtn) {
        await openDeleteComponentConfirmation(deleteComponentBtn.dataset.deleteComponent);
        return;
      }

      const clashBtn = e.target.closest('[data-clash-msg]');
      if (clashBtn) {
        e.preventDefault();
        e.stopPropagation();
        alertBox('Clash warning', clashBtn.dataset.clashMsg || 'This component is also changed in another task.');
        return;
      }

      const img = e.target.closest('.notes-img');
      if (img) { openLightbox(img.src, img.alt); return; }

      const cpBtn = e.target.closest('[data-copy-names]');
      if (cpBtn) {
        toast(await copyText(cpBtn.dataset.copyNames) ? 'Copied to clipboard.' : 'Copy failed.', 'ok');
        return;
      }

      const gfTask = e.target.closest('[data-gf-task]');
      if (gfTask) {
        const t = findTask(gfTask.dataset.gfTask);
        if (t) { F_rel = t.release; F_sel = t.id; F_compId = null; drawerOpen = true; showTab('home'); renderAll(); }
        $('#globalFindResults').classList.add('hidden'); return;
      }
      const gfComp = e.target.closest('[data-gf-comp]');
      if (gfComp) {
        const t = findTask(gfComp.dataset.gfTid);
        if (t) { F_rel = t.release; F_sel = t.id; F_compId = gfComp.dataset.gfComp; drawerOpen = true; showTab('home'); renderAll(); }
        $('#globalFindResults').classList.add('hidden'); return;
      }

      if (e.target.closest('#btnToggleComp')) { F_completedOpen = !F_completedOpen; renderSidebar(); return; }
      const rl = e.target.closest('[data-rel]');
      if (rl) { F_rel = rl.dataset.rel; F_sel = null; F_compId = null; drawerOpen = false; renderAll(); return; }

      if (e.target.closest('#btnAddTask')) { openNewTaskDialog(F_rel); return; }
      if (e.target.closest('#btnRelReopen')) {
        await commit(() => { const r = findRelease(F_rel); if (r) r.status = 'In Progress'; });
        renderAll(); toast('Release reopened.', 'ok'); return;
      }

      const acBtn = e.target.closest('[data-add-changes]');
      if (acBtn) { openAddChangesDialog(acBtn.dataset.addChanges); return; }
      const addCommentBtn = e.target.closest('[data-add-comment]');
      if (addCommentBtn) { await addTaskComment(addCommentBtn.dataset.addComment, addCommentBtn); return; }
      const etBtn = e.target.closest('[data-edit-task]');
      if (etBtn) { openEditTaskDialog(etBtn.dataset.editTask); return; }
      const cpTaskBtn = e.target.closest('[data-copy-task]');
      if (cpTaskBtn && FEATURES.copyTask) { openCopyTaskDialog(cpTaskBtn.dataset.copyTask); return; }
      const exportTaskBtn = e.target.closest('[data-export-task]');
      if (exportTaskBtn && FEATURES.oneNoteExport) { openTaskExportPreview(exportTaskBtn.dataset.exportTask); return; }

      const sb = e.target.closest('.statusbtn');
      if (sb) { openStatusMenu(sb); return; }
      if (e.target.closest('[data-close]')) { drawerOpen = false; F_compId = null; F_editCompNotes = false; renderMain(); return; }

      const ttab = e.target.closest('[data-ttab]');
      if (ttab) {
        F_taskTab = ttab.dataset.ttab;
        renderMain();
        return;
      }
      const taskFullscreenBtn = e.target.closest('[data-task-fullscreen]');
      if (taskFullscreenBtn) {
        const panel = taskFullscreenBtn.closest('.dpanel');
        try {
          if (document.fullscreenElement === panel) await document.exitFullscreen();
          else if (typeof panel.requestFullscreen === 'function') await panel.requestFullscreen();
          else throw new Error('Full screen is not supported by this browser.');
        } catch (err) {
          toast(`Could not change full screen: ${err.message}`, 'err');
        }
        return;
      }

      const openComp = e.target.closest('[data-open-comp]');
      if (openComp) {
        F_compId = openComp.dataset.openComp;
        F_editCompNotes = false;
        location.hash = `#/task/${encodeURIComponent(F_sel)}/comp/${encodeURIComponent(F_compId)}`;
        renderMain(); return;
      }
      if (e.target.closest('[data-back-task]')) {
        if (activeEditorSaveFn) { await activeEditorSaveFn(); activeEditorSaveFn = null; }
        F_compId = null; F_editCompNotes = false; location.hash = ''; renderMain(); return;
      }

      // Component notes edit/save
      const editNotesBtn = e.target.closest('[data-edit-notes-comp]');
      if (editNotesBtn) {
        const c = findComp(editNotesBtn.dataset.editNotesComp);
        const t = c && findTask(c.taskId);
        if (!c || !t) return;
        const rel = relOfTask(t);
        if (rel && rel.status !== 'In Progress') { alertBox('Read-only', relBlockedMsg(rel, 'changes')); return; }
        F_rel = t.release;
        F_sel = t.id;
        F_compId = c.id;
        F_taskTab = 'components';
        F_editCompNotes = true;
        drawerOpen = true;
        renderAll();
        $('#compNotesEdit').focus();
        return;
      }
      if (e.target.closest('#btnEditCompNotes')) {
        const t = findTask(F_sel), rel = relOfTask(t);
        if (rel && rel.status !== 'In Progress') { alertBox('Read-only', relBlockedMsg(rel, 'changes')); return; }
        F_editCompNotes = true;
        $('#compNotesView').classList.add('hidden');
        const ed = $('#compNotesEdit'); ed.classList.remove('hidden'); ed.focus();
        $('#btnEditCompNotes').classList.add('hidden');
        $('#btnSaveCompNotes').classList.remove('hidden');
        return;
      }
      if (e.target.closest('#btnSaveCompNotes')) {
        const ed = $('#compNotesEdit'), cid = ed.dataset.compEdit;
        if (ed.value.length > MAX_NOTE_WARN) toast('Note is approaching Excel 32,767 char limit.', 'warn');
        await commit(() => { const c = findComp(cid); if (c) { c.notes = ed.value; c.updated = nowStr(); } });
        activeEditorSaveFn = null; F_editCompNotes = false; renderMain(); toast('Notes saved.', 'ok'); return;
      }

      // Analysis edit/save
      if (e.target.closest('#btnEditAnalysis')) {
        $('#analysisView').classList.add('hidden');
        const ed = $('#analysisEdit'); ed.classList.remove('hidden'); ed.focus();
        $('#btnEditAnalysis').classList.add('hidden');
        $('#btnSaveAnalysis').classList.remove('hidden');
        return;
      }
      if (e.target.closest('#btnSaveAnalysis')) {
        const ed = $('#analysisEdit');
        await commit(() => { const t = findTask(F_sel); if (t) { t.analysis = ed.value; t.updated = nowStr(); } });
        renderMain(); toast('Analysis saved.', 'ok'); return;
      }

      const pk = e.target.closest('[data-pick]');
      if (pk) { F_sel = pk.dataset.pick; F_compId = null; drawerOpen = true; renderMain(); }
    });

    // Release status change dropdown
    document.addEventListener('change', async e => {
      if (e.target.id === 'relStatusSel') {
        const ns = e.target.value;
        if (ns === 'Completed') {
          await markReleaseDone(F_rel);
          const updated = findRelease(F_rel);
          if (updated && updated.status !== 'Completed') e.target.value = updated.status;
          return;
        }
        await commit(() => { const r = findRelease(F_rel); if (r) r.status = ns; });
        renderAll(); toast(`Release status → ${ns}`, 'ok'); return;
      }
      const chk = e.target.closest('[data-comp-chk]');
      if (chk) {
        const cid = chk.dataset.compChk, on = chk.checked;
        try {
          await commit(() => {
            const c = findComp(cid);
            if (!c) return;
            const t = findTask(c.taskId), r = relOfTask(t);
            if (!r || r.status !== 'In Progress' || !t || t.status !== 'In Progress') throw new Error(MSG.chkDisabled);
            c.done = on; c.updated = nowStr();
          });
          renderAll();
        } catch (err) { chk.checked = !on; alertBox('Blocked', err.message); }
      }
    });

    // Image paste & 10s autosave in notes editors
    document.addEventListener('paste', e => {
      const ce = e.target.closest && e.target.closest('#compNotesEdit');
      if (ce) {
        const c = findComp(ce.dataset.compEdit);
        if (c) handleImagePaste(e, ce, c.taskId, `${c.type} ${c.name}`);
        return;
      }
      const ae = e.target.closest && e.target.closest('#analysisEdit');
      if (ae && F_sel) handleImagePaste(e, ae, F_sel, 'Analysis');
    });

    document.addEventListener('input', e => {
      const ce = e.target.closest && e.target.closest('#compNotesEdit');
      if (ce) {
        clearTimeout(autosaveTimer);
        const hint = $('#compSaveHint'); if (hint) hint.textContent = 'Unsaved changes…';
        activeEditorSaveFn = async () => {
          const cid = ce.dataset.compEdit, val = ce.value;
          await commit(() => { const c = findComp(cid); if (c) { c.notes = val; c.updated = nowStr(); } });
          if ($('#compSaveHint')) $('#compSaveHint').textContent = 'Autosaved';
        };
        autosaveTimer = setTimeout(() => { if (activeEditorSaveFn) activeEditorSaveFn(); }, 10000);
      }
    });

    // Board drag & drop
    document.addEventListener('dragstart', e => {
      const c = e.target.closest && e.target.closest('[data-card]');
      if (c) { e.dataTransfer.setData('text/plain', c.dataset.card); c.classList.add('drag'); }
    });
    document.addEventListener('dragend', () => document.querySelectorAll('.drag,.over').forEach(x => x.classList.remove('drag', 'over')));
    document.addEventListener('dragover', e => {
      const c = e.target.closest && e.target.closest('.col');
      if (c) { e.preventDefault(); c.classList.add('over'); }
    });
    document.addEventListener('drop', e => {
      const c = e.target.closest && e.target.closest('.col');
      if (!c) return;
      e.preventDefault(); c.classList.remove('over');
      const id = e.dataTransfer.getData('text/plain');
      if (id) changeTaskStatus(id, c.dataset.status);
    });

    // Keyboard shortcuts
    document.addEventListener('keydown', e => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k' && FEATURES.globalFind) {
        e.preventDefault(); $('#globalFindInput').focus(); return;
      }
      if (document.querySelector('.overlay')) return;
      const typing = /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName || '');
      if (e.key === 'Escape') {
        closeStatusMenu();
        if (F_compId) { F_compId = null; location.hash = ''; renderMain(); return; }
        if (drawerOpen) { drawerOpen = false; renderMain(); }
        if (typing) e.target.blur();
        return;
      }
      if (typing || e.ctrlKey || e.metaKey || e.altKey || $('#app').classList.contains('hidden')) return;
      if (e.key === '/') { e.preventDefault(); $('#search').focus(); return; }
      if (e.key.toLowerCase() === 'n' && F_rel && F_rel !== '__all') { e.preventDefault(); openNewTaskDialog(F_rel); return; }
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        const list = getFilteredTasks();
        if (!list.length) return;
        e.preventDefault();
        let i = list.findIndex(t => norm(t.id) === norm(F_sel));
        i = Math.max(0, Math.min(list.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1)));
        F_sel = list[i].id; F_compId = null; renderMain();
      }
    });

    window.addEventListener('hashchange', syncFromHash);
    setInterval(() => { if (lastSaved && !saveErr) updateSaveChip(); }, 10000);
  }

  /* ================= INIT ================= */
  async function init() {
    initTheme();
    const v = lsGet(LS_VIEW);
    if (['list', 'board', 'table'].includes(v)) view = v;
    confirmStatus = readLocalToggle(LS_CONFIRM, true);
    showTaskExport = readLocalToggle(LS_ONENOTE, false);
    showWarnings = readLocalToggle(LS_SHOW_WARNINGS, true);
    showAcceptWarningChanges = readLocalToggle(LS_SHOW_ACCEPT_WARNING_CHANGES, true);
    showSuggestions = readLocalToggle(LS_SHOW_SUGGESTIONS, true);
    showApproveSelected = readLocalToggle(LS_APPROVE_SELECTED, false);

    bindEvents();
    serverInfo = await probeLocalServer();
    const savedHandle = hasFS && !serverInfo ? await kvGet('handle') : null;
    if (savedHandle) {
      storageMode = 'fs';
      handle = savedHandle;
      try {
        if ((await savedHandle.queryPermission({ mode: 'read' })) === 'granted') {
          await loadFromDisk();
          await enterApp(savedHandle.name);
          return;
        }
      } catch (err) {
        await showGate();
        if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
        else toast(err.message, 'err');
        return;
      }
      await showGate();
      return;
    }
    if (serverInfo) {
      storageMode = 'server';
      currentFileName = serverInfo.fileName;
      if (serverInfo.exists) {
        try {
          await loadFromDisk();
          await enterApp(serverInfo.fileName);
          return;
        } catch (err) {
          await showGate();
          if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
          else toast(err.message, 'err');
          return;
        }
      }
      await showGate();
      return;
    }
    if (hasFS) {
      storageMode = 'fs';
      await showGate();
      return;
    }
    storageMode = 'idb';
    const savedWorkbookName = await kvGet('workbookName');
    if (savedWorkbookName) {
      try {
        await loadFromDisk();
        await enterApp(savedWorkbookName);
        return;
      } catch (err) {
        await showGate();
        if (err.code === 'SCHEMA_MISMATCH') showSchemaWarning(err.message);
        else toast(err.message, 'err');
        return;
      }
    }
    await showGate();
  }

  init();
})();
