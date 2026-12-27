'use strict';

/*
 * SuperReciteHelper 网页版前端（v6.0.0）
 *
 * 架构说明：
 * - 解析、加权抽题、筛选、编辑校验、导出全部复用浏览器内 Pyodide 运行的 srh.core（src/core 副本）。
 * - 多题库持久化基于 IndexedDB（严格隐私模式自动降级到内存）；做题记录与手动编辑通过
 *   web_glue.py 的 CallbackStorageBackend 安全桥接到 localStorage。
 * - 所有用户与题库文本一律使用 textContent 渲染，严格零 innerHTML，杜绝 XSS。
 */

const PYODIDE_VERSION = '0.28.3';
const PYODIDE_BASES = [
  `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`,
  `https://fastly.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`,
  `https://unpkg.com/pyodide@${PYODIDE_VERSION}/`,
];

const CORE_MODULE_FILES = ['parser.py', 'question.py', 'question_bank.py', 'session.py'];
const THEME_KEY = 'srh_web_theme';
const FONT_SIZE_KEY = 'srh_web_font_size';
const ACTIVE_BANK_KEY = 'srh_web_active_bank_id';
const OBJECTIVE_TYPES = new Set(['single', 'multi', 'judge']);

const TYPE_META = {
  single: { label: '单选题', short: '单选' },
  multi: { label: '多选题', short: '多选' },
  judge: { label: '判断题', short: '判断' },
  blank: { label: '填空题', short: '填空' },
  short: { label: '简答题', short: '简答' },
};
const TYPE_ORDER = ['single', 'multi', 'judge', 'blank', 'short'];

const $ = (id) => document.getElementById(id);

const el = {
  bankSwitcherWrap: $('bank-switcher-wrap'),
  bankSelect: $('bank-select'),
  banksBtn: $('banks-btn'),
  statsBar: $('stats-bar'),
  topbarEnginePill: $('topbar-engine-pill'),
  topbarEngineText: $('topbar-engine-text'),
  themeBtn: $('theme-btn'),

  welcomeView: $('welcome-view'),
  welcomeDropzone: $('welcome-dropzone'),
  welcomeFileInput: $('welcome-file-input'),
  demoBtn: $('demo-btn'),
  pasteImportBtn: $('paste-import-btn'),
  engineStatus: $('engine-status'),
  engineSpinner: $('engine-spinner'),
  engineDot: $('engine-dot'),
  engineStatusText: $('engine-status-text'),
  engineRetryBtn: $('engine-retry-btn'),

  practiceView: $('practice-view'),
  filterBar: $('filter-bar'),
  filterType: $('filter-type'),
  orderToggle: $('order-toggle'),
  filterCount: $('filter-count'),

  qNumber: $('q-number'),
  qSourceNo: $('q-source-no'),
  qEditedBadge: $('q-edited-badge'),
  qType: $('q-type'),
  editQBtn: $('edit-q-btn'),
  emptyState: $('empty-state'),
  emptyStateMsg: $('empty-state-msg'),
  emptyResetFilterBtn: $('empty-reset-filter-btn'),
  qText: $('q-text'),
  options: $('options'),
  result: $('result'),
  explanation: $('explanation'),
  explanationBody: $('explanation-body'),
  history: $('history'),

  toolbar: $('toolbar'),
  submitBtn: $('submit-btn'),
  nextBtn: $('next-btn'),
  statsBtn: $('stats-btn'),
  resetBtn: $('reset-btn'),

  modalRoot: $('modal-root'),
  toastRoot: $('toast-root'),
};

let pyodide = null;
let pyodideBootPromise = null;
let pyodideState = 'idle'; // idle | loading | ready | error
let modalIdSeq = 0;

const S = {
  ready: false,
  banks: [],
  activeBankId: null,
  activeBankTitle: '',
  total: 0,
  typeCounts: {},
  filterMode: 'all',
  typeFilter: '',
  orderMode: 'weighted',
  current: null,
  selected: new Set(),
  submitted: false,
  revealed: false,
  revealedAnswer: '',
  storageFallbackNotified: false,
};

/* ---------- 安全 localStorage 封装 ---------- */

function safeLsGet(key, fallback = null) {
  try {
    const val = window.localStorage.getItem(key);
    return val !== null ? val : fallback;
  } catch (_) {
    return fallback;
  }
}

function safeLsSet(key, val) {
  try {
    window.localStorage.setItem(key, String(val));
    return true;
  } catch (_) {
    return false;
  }
}

function safeLsRemove(key) {
  try {
    window.localStorage.removeItem(key);
    return true;
  } catch (_) {
    return false;
  }
}

/* ---------- 多题库 IndexedDB 本地持久化（隐私模式自动降级内存） ---------- */

const BankStore = (() => {
  const DB_NAME = 'srh_web_db';
  const DB_VERSION = 1;
  const STORE_NAME = 'banks';

  let db = null;
  let useMemory = false;
  const mem = new Map();

  function openDb() {
    return new Promise((resolve) => {
      if (typeof window.indexedDB === 'undefined') {
        useMemory = true;
        resolve(false);
        return;
      }
      try {
        const req = window.indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = (event) => {
          const database = event.target.result;
          if (!database.objectStoreNames.contains(STORE_NAME)) {
            database.createObjectStore(STORE_NAME, { keyPath: 'id' });
          }
        };
        req.onsuccess = (event) => {
          db = event.target.result;
          db.onversionchange = () => {
            try { db.close(); } catch (_) {}
            db = null;
          };
          resolve(true);
        };
        req.onerror = () => {
          useMemory = true;
          resolve(false);
        };
        req.onblocked = () => {
          useMemory = true;
          resolve(false);
        };
      } catch (_) {
        useMemory = true;
        resolve(false);
      }
    });
  }

  async function init() {
    await openDb();
    return !useMemory;
  }

  function isMemoryOnly() {
    return useMemory;
  }

  function generateId() {
    return `bank_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
  }

  function sortByUpdatedDesc(list) {
    return list.slice().sort((a, b) => String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')));
  }

  function listBanks() {
    if (useMemory || !db) {
      return Promise.resolve(sortByUpdatedDesc(Array.from(mem.values())));
    }
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).getAll();
        req.onsuccess = () => resolve(sortByUpdatedDesc(req.result || []));
        req.onerror = () => resolve(sortByUpdatedDesc(Array.from(mem.values())));
      } catch (_) {
        resolve(sortByUpdatedDesc(Array.from(mem.values())));
      }
    });
  }

  function getBank(id) {
    if (!id) return Promise.resolve(null);
    if (useMemory || !db) {
      return Promise.resolve(mem.get(id) || null);
    }
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).get(id);
        req.onsuccess = () => resolve(req.result || mem.get(id) || null);
        req.onerror = () => resolve(mem.get(id) || null);
      } catch (_) {
        resolve(mem.get(id) || null);
      }
    });
  }

  function saveBank(bank) {
    const now = new Date().toISOString();
    const record = {
      id: bank.id || generateId(),
      title: String(bank.title || '未命名题库').trim() || '未命名题库',
      questions: Array.isArray(bank.questions) ? bank.questions : [],
      sourceFiles: Array.isArray(bank.sourceFiles) ? bank.sourceFiles : [],
      createdAt: bank.createdAt || now,
      updatedAt: now,
    };
    mem.set(record.id, record);
    if (useMemory || !db) {
      return Promise.resolve(record);
    }
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).put(record);
        tx.oncomplete = () => resolve(record);
        tx.onerror = () => {
          useMemory = true;
          resolve(record);
        };
      } catch (_) {
        useMemory = true;
        resolve(record);
      }
    });
  }

  function deleteBank(id) {
    mem.delete(id);
    if (useMemory || !db) {
      return Promise.resolve();
    }
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).delete(id);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      } catch (_) {
        resolve();
      }
    });
  }

  return { init, isMemoryOnly, generateId, listBanks, getBank, saveBank, deleteBank };
})();

/* ---------- 主题与字号 ---------- */

function currentTheme() {
  return document.documentElement.dataset.theme === 'dark' ? 'dark' : 'light';
}

function applyTheme(name) {
  const valid = name === 'dark' ? 'dark' : 'light';
  document.documentElement.dataset.theme = valid;
  el.themeBtn.textContent = valid === 'dark' ? '☀️' : '🌙';
  const label = valid === 'dark' ? '切换到浅色模式' : '切换到深色模式';
  el.themeBtn.title = label;
  el.themeBtn.setAttribute('aria-label', label);
}

function initThemeAndFont() {
  const savedTheme = safeLsGet(THEME_KEY);
  if (savedTheme === 'light' || savedTheme === 'dark') {
    applyTheme(savedTheme);
  } else {
    const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
    applyTheme(prefersDark ? 'dark' : 'light');
  }

  const savedFont = safeLsGet(FONT_SIZE_KEY, 'md');
  applyFontSize(savedFont === 'sm' || savedFont === 'lg' ? savedFont : 'md', false);
}

function applyFontSize(size, persist = true) {
  const valid = size === 'sm' || size === 'lg' ? size : 'md';
  document.documentElement.dataset.fontSize = valid;
  for (const btn of document.querySelectorAll('.font-btn')) {
    btn.setAttribute('aria-pressed', String(btn.dataset.size === valid));
  }
  if (persist) {
    safeLsSet(FONT_SIZE_KEY, valid);
  }
}

el.themeBtn.addEventListener('click', () => {
  const next = currentTheme() === 'dark' ? 'light' : 'dark';
  applyTheme(next);
  safeLsSet(THEME_KEY, next);
});

if (window.matchMedia) {
  const darkMq = window.matchMedia('(prefers-color-scheme: dark)');
  if (darkMq && darkMq.addEventListener) {
    darkMq.addEventListener('change', (e) => {
      if (!safeLsGet(THEME_KEY)) {
        applyTheme(e.matches ? 'dark' : 'light');
      }
    });
  }
}

for (const btn of document.querySelectorAll('.font-btn')) {
  btn.addEventListener('click', () => applyFontSize(btn.dataset.size, true));
}

/* ---------- 动态测算底部栏高度，确保 Toast 永不遮挡按钮 ---------- */

function syncFooterHeightVar() {
  if (el.toolbar.hidden) {
    document.documentElement.style.setProperty('--footer-h', '0px');
    return;
  }
  const rect = el.toolbar.getBoundingClientRect();
  const h = Math.max(0, Math.ceil(rect.height));
  document.documentElement.style.setProperty('--footer-h', `${h}px`);
}

if (typeof window.ResizeObserver !== 'undefined') {
  const footerObserver = new ResizeObserver(syncFooterHeightVar);
  footerObserver.observe(el.toolbar);
}
window.addEventListener('resize', syncFooterHeightVar);

/* ---------- Toast 与错误格式化 ---------- */

function toast(msg, kind = '') {
  while (el.toastRoot.children.length >= 2) {
    el.toastRoot.firstElementChild.remove();
  }
  const node = document.createElement('div');
  const cls = kind === true || kind === 'err' ? ' err' : kind === 'ok' ? ' ok' : '';
  node.className = 'toast' + cls;
  node.textContent = String(msg || '');
  el.toastRoot.appendChild(node);
  setTimeout(() => node.remove(), 3000);
}

function errText(err) {
  const raw = String((err && err.message) || err || '未知错误');
  const lines = raw.split('\n').map((s) => s.trim()).filter(Boolean);
  return lines.length ? lines[lines.length - 1] : raw;
}

function formatDateTime(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '';
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/* ---------- 非阻塞 Pyodide 引导 ---------- */

function setEngineStatus(state, message) {
  pyodideState = state;
  el.engineStatus.classList.remove('ready', 'error');
  el.topbarEnginePill.classList.remove('error');

  if (state === 'loading') {
    el.engineSpinner.hidden = false;
    el.engineDot.hidden = true;
    el.engineRetryBtn.hidden = true;
    el.engineStatusText.textContent = message;

    el.topbarEnginePill.hidden = !S.activeBankId;
    el.topbarEngineText.textContent = message;
  } else if (state === 'ready') {
    el.engineStatus.classList.add('ready');
    el.engineSpinner.hidden = true;
    el.engineDot.hidden = false;
    el.engineRetryBtn.hidden = true;
    el.engineStatusText.textContent = message || '本地 Python 解析引擎已就绪，可直接导入题库或体验示例。';

    el.topbarEnginePill.hidden = true;
  } else if (state === 'error') {
    el.engineStatus.classList.add('error');
    el.engineSpinner.hidden = true;
    el.engineDot.hidden = false;
    el.engineRetryBtn.hidden = false;
    el.engineStatusText.textContent = message || '解析引擎加载失败，请检查网络后重试。';

    if (S.activeBankId) {
      el.topbarEnginePill.hidden = false;
      el.topbarEnginePill.classList.add('error');
      el.topbarEngineText.textContent = '引擎加载失败 · 点击重试';
    } else {
      el.topbarEnginePill.hidden = true;
    }
  }
}

function injectScript(src) {
  return new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[data-pyodide-src="${src}"]`);
    if (existing) existing.remove();
    const script = document.createElement('script');
    script.src = src;
    script.dataset.pyodideSrc = src;
    script.onload = resolve;
    script.onerror = () => reject(new Error(`无法加载 ${src}`));
    document.head.appendChild(script);
  });
}

async function fetchText(url) {
  const resp = await fetch(url);
  if (!resp.ok) {
    throw new Error(`加载模块失败：${url}（HTTP ${resp.status}）`);
  }
  return resp.text();
}

async function loadPyodideRuntime() {
  let lastError = null;
  for (const base of PYODIDE_BASES) {
    try {
      const host = new URL(base).host;
      setEngineStatus('loading', `正在加载浏览器 Python 引擎（${host}）…`);
      await injectScript(base + 'pyodide.js');
      if (typeof window.loadPyodide !== 'function') {
        throw new Error('loadPyodide 未就绪');
      }
      return await window.loadPyodide({ indexURL: base });
    } catch (err) {
      lastError = err;
      console.warn('Pyodide CDN 加载失败，尝试下一镜像：', base, err);
    }
  }
  throw lastError || new Error('无法连接 Pyodide CDN，请检查网络环境');
}

async function preparePythonFiles(runtime) {
  const FS = runtime.FS;
  FS.mkdirTree('/home/pyodide/srh/core');
  FS.writeFile('/home/pyodide/srh/__init__.py', '');
  FS.writeFile('/home/pyodide/srh/core/__init__.py', '');
  const fetched = await Promise.all(
    CORE_MODULE_FILES.map(async (name) => [name, await fetchText(`pycore/${name}`)]),
  );
  for (const [name, content] of fetched) {
    FS.writeFile(`/home/pyodide/srh/core/${name}`, content);
  }
  FS.writeFile('/home/pyodide/web_glue.py', await fetchText('py/web_glue.py'));
}

function startPyodideBoot() {
  if (pyodideBootPromise) return pyodideBootPromise;
  setEngineStatus('loading', '正在后台初始化浏览器 Python 解析引擎…');

  pyodideBootPromise = (async () => {
    try {
      const runtime = await loadPyodideRuntime();
      setEngineStatus('loading', '正在挂载核心解析与刷题模块…');
      await preparePythonFiles(runtime);
      runtime.runPython(
        "import sys\nif '/home/pyodide' not in sys.path:\n    sys.path.insert(0, '/home/pyodide')",
      );
      runtime.runPython('from web_glue import *');
      pyodide = runtime;
      S.ready = true;
      setEngineStatus('ready', '本地 Python 解析引擎已就绪（离线解析、绝不上传）。');
      return runtime;
    } catch (err) {
      pyodideBootPromise = null;
      S.ready = false;
      setEngineStatus('error', `本地引擎加载失败：${errText(err)}`);
      throw err;
    }
  })();

  return pyodideBootPromise;
}

async function ensurePyodideReady() {
  if (S.ready && pyodide) return true;
  try {
    await startPyodideBoot();
    return true;
  } catch (err) {
    toast(`解析引擎暂不可用：${errText(err)}`, 'err');
    return false;
  }
}

el.engineRetryBtn.addEventListener('click', () => {
  pyodideBootPromise = null;
  startPyodideBoot()
    .then(() => {
      toast('本地解析引擎加载成功！', 'ok');
      if (S.activeBankId) {
        const bank = S.banks.find((b) => b.id === S.activeBankId);
        if (bank) activateBank(bank, { silent: true });
      }
    })
    .catch(() => {});
});

el.topbarEnginePill.addEventListener('click', () => {
  if (pyodideState === 'error') {
    el.engineRetryBtn.click();
  }
});

function pyCall(name, ...args) {
  if (!pyodide) {
    throw new Error('本地 Python 引擎尚未就绪');
  }
  const fn = pyodide.globals.get(name);
  if (!fn) {
    throw new Error(`内部函数缺失：${name}`);
  }
  try {
    return fn(...args);
  } finally {
    fn.destroy();
  }
}

function pyJson(name, ...args) {
  try {
    const raw = pyCall(name, ...args);
    return JSON.parse(raw);
  } catch (err) {
    console.error(err);
    toast('运行错误：' + errText(err), 'err');
    return null;
  }
}

/* ---------- 视图切换与顶部题库下拉 ---------- */

function showWelcomeView() {
  el.welcomeView.hidden = false;
  el.practiceView.hidden = true;
  el.toolbar.hidden = true;
  el.statsBar.hidden = true;
  el.topbarEnginePill.hidden = true;
  S.activeBankId = null;
  S.activeBankTitle = '';
  S.current = null;
  syncFooterHeightVar();
}

function showPracticeView() {
  el.welcomeView.hidden = true;
  el.practiceView.hidden = false;
  el.toolbar.hidden = false;
  syncFooterHeightVar();
}

async function refreshBankListUI() {
  S.banks = await BankStore.listBanks();
  el.bankSelect.textContent = '';

  if (S.banks.length === 0) {
    el.bankSwitcherWrap.hidden = true;
    return;
  }

  el.bankSwitcherWrap.hidden = false;
  for (const bank of S.banks) {
    const opt = document.createElement('option');
    opt.value = bank.id;
    const count = Array.isArray(bank.questions) ? bank.questions.length : 0;
    opt.textContent = `${bank.title}（${count} 题）`;
    if (bank.id === S.activeBankId) {
      opt.selected = true;
    }
    el.bankSelect.appendChild(opt);
  }
}

function rebuildFilterTypeOptions(typeCounts) {
  const prev = el.filterType.value;
  el.filterType.textContent = '';

  const allOpt = document.createElement('option');
  allOpt.value = '';
  allOpt.textContent = '全部题型';
  el.filterType.appendChild(allOpt);

  for (const t of TYPE_ORDER) {
    const cnt = Number((typeCounts && typeCounts[t]) || 0);
    if (cnt <= 0) continue;
    const opt = document.createElement('option');
    opt.value = t;
    opt.textContent = `${TYPE_META[t].label} (${cnt})`;
    el.filterType.appendChild(opt);
  }

  const hasPrev = Array.from(el.filterType.options).some((o) => o.value === prev);
  el.filterType.value = hasPrev ? prev : '';
  S.typeFilter = el.filterType.value;
}

function syncFilterUI() {
  for (const btn of document.querySelectorAll('.seg-btn[data-scope]')) {
    const active = btn.dataset.scope === S.filterMode;
    btn.classList.toggle('active', active);
    btn.setAttribute('aria-pressed', String(active));
  }
  el.filterType.value = S.typeFilter || '';
  const isSeq = S.orderMode === 'sequential';
  el.orderToggle.textContent = isSeq ? '顺序练习' : '加权抽题';
  el.orderToggle.setAttribute('aria-pressed', String(isSeq));
}

function updateHeader() {
  if (!S.ready || !S.activeBankId) {
    el.statsBar.hidden = true;
    return;
  }
  const data = pyJson('api_overall');
  if (!data) return;
  el.statsBar.hidden = false;
  el.statsBar.textContent =
    `已做 ${data.attempted}/${data.total} · 正确率 ${Number(data.accuracy || 0).toFixed(1)}%`;
  el.filterCount.textContent = `匹配 ${data.matching_count} / ${data.total} 题`;
}

function updateHistory(record) {
  el.history.textContent = '';
  const rec = record || { attempts: 0, errors: 0, streak: 0 };
  const textSpan = document.createElement('span');
  if (rec.attempts > 0) {
    const rate = (rec.errors / rec.attempts) * 100;
    textSpan.textContent =
      `历史记录：答过 ${rec.attempts} 次 · 错误 ${rec.errors} 次 · 错误率 ${rate.toFixed(0)}%`;
  } else {
    textSpan.textContent = '历史记录：首次作答';
  }
  el.history.appendChild(textSpan);

  if (rec.streak >= 2) {
    const badge = document.createElement('span');
    badge.className = 'streak-badge';
    badge.textContent = `连续答对 ${rec.streak} 次`;
    el.history.appendChild(badge);
  }
  el.history.hidden = false;
}

async function activateBank(bank, { silent = false } = {}) {
  if (!bank) return;
  S.activeBankId = bank.id;
  S.activeBankTitle = bank.title;
  safeLsSet(ACTIVE_BANK_KEY, bank.id);
  await refreshBankListUI();
  showPracticeView();

  if (!S.ready) {
    showEmptyPracticeState('正在初始化浏览器 Python 刷题引擎，请稍候…', false);
    el.topbarEnginePill.hidden = false;
    el.submitBtn.disabled = true;
    el.nextBtn.disabled = true;
    el.statsBtn.disabled = true;
    el.resetBtn.disabled = true;
    return;
  }

  const info = pyJson('api_load_bank', JSON.stringify({
    title: bank.title,
    questions: bank.questions || [],
  }));
  if (!info || !info.ok) {
    toast((info && info.error) || '题库加载失败', 'err');
    return;
  }

  S.total = info.total;
  S.typeCounts = info.type_counts || {};
  S.filterMode = 'all';
  S.typeFilter = '';
  S.orderMode = 'weighted';
  S.current = null;
  S.selected = new Set();
  S.submitted = false;
  S.revealed = false;
  S.revealedAnswer = '';

  rebuildFilterTypeOptions(S.typeCounts);
  syncFilterUI();
  el.nextBtn.disabled = info.total === 0;
  el.statsBtn.disabled = info.total === 0;
  el.resetBtn.disabled = info.total === 0;
  updateHeader();

  if (info.storage_warning && !S.storageFallbackNotified) {
    S.storageFallbackNotified = true;
    toast(info.storage_warning, 'err');
  }

  if (info.total === 0) {
    showEmptyPracticeState('当前题库中暂无题目，请导入新的题库文件。', false);
  } else {
    nextQuestion();
    if (!silent) {
      toast(`已切换到「${bank.title}」（共 ${info.total} 题）`, 'ok');
    }
  }
}

/* ---------- 题目渲染与刷题流程 ---------- */

function clearResult() {
  el.result.hidden = true;
  el.result.textContent = '';
  el.result.classList.remove('ok', 'err');
  el.explanation.hidden = true;
  el.explanationBody.textContent = '';
}

function setResult(text, kind = '') {
  el.result.hidden = false;
  el.result.textContent = text;
  el.result.classList.remove('ok', 'err');
  if (kind) el.result.classList.add(kind);
}

function setExplanation(text) {
  const cleaned = String(text || '').trim();
  if (!cleaned) {
    el.explanation.hidden = true;
    el.explanationBody.textContent = '';
    return;
  }
  el.explanationBody.textContent = cleaned;
  el.explanation.hidden = false;
}

function clearOptions() {
  el.options.textContent = '';
}

function showEmptyPracticeState(message, showResetFilterBtn = false) {
  S.current = null;
  S.selected = new Set();
  S.submitted = false;
  S.revealed = false;
  S.revealedAnswer = '';

  el.qNumber.textContent = S.activeBankTitle || '提示';
  el.qSourceNo.hidden = true;
  el.qEditedBadge.hidden = true;
  el.qType.hidden = true;
  el.editQBtn.hidden = true;
  el.qText.hidden = true;
  clearOptions();
  clearResult();
  el.history.hidden = true;

  el.emptyStateMsg.textContent = message;
  el.emptyResetFilterBtn.hidden = !showResetFilterBtn;
  el.emptyState.hidden = false;
  el.submitBtn.disabled = true;
}

function renderQuestion(q) {
  el.emptyState.hidden = true;
  el.qNumber.textContent = `第 ${q.id} 题`;

  if (q.source_no != null && Number(q.source_no) !== Number(q.id)) {
    el.qSourceNo.textContent = `原题 #${q.source_no}`;
    el.qSourceNo.hidden = false;
  } else {
    el.qSourceNo.hidden = true;
  }

  el.qEditedBadge.hidden = !q.edited;
  el.qType.textContent = q.type_label || `${q.type_name}题`;
  el.qType.hidden = false;
  el.editQBtn.hidden = false;

  el.qText.textContent = q.display_text || q.text || '';
  el.qText.hidden = false;
  clearOptions();
  clearResult();
  updateHistory(q.record);

  if (OBJECTIVE_TYPES.has(q.type)) {
    const keys = Object.keys(q.options || {}).sort();
    for (const key of keys) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'option-btn';
      btn.dataset.key = key;
      btn.setAttribute('aria-pressed', 'false');

      const keySpan = document.createElement('span');
      keySpan.className = 'option-key';
      keySpan.textContent = key;

      const labelSpan = document.createElement('span');
      labelSpan.className = 'option-label';
      labelSpan.textContent = String(q.options[key] || '');

      btn.append(keySpan, labelSpan);
      btn.addEventListener('click', () => toggleOption(key));
      el.options.appendChild(btn);
    }
    el.submitBtn.textContent = '提交答案';
    el.submitBtn.disabled = false;
  } else {
    setResult('请先自主回忆并作答，点击「显示正确答案」核对后再进行自评。');
    el.submitBtn.textContent = '显示正确答案';
    el.submitBtn.disabled = false;
  }
}

function optionButtons() {
  return Array.from(el.options.querySelectorAll('.option-btn'));
}

function toggleOption(key) {
  if (S.submitted || !S.current) return;
  const type = S.current.type;
  if (type === 'single' || type === 'judge') {
    S.selected = new Set([key]);
  } else if (S.selected.has(key)) {
    S.selected.delete(key);
  } else {
    S.selected.add(key);
  }

  for (const btn of optionButtons()) {
    const k = btn.dataset.key || '';
    const isSel = S.selected.has(k);
    btn.classList.toggle('selected', isSel);
    btn.setAttribute('aria-pressed', String(isSel));
    btn.classList.remove('correct', 'wrong', 'dimmed');
  }
}

function applyPickedQuestion(q) {
  if (!q) return;
  if (!q.ok) {
    const canReset = S.filterMode !== 'all' || Boolean(S.typeFilter);
    showEmptyPracticeState(q.message || '暂无可练习的题目。', canReset);
    updateHeader();
    return;
  }
  S.current = q;
  S.selected = new Set();
  S.submitted = false;
  S.revealed = false;
  S.revealedAnswer = '';
  renderQuestion(q);
  updateHeader();
}

function nextQuestion() {
  if (!S.ready || !S.activeBankId) return;
  const q = pyJson('api_pick_next');
  applyPickedQuestion(q);
}

function jumpToQuestion(qid) {
  if (!S.ready || !S.activeBankId) return;
  const q = pyJson('api_jump_to', String(qid));
  if (!q || !q.ok) {
    toast((q && q.message) || '跳转题目失败', 'err');
    return;
  }
  applyPickedQuestion(q);
}

function submitObjective() {
  if (!S.current || S.submitted) return;
  if (!S.selected.size) {
    toast('请先选择一个答案！');
    return;
  }
  if (!S.current.has_answer) {
    toast('本题暂无标准答案，可点击右上角「编辑」补充答案。');
    return;
  }

  const res = pyJson('api_submit_objective', JSON.stringify(Array.from(S.selected)));
  if (!res) return;
  if (!res.ok) {
    toast(res.message || '提交失败', 'err');
    return;
  }

  S.submitted = true;
  const correctSet = new Set(res.answer_letters || String(res.answer || '').split(''));
  for (const btn of optionButtons()) {
    const k = btn.dataset.key || '';
    btn.disabled = true;
    if (correctSet.has(k)) {
      btn.classList.add('correct');
      btn.classList.remove('selected', 'wrong', 'dimmed');
    } else if (S.selected.has(k)) {
      btn.classList.add('wrong');
      btn.classList.remove('selected', 'correct', 'dimmed');
    } else {
      btn.classList.add('dimmed');
      btn.classList.remove('selected', 'correct', 'wrong');
    }
  }

  if (res.correct) {
    setResult('✓ 回答正确！', 'ok');
  } else {
    setResult(`✗ 回答错误！正确答案是：${res.answer}`, 'err');
  }
  setExplanation(res.explanation);
  updateHistory(res.record);
  updateHeader();
  el.submitBtn.disabled = true;
}

function revealAnswer() {
  if (!S.current || S.submitted) return;
  const res = pyJson('api_reveal_answer');
  if (!res || !res.ok) {
    toast((res && res.message) || '无法显示答案', 'err');
    return;
  }

  S.revealed = true;
  S.revealedAnswer = res.answer || '（本题暂无参考答案）';
  setResult(`参考答案：\n${S.revealedAnswer}\n\n请根据你的作答进行自评：`);
  setExplanation(res.explanation);
  clearOptions();

  const row = document.createElement('div');
  row.className = 'self-eval-row';

  const okBtn = document.createElement('button');
  okBtn.type = 'button';
  okBtn.className = 'btn-eval btn-eval-ok';
  okBtn.textContent = '✓ 我答对了 (T)';
  okBtn.addEventListener('click', () => selfEval(true));

  const badBtn = document.createElement('button');
  badBtn.type = 'button';
  badBtn.className = 'btn-eval btn-eval-err';
  badBtn.textContent = '✗ 我答错了 (F)';
  badBtn.addEventListener('click', () => selfEval(false));

  row.append(okBtn, badBtn);
  el.options.appendChild(row);
  el.submitBtn.disabled = true;
}

function selfEval(isCorrect) {
  if (S.submitted || !S.current) return;
  const res = pyJson('api_record_subjective', Boolean(isCorrect));
  if (!res || !res.ok) {
    toast((res && res.message) || '记录自评失败', 'err');
    return;
  }

  S.submitted = true;
  setResult(
    `参考答案：\n${S.revealedAnswer}\n\n${isCorrect ? '✓ 已记录：你判定本题答对。' : '✗ 已记录：你判定本题答错。'}`,
    isCorrect ? 'ok' : 'err',
  );
  setExplanation(res.explanation);
  for (const btn of el.options.querySelectorAll('button')) {
    btn.disabled = true;
  }
  updateHistory(res.record);
  updateHeader();
}

function applyFilterChange(nextFilterMode, nextTypeFilter, nextOrderMode) {
  if (!S.ready || !S.activeBankId) return;
  const res = pyJson('api_set_filter', nextFilterMode, nextTypeFilter, nextOrderMode);
  if (!res || !res.ok) {
    toast((res && res.message) || '更新筛选失败', 'err');
    return;
  }
  S.filterMode = res.filter_mode;
  S.typeFilter = res.type_filter;
  S.orderMode = res.order_mode;
  syncFilterUI();
  updateHeader();
  nextQuestion();
}

async function resetCurrentBankRecords() {
  if (!S.ready || !S.activeBankId) return;
  const confirmed = await openConfirm({
    title: '重置本题库记录',
    message: `确定要清空「${S.activeBankTitle}」的做题与错题记录吗？\n\n仅清除当前题库记录，不会影响浏览器中的其他题库。此操作不可撤销。`,
    confirmText: '确认重置',
    danger: true,
  });
  if (!confirmed) return;

  const res = pyJson('api_reset_current_bank_records');
  if (!res || !res.ok) {
    toast((res && res.error) || '重置失败', 'err');
    return;
  }

  S.submitted = false;
  S.revealed = false;
  S.selected = new Set();
  updateHeader();

  if (S.current) {
    const refreshed = pyJson('api_jump_to', String(S.current.id));
    if (refreshed && refreshed.ok) {
      applyPickedQuestion(refreshed);
    }
  }
  toast('已清空当前题库的做题记录。', 'ok');
}

/* ---------- 无障碍模态框基础组件（role=dialog / focus trap / Escape） ---------- */

function hasModal() {
  return el.modalRoot.querySelector('.modal-mask') !== null;
}

function closeTopModal() {
  const masks = el.modalRoot.querySelectorAll('.modal-mask');
  const top = masks[masks.length - 1];
  if (top && top._close) top._close();
}

function getFocusableElements(container) {
  return Array.from(
    container.querySelectorAll(
      'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])',
    ),
  ).filter((node) => node.offsetParent !== null);
}

function openModal(title, { size = '', role = 'dialog', onClose = null } = {}) {
  const previousFocus = document.activeElement;
  const titleId = `modal-title-${++modalIdSeq}`;

  const mask = document.createElement('div');
  mask.className = 'modal-mask';

  const panel = document.createElement('div');
  panel.className = 'modal-panel' + (size ? ` modal-${size}` : '');
  panel.setAttribute('role', role);
  panel.setAttribute('aria-modal', 'true');
  panel.setAttribute('aria-labelledby', titleId);
  panel.tabIndex = -1;

  const head = document.createElement('div');
  head.className = 'modal-head';

  const headTitle = document.createElement('h2');
  headTitle.id = titleId;
  headTitle.className = 'modal-title';
  headTitle.textContent = title;

  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'icon-btn';
  closeBtn.textContent = '✕';
  closeBtn.title = '关闭';
  closeBtn.setAttribute('aria-label', '关闭弹窗');

  head.append(headTitle, closeBtn);
  panel.appendChild(head);
  mask.appendChild(panel);
  el.modalRoot.appendChild(mask);

  let closed = false;
  const close = () => {
    if (closed) return;
    closed = true;
    mask.remove();
    if (typeof onClose === 'function') onClose();
    if (previousFocus && typeof previousFocus.focus === 'function' && document.contains(previousFocus)) {
      try { previousFocus.focus(); } catch (_) {}
    }
  };

  closeBtn.addEventListener('click', close);
  mask.addEventListener('click', (event) => {
    if (event.target === mask) close();
  });

  // Tab 焦点循环限定在当前弹窗内
  panel.addEventListener('keydown', (event) => {
    if (event.key !== 'Tab') return;
    const focusables = getFocusableElements(panel);
    if (!focusables.length) return;
    const first = focusables[0];
    const last = focusables[focusables.length - 1];
    if (event.shiftKey) {
      if (document.activeElement === first || document.activeElement === panel) {
        event.preventDefault();
        last.focus();
      }
    } else if (document.activeElement === last) {
      event.preventDefault();
      first.focus();
    }
  });

  mask._close = close;
  requestAnimationFrame(() => {
    const focusables = getFocusableElements(panel);
    if (focusables.length) {
      focusables[0].focus();
    } else {
      panel.focus();
    }
  });

  return { mask, panel, close };
}

function openConfirm({
  title = '请确认',
  message = '',
  confirmText = '确认',
  cancelText = '取消',
  danger = false,
}) {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (val) => {
      if (settled) return;
      settled = true;
      resolve(val);
    };

    const { panel, close } = openModal(title, {
      size: 'sm',
      role: 'alertdialog',
      onClose: () => finish(false),
    });

    const body = document.createElement('div');
    body.className = 'modal-body';
    const p = document.createElement('p');
    p.className = 'confirm-message';
    p.textContent = message;
    body.appendChild(p);
    panel.appendChild(body);

    const foot = document.createElement('div');
    foot.className = 'modal-foot';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'btn btn-ghost btn-compact';
    cancelBtn.textContent = cancelText;
    cancelBtn.addEventListener('click', () => {
      finish(false);
      close();
    });

    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = `btn btn-compact ${danger ? 'btn-danger-solid' : 'btn-primary'}`;
    okBtn.textContent = confirmText;
    okBtn.addEventListener('click', () => {
      finish(true);
      close();
    });

    foot.append(cancelBtn, okBtn);
    panel.appendChild(foot);
  });
}

function openRenameBankModal(bank) {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (val) => {
      if (settled) return;
      settled = true;
      resolve(val);
    };

    const { panel, close } = openModal('重命名题库', {
      size: 'sm',
      onClose: () => finish(null),
    });

    const body = document.createElement('div');
    body.className = 'modal-body';

    const field = document.createElement('div');
    field.className = 'form-field';
    const label = document.createElement('label');
    label.className = 'form-label';
    label.textContent = '新题库名称';
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'form-input';
    input.value = bank.title || '';
    input.maxLength = 120;
    label.appendChild(input);
    field.appendChild(label);
    body.appendChild(field);
    panel.appendChild(body);

    const foot = document.createElement('div');
    foot.className = 'modal-foot';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'btn btn-ghost btn-compact';
    cancelBtn.textContent = '取消';
    cancelBtn.addEventListener('click', () => {
      finish(null);
      close();
    });

    const save = () => {
      const name = input.value.trim();
      if (!name) {
        toast('题库名称不能为空', 'err');
        input.focus();
        return;
      }
      finish(name);
      close();
    };

    const saveBtn = document.createElement('button');
    saveBtn.type = 'button';
    saveBtn.className = 'btn btn-primary btn-compact';
    saveBtn.textContent = '保存名称';
    saveBtn.addEventListener('click', save);

    input.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') {
        event.preventDefault();
        save();
      }
    });

    foot.append(cancelBtn, saveBtn);
    panel.appendChild(foot);
    requestAnimationFrame(() => input.select());
  });
}

/* ---------- 文件本地解析与导入预览 ---------- */

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const parts = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    parts.push(String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize)));
  }
  return window.btoa(parts.join(''));
}

async function handleImportFiles(fileList, { defaultAppend = false } = {}) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  const ready = await ensurePyodideReady();
  if (!ready) return;

  toast(`正在本地解析 ${files.length} 个文件…`);
  const combinedRawQuestions = [];
  const sourceFiles = [];
  const errors = [];

  for (const file of files) {
    try {
      const buf = await file.arrayBuffer();
      const b64 = arrayBufferToBase64(buf);
      const parsed = pyJson('api_parse_file_bytes', b64, file.name, false);
      if (!parsed || !parsed.ok) {
        errors.push((parsed && parsed.error) || `解析「${file.name}」失败`);
      } else if (Array.isArray(parsed.questions) && parsed.questions.length > 0) {
        combinedRawQuestions.push(...parsed.questions);
        sourceFiles.push(file.name);
      }
    } catch (err) {
      errors.push(`读取「${file.name}」失败：${errText(err)}`);
    }
  }

  if (errors.length && !combinedRawQuestions.length) {
    toast(errors[0], 'err');
    return;
  }
  if (errors.length) {
    toast(`部分文件解析失败（${errors.length} 个）：${errors[0]}`, 'err');
  }

  const firstStem = (sourceFiles[0] || '导入题库').replace(/\.[^.]+$/, '');
  const defaultTitle = sourceFiles.length > 1
    ? `${firstStem} 等 ${sourceFiles.length} 个文件`
    : firstStem;

  openImportPreview(combinedRawQuestions, {
    defaultTitle,
    sourceFiles,
    defaultAppend,
  });
}

function openImportPreview(rawQuestions, { defaultTitle = '导入题库', sourceFiles = [], defaultAppend = false } = {}) {
  let dedupEnabled = true;
  let prepared = pyJson('api_prepare_import', JSON.stringify(rawQuestions), defaultTitle, dedupEnabled);
  if (!prepared || !prepared.ok) {
    toast((prepared && prepared.error) || '导入预处理失败', 'err');
    return;
  }

  const { panel, close } = openModal('导入预览与质量诊断', { size: 'md' });
  const body = document.createElement('div');
  body.className = 'modal-body';

  // 题库名称输入
  const nameField = document.createElement('div');
  nameField.className = 'form-field';
  const nameLabel = document.createElement('label');
  nameLabel.className = 'form-label';
  nameLabel.textContent = '题库名称';
  const nameInput = document.createElement('input');
  nameInput.type = 'text';
  nameInput.className = 'form-input';
  nameInput.value = prepared.title || defaultTitle;
  nameInput.maxLength = 120;
  nameField.append(nameLabel, nameInput);
  body.appendChild(nameField);

  // 去重开关
  const checkRow = document.createElement('div');
  checkRow.className = 'preview-check-row';
  const checkLabel = document.createElement('label');
  checkLabel.className = 'preview-check-label';
  const dedupCheck = document.createElement('input');
  dedupCheck.type = 'checkbox';
  dedupCheck.checked = dedupEnabled;
  checkLabel.append(dedupCheck, document.createTextNode('自动合并并去除重复题（保留答案/解析更完整版本）'));
  const dedupInfo = document.createElement('span');
  dedupInfo.className = 'form-hint';
  checkRow.append(checkLabel, dedupInfo);
  body.appendChild(checkRow);

  // 动态统计与诊断容器
  const dynamicArea = document.createElement('div');
  body.appendChild(dynamicArea);
  panel.appendChild(body);

  const renderPreview = () => {
    dynamicArea.textContent = '';

    dedupInfo.textContent = prepared.removed_duplicates > 0
      ? `已移除 ${prepared.removed_duplicates} 道重复题`
      : '未发现重复题';

    // 题型 & 诊断徽章行
    const statsRow = document.createElement('div');
    statsRow.className = 'preview-stats-row';

    const totalBadge = document.createElement('span');
    totalBadge.className = 'badge';
    totalBadge.textContent = `共 ${prepared.total} 题`;
    statsRow.appendChild(totalBadge);

    for (const t of TYPE_ORDER) {
      const cnt = Number((prepared.type_counts && prepared.type_counts[t]) || 0);
      if (cnt <= 0) continue;
      const b = document.createElement('span');
      b.className = 'badge';
      b.textContent = `${TYPE_META[t].short} ${cnt}`;
      statsRow.appendChild(b);
    }

    const ds = prepared.diagnostic_summary || { errors: 0, warnings: 0 };
    if (ds.errors === 0 && ds.warnings === 0) {
      const okBadge = document.createElement('span');
      okBadge.className = 'badge ok';
      okBadge.textContent = '✓ 格式健康';
      statsRow.appendChild(okBadge);
    } else {
      if (ds.errors > 0) {
        const eb = document.createElement('span');
        eb.className = 'badge err';
        eb.textContent = `${ds.errors} 题存在异常`;
        statsRow.appendChild(eb);
      }
      if (ds.warnings > 0) {
        const wb = document.createElement('span');
        wb.className = 'badge warn';
        wb.textContent = `${ds.warnings} 题有警告`;
        statsRow.appendChild(wb);
      }
    }
    dynamicArea.appendChild(statsRow);

    // 诊断详情列表（仅显示 warning / error 项）
    const flagged = (prepared.diagnostics || []).filter((d) => d.severity !== 'ok');
    if (flagged.length > 0) {
      const diagBox = document.createElement('div');
      diagBox.className = 'diag-list';
      for (const item of flagged.slice(0, 50)) {
        const row = document.createElement('div');
        row.className = 'diag-item';
        const sev = document.createElement('span');
        sev.className = `badge ${item.severity === 'error' ? 'err' : 'warn'}`;
        sev.textContent = `第 ${item.id} 题`;
        const msg = document.createElement('span');
        msg.textContent = (item.messages || []).join('；');
        row.append(sev, msg);
        diagBox.appendChild(row);
      }
      if (flagged.length > 50) {
        const more = document.createElement('div');
        more.className = 'diag-item';
        more.textContent = `… 其余 ${flagged.length - 50} 条诊断已折叠，导入后可在统计面板中定位编辑。`;
        diagBox.appendChild(more);
      }
      dynamicArea.appendChild(diagBox);
    }

    // 题目抽样预览
    const sampleBox = document.createElement('div');
    sampleBox.className = 'sample-preview-box';
    const sampleHead = document.createElement('div');
    sampleHead.className = 'sample-preview-head';
    sampleHead.textContent = `前 ${Math.min(5, prepared.questions.length)} 题抽样预览`;
    sampleBox.appendChild(sampleHead);

    for (const q of prepared.questions.slice(0, 5)) {
      const item = document.createElement('div');
      item.className = 'sample-preview-item';
      const meta = TYPE_META[q.type] ? TYPE_META[q.type].short : q.type;
      const stem = String(q.text || '').replace(/\s+/g, ' ').trim();
      const shortStem = stem.length > 90 ? stem.slice(0, 90) + '…' : stem;
      item.textContent = `${q.id}. [${meta}] ${shortStem}`;
      sampleBox.appendChild(item);
    }
    dynamicArea.appendChild(sampleBox);
  };

  dedupCheck.addEventListener('change', () => {
    dedupEnabled = dedupCheck.checked;
    const next = pyJson('api_prepare_import', JSON.stringify(rawQuestions), nameInput.value.trim() || defaultTitle, dedupEnabled);
    if (next && next.ok) {
      prepared = next;
      renderPreview();
    }
  });

  renderPreview();

  const foot = document.createElement('div');
  foot.className = 'modal-foot';

  const cancelBtn = document.createElement('button');
  cancelBtn.type = 'button';
  cancelBtn.className = 'btn btn-ghost btn-compact';
  cancelBtn.textContent = '取消';
  cancelBtn.addEventListener('click', close);

  const confirmNewBtn = document.createElement('button');
  confirmNewBtn.type = 'button';
  confirmNewBtn.className = `btn btn-compact ${defaultAppend && S.activeBankId ? 'btn-ghost' : 'btn-primary'}`;
  confirmNewBtn.textContent = '确认导入并开始刷题';
  confirmNewBtn.addEventListener('click', async () => {
    const title = nameInput.value.trim() || defaultTitle;
    const saved = await BankStore.saveBank({
      title,
      questions: prepared.questions,
      sourceFiles,
    });
    close();
    await activateBank(saved, { silent: true });
    toast(`已导入「${saved.title}」（${saved.questions.length} 题）`, 'ok');
  });

  foot.appendChild(cancelBtn);

  if (S.activeBankId) {
    const appendBtn = document.createElement('button');
    appendBtn.type = 'button';
    appendBtn.className = `btn btn-compact ${defaultAppend ? 'btn-primary' : 'btn-ghost'}`;
    appendBtn.textContent = '追加到当前题库';
    appendBtn.addEventListener('click', async () => {
      const currentBank = await BankStore.getBank(S.activeBankId);
      if (!currentBank) {
        toast('未找到当前题库，已改为新建导入', 'err');
        confirmNewBtn.click();
        return;
      }
      const mergedRaw = [...(currentBank.questions || []), ...prepared.questions];
      const mergedPrep = pyJson('api_prepare_import', JSON.stringify(mergedRaw), currentBank.title, dedupEnabled);
      if (!mergedPrep || !mergedPrep.ok) {
        toast((mergedPrep && mergedPrep.error) || '合并题目失败', 'err');
        return;
      }
      const addedCount = mergedPrep.questions.length - (currentBank.questions || []).length;
      const updated = await BankStore.saveBank({
        ...currentBank,
        questions: mergedPrep.questions,
        sourceFiles: Array.from(new Set([...(currentBank.sourceFiles || []), ...sourceFiles])),
      });
      close();
      await activateBank(updated, { silent: true });
      toast(`已追加到「${updated.title}」，净新增 ${Math.max(0, addedCount)} 题（共 ${updated.questions.length} 题）`, 'ok');
    });
    foot.appendChild(appendBtn);
  }

  foot.appendChild(confirmNewBtn);
  panel.appendChild(foot);
}

function openPasteImportModal() {
  const { panel, close } = openModal('粘贴文本导入题库', { size: 'md' });
  const body = document.createElement('div');
  body.className = 'modal-body';

  const titleField = document.createElement('div');
  titleField.className = 'form-field';
  const titleLabel = document.createElement('label');
  titleLabel.className = 'form-label';
  titleLabel.textContent = '题库名称';
  const titleInput = document.createElement('input');
  titleInput.type = 'text';
  titleInput.className = 'form-input';
  titleInput.placeholder = '例如：操作系统期中复习';
  titleInput.value = '粘贴导入题库';
  titleField.append(titleLabel, titleInput);

  const textField = document.createElement('div');
  textField.className = 'form-field';
  const textLabel = document.createElement('label');
  textLabel.className = 'form-label';
  textLabel.textContent = '题库文本（支持标准题号、选项 A–H、答案与解析格式）';
  const textarea = document.createElement('textarea');
  textarea.className = 'form-textarea';
  textarea.rows = 10;
  textarea.placeholder = '1. 示例单选题题干\nA. 选项一\nB. 选项二\n答案：A\n解析：这里可写题目解析。';
  textField.append(textLabel, textarea);

  body.append(titleField, textField);
  panel.appendChild(body);

  const foot = document.createElement('div');
  foot.className = 'modal-foot';

  const cancelBtn = document.createElement('button');
  cancelBtn.type = 'button';
  cancelBtn.className = 'btn btn-ghost btn-compact';
  cancelBtn.textContent = '取消';
  cancelBtn.addEventListener('click', close);

  const parseBtn = document.createElement('button');
  parseBtn.type = 'button';
  parseBtn.className = 'btn btn-primary btn-compact';
  parseBtn.textContent = '本地解析并预览';
  parseBtn.addEventListener('click', async () => {
    const raw = textarea.value.trim();
    if (!raw) {
      toast('请先粘贴题库文本', 'err');
      textarea.focus();
      return;
    }
    const ready = await ensurePyodideReady();
    if (!ready) return;
    const title = titleInput.value.trim() || '粘贴导入题库';
    const parsed = pyJson('api_parse_text', raw, title, false);
    if (!parsed || !parsed.ok) {
      toast((parsed && parsed.error) || '未能识别题目', 'err');
      return;
    }
    close();
    openImportPreview(parsed.questions, { defaultTitle: parsed.title || title, sourceFiles: ['粘贴文本'] });
  });

  foot.append(cancelBtn, parseBtn);
  panel.appendChild(foot);
}

async function loadDemoSampleBank() {
  const ready = await ensurePyodideReady();
  if (!ready) return;
  const demo = pyJson('api_demo_sample_bank');
  if (!demo || !demo.ok) {
    toast('加载示例题库失败', 'err');
    return;
  }
  const existing = S.banks.find((b) => b.title === demo.title);
  const saved = await BankStore.saveBank({
    id: existing ? existing.id : undefined,
    createdAt: existing ? existing.createdAt : undefined,
    title: demo.title,
    questions: demo.questions,
    sourceFiles: ['内置体验示例'],
  });
  await activateBank(saved, { silent: true });
  toast('已加载 5 题全题型体验示例，开始体验吧！', 'ok');
}

/* ---------- 题库管理弹窗 ---------- */

async function openBankManager() {
  await refreshBankListUI();
  const { panel, close } = openModal('题库管理与本地导入', { size: 'md' });

  const body = document.createElement('div');
  body.className = 'modal-body';

  // 隐式文件选择器（新建 / 追加）
  const hiddenInput = document.createElement('input');
  hiddenInput.type = 'file';
  hiddenInput.accept = '.txt,.docx,.md,.json';
  hiddenInput.multiple = true;
  hiddenInput.hidden = true;
  let appendMode = false;
  hiddenInput.addEventListener('change', () => {
    const files = Array.from(hiddenInput.files || []);
    hiddenInput.value = '';
    if (!files.length) return;
    close();
    handleImportFiles(files, { defaultAppend: appendMode });
  });
  body.appendChild(hiddenInput);

  // 顶部操作栏
  const actionsRow = document.createElement('div');
  actionsRow.className = 'bank-manager-actions';

  const importBtn = document.createElement('button');
  importBtn.type = 'button';
  importBtn.className = 'btn btn-primary btn-compact';
  importBtn.textContent = '+ 导入新题库 (.docx/.txt/.md/.json)';
  importBtn.addEventListener('click', () => {
    appendMode = false;
    hiddenInput.click();
  });
  actionsRow.appendChild(importBtn);

  if (S.activeBankId) {
    const appendBtn = document.createElement('button');
    appendBtn.type = 'button';
    appendBtn.className = 'btn btn-ghost btn-compact';
    appendBtn.textContent = '追加文件到当前题库';
    appendBtn.addEventListener('click', () => {
      appendMode = true;
      hiddenInput.click();
    });
    actionsRow.appendChild(appendBtn);
  }

  const pasteBtn = document.createElement('button');
  pasteBtn.type = 'button';
  pasteBtn.className = 'btn btn-ghost btn-compact';
  pasteBtn.textContent = '粘贴文本导入';
  pasteBtn.addEventListener('click', () => {
    close();
    openPasteImportModal();
  });
  actionsRow.appendChild(pasteBtn);

  const demoBtn = document.createElement('button');
  demoBtn.type = 'button';
  demoBtn.className = 'btn btn-ghost btn-compact';
  demoBtn.textContent = '加载 5 题体验示例';
  demoBtn.addEventListener('click', () => {
    close();
    loadDemoSampleBank();
  });
  actionsRow.appendChild(demoBtn);

  body.appendChild(actionsRow);

  // 隐私与本地存储状态提示
  const privacyNote = document.createElement('div');
  privacyNote.className = 'privacy-badge';
  privacyNote.style.marginTop = '0';
  privacyNote.style.marginBottom = '14px';
  privacyNote.textContent = BankStore.isMemoryOnly()
    ? '当前处于隐私受限环境：题库暂存内存中（不上传服务器，刷新页面后需重新导入）。'
    : '纯浏览器 IndexedDB 本地持久化存储，题库与刷题记录绝不上传服务器。';
  body.appendChild(privacyNote);

  const listWrap = document.createElement('div');
  listWrap.className = 'bank-list';
  body.appendChild(listWrap);

  const renderBanks = async () => {
    await refreshBankListUI();
    listWrap.textContent = '';

    if (!S.banks.length) {
      const empty = document.createElement('p');
      empty.className = 'empty-state-msg';
      empty.style.textAlign = 'center';
      empty.textContent = '尚未保存任何本地题库，请点击上方按钮导入文件或体验示例。';
      listWrap.appendChild(empty);
      return;
    }

    for (const bank of S.banks) {
      const isActive = bank.id === S.activeBankId;
      const item = document.createElement('div');
      item.className = 'bank-item' + (isActive ? ' active' : '');

      const info = document.createElement('div');
      info.className = 'bank-item-info';
      info.addEventListener('click', async () => {
        close();
        await activateBank(bank);
      });

      const titleRow = document.createElement('div');
      titleRow.className = 'bank-item-title-row';
      const titleSpan = document.createElement('span');
      titleSpan.className = 'bank-item-title';
      titleSpan.textContent = bank.title;
      titleRow.appendChild(titleSpan);

      if (isActive) {
        const tag = document.createElement('span');
        tag.className = 'bank-active-tag';
        tag.textContent = '当前使用';
        titleRow.appendChild(tag);
      }

      const meta = document.createElement('div');
      meta.className = 'bank-item-meta';
      const count = Array.isArray(bank.questions) ? bank.questions.length : 0;
      const updated = formatDateTime(bank.updatedAt);
      meta.textContent = `${count} 道题${updated ? ` · 更新于 ${updated}` : ''}`;

      info.append(titleRow, meta);

      const btns = document.createElement('div');
      btns.className = 'bank-item-btns';

      if (!isActive) {
        const openBtn = document.createElement('button');
        openBtn.type = 'button';
        openBtn.className = 'btn-inline';
        openBtn.textContent = '切换';
        openBtn.addEventListener('click', async () => {
          close();
          await activateBank(bank);
        });
        btns.appendChild(openBtn);
      }

      const renameBtn = document.createElement('button');
      renameBtn.type = 'button';
      renameBtn.className = 'btn-inline';
      renameBtn.textContent = '重命名';
      renameBtn.addEventListener('click', async () => {
        const newName = await openRenameBankModal(bank);
        if (!newName || newName === bank.title) return;
        const updatedBank = await BankStore.saveBank({ ...bank, title: newName });
        if (updatedBank.id === S.activeBankId) {
          S.activeBankTitle = updatedBank.title;
        }
        await renderBanks();
        toast('题库名称已更新', 'ok');
      });

      const exportBtn = document.createElement('button');
      exportBtn.type = 'button';
      exportBtn.className = 'btn-inline';
      exportBtn.textContent = '导出 JSON';
      exportBtn.addEventListener('click', () => {
        const cleanQuestions = (bank.questions || []).map((q) => ({
          id: q.id,
          source_no: q.source_no != null ? q.source_no : null,
          type: q.type,
          text: q.text,
          options: q.options || {},
          answer: q.answer,
          explanation: q.explanation || '',
        }));
        const content = JSON.stringify(
          { title: bank.title, count: cleanQuestions.length, questions: cleanQuestions },
          null,
          2,
        );
        const safeName = String(bank.title || 'SuperReciteHelper').replace(/[\\/:*?"<>|]+/g, '_');
        triggerFileDownload(content, `${safeName}.json`, 'application/json;charset=utf-8');
        toast(`已导出「${bank.title}」JSON 备份`, 'ok');
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'btn-inline danger';
      delBtn.textContent = '删除';
      delBtn.addEventListener('click', async () => {
        const ok = await openConfirm({
          title: '删除本地题库',
          message: `确定要从浏览器删除题库「${bank.title}」（共 ${count} 题）吗？\n删除后需要重新导入原文件。`,
          confirmText: '确认删除',
          danger: true,
        });
        if (!ok) return;
        await BankStore.deleteBank(bank.id);
        await renderBanks();
        if (bank.id === S.activeBankId) {
          if (S.banks.length > 0) {
            await activateBank(S.banks[0], { silent: true });
          } else {
            safeLsRemove(ACTIVE_BANK_KEY);
            showWelcomeView();
          }
        }
        toast(`已删除题库「${bank.title}」`);
      });

      btns.append(renameBtn, exportBtn, delBtn);
      item.append(info, btns);
      listWrap.appendChild(item);
    }
  };

  await renderBanks();
  panel.appendChild(body);
}

/* ---------- 文件下载导出 ---------- */

function triggerFileDownload(content, filename, mime = 'text/plain;charset=utf-8') {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function exportQuestionsFromSession(scope, fmt) {
  if (!S.ready || !S.activeBankId) return;
  const res = pyJson('api_export_questions', scope, fmt, S.activeBankTitle);
  if (!res) return;
  if (!res.ok) {
    toast(res.error || '暂无可导出的题目', res.empty ? '' : 'err');
    return;
  }
  triggerFileDownload(res.content, res.filename, res.mime);
  toast(`已导出 ${res.count} 道题目：${res.filename}`, 'ok');
}

/* ---------- 统计、分题型掌握度与错题导出弹窗（零 innerHTML） ---------- */

function sortStatsRows(rows, mode) {
  const copy = rows.slice();
  if (mode === 'errors') {
    copy.sort((a, b) => b.errors - a.errors || b.attempts - a.attempts || a.id - b.id);
  } else if (mode === 'error_rate') {
    copy.sort((a, b) => b.error_rate - a.error_rate || b.attempts - a.attempts || a.id - b.id);
  } else if (mode === 'id') {
    copy.sort((a, b) => a.id - b.id);
  } else {
    copy.sort((a, b) => b.attempts - a.attempts || b.errors - a.errors || a.id - b.id);
  }
  return copy;
}

function openStats() {
  if (!S.ready || !S.activeBankId) return;
  const initialData = pyJson('api_stats', '', '', '');
  if (!initialData) return;

  const { panel, close: closeStats } = openModal(`统计与错题 — ${S.activeBankTitle}`);

  const body = document.createElement('div');
  body.className = 'modal-body no-pad';

  // 1. 顶部指标条
  const metricsStrip = document.createElement('div');
  metricsStrip.className = 'metrics-strip';
  body.appendChild(metricsStrip);

  const dupBanner = document.createElement('div');
  dupBanner.className = 'modal-summary dup';
  dupBanner.hidden = true;
  body.appendChild(dupBanner);

  // 2. 分题型掌握度进度条
  const masterySection = document.createElement('div');
  masterySection.className = 'mastery-section';
  const masteryTitle = document.createElement('div');
  masteryTitle.className = 'mastery-title';
  masteryTitle.textContent = '分题型掌握进度（无错或连续答对 ≥ 3 次计为已掌握）';
  const masteryGrid = document.createElement('div');
  masteryGrid.className = 'mastery-grid';
  masterySection.append(masteryTitle, masteryGrid);
  body.appendChild(masterySection);

  // 3. 错题本 / 题库导出栏
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  const exportLabel = document.createElement('span');
  exportLabel.className = 'export-bar-label';
  exportLabel.textContent = '导出错题本 / 题库：';
  const exportBtns = document.createElement('div');
  exportBtns.className = 'export-btns';

  const exportConfigs = [
    ['导出错题 (.md)', 'wrong', 'md'],
    ['导出错题 (.txt)', 'wrong', 'txt'],
    ['导出错题 (.json)', 'wrong', 'json'],
    ['导出全库 (.json)', 'all', 'json'],
  ];
  for (const [label, scope, fmt] of exportConfigs) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'btn-inline';
    b.textContent = label;
    b.addEventListener('click', () => exportQuestionsFromSession(scope, fmt));
    exportBtns.appendChild(b);
  }
  exportBar.append(exportLabel, exportBtns);
  body.appendChild(exportBar);

  // 4. 搜索、筛选与排序控件
  const controls = document.createElement('div');
  controls.className = 'modal-controls';

  const searchInput = document.createElement('input');
  searchInput.type = 'search';
  searchInput.className = 'stats-search';
  searchInput.placeholder = '搜索题干、题号或答案…';
  searchInput.setAttribute('aria-label', '搜索题目');

  const typeSelect = document.createElement('select');
  typeSelect.setAttribute('aria-label', '按题型筛选统计');
  const allTypeOpt = document.createElement('option');
  allTypeOpt.value = '';
  allTypeOpt.textContent = '全部题型';
  typeSelect.appendChild(allTypeOpt);
  for (const t of TYPE_ORDER) {
    const opt = document.createElement('option');
    opt.value = t;
    opt.textContent = TYPE_META[t].label;
    typeSelect.appendChild(opt);
  }

  const statusSelect = document.createElement('select');
  statusSelect.setAttribute('aria-label', '按状态筛选统计');
  const statusOptions = [
    ['', '全部状态'],
    ['wrong', '仅看错题'],
    ['attempted', '仅看已作答'],
    ['unseen', '仅看未做'],
    ['mastered', '已掌握'],
  ];
  for (const [val, txt] of statusOptions) {
    const opt = document.createElement('option');
    opt.value = val;
    opt.textContent = txt;
    statusSelect.appendChild(opt);
  }

  const sortSelect = document.createElement('select');
  sortSelect.setAttribute('aria-label', '统计排序方式');
  const sortOptions = [
    ['id', '按题号'],
    ['errors', '按错误次数'],
    ['error_rate', '按错误率'],
    ['attempts', '按作答次数'],
  ];
  for (const [val, txt] of sortOptions) {
    const opt = document.createElement('option');
    opt.value = val;
    opt.textContent = txt;
    sortSelect.appendChild(opt);
  }

  controls.append(searchInput, typeSelect, statusSelect, sortSelect);
  body.appendChild(controls);

  // 5. 响应式统计表（移动端自动转为卡片流）
  const table = document.createElement('table');
  table.className = 'stats-table';

  const colNames = ['排名', '题号', '题型', '作答', '错误', '错误率', '题干预览'];
  const thead = document.createElement('thead');
  const headRow = document.createElement('tr');
  for (const name of colNames) {
    const th = document.createElement('th');
    th.textContent = name;
    if (name !== '题干预览') th.className = 'c';
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  const tbody = document.createElement('tbody');
  table.append(thead, tbody);
  body.appendChild(table);
  panel.appendChild(body);

  const renderSummaryAndMastery = (data) => {
    const s = data.summary || {};
    metricsStrip.textContent = '';
    const metrics = [
      ['总题数', String(s.total || 0), ''],
      ['已作答', String(s.attempted || 0), ''],
      ['已掌握', String(s.mastered || 0), 'ok'],
      ['历史错题', String(s.wrong_count || 0), s.wrong_count > 0 ? 'err' : ''],
      ['总正确率', `${Number(s.accuracy || 0).toFixed(1)}%`, s.attempts > 0 && s.accuracy >= 80 ? 'ok' : ''],
    ];
    for (const [lbl, val, cls] of metrics) {
      const cell = document.createElement('div');
      cell.className = 'metric-cell';
      const vNode = document.createElement('div');
      vNode.className = 'metric-val' + (cls ? ` ${cls}` : '');
      vNode.textContent = val;
      const lNode = document.createElement('div');
      lNode.className = 'metric-lbl';
      lNode.textContent = lbl;
      cell.append(vNode, lNode);
      metricsStrip.appendChild(cell);
    }

    if (data.duplicate_groups > 0) {
      dupBanner.hidden = false;
      dupBanner.textContent =
        `重复题检测：${data.duplicate_groups} 组（共 ${data.duplicate_questions} 题），加权抽题时会自动规避短时间重复同组。`;
    } else {
      dupBanner.hidden = true;
    }

    masteryGrid.textContent = '';
    const breakdown = data.type_breakdown || [];
    masterySection.hidden = breakdown.length === 0;
    for (const b of breakdown) {
      const card = document.createElement('div');
      card.className = 'mastery-card';

      const head = document.createElement('div');
      head.className = 'mastery-card-head';
      const nameNode = document.createElement('span');
      nameNode.className = 'mastery-card-name';
      nameNode.textContent = b.label;
      const statNode = document.createElement('span');
      statNode.className = 'mastery-card-stat';
      statNode.textContent = `${b.mastered}/${b.total} (${Math.round(b.mastery_pct)}%)`;
      head.append(nameNode, statNode);

      const track = document.createElement('div');
      track.className = 'progress-track';
      track.setAttribute('role', 'progressbar');
      track.setAttribute('aria-label', `${b.label}掌握度`);
      track.setAttribute('aria-valuemin', '0');
      track.setAttribute('aria-valuemax', '100');
      track.setAttribute('aria-valuenow', String(Math.round(b.mastery_pct)));

      const fill = document.createElement('div');
      fill.className = 'progress-fill' + (b.mastery_pct >= 100 ? ' done' : '');
      fill.style.width = `${Math.max(0, Math.min(100, b.mastery_pct))}%`;
      track.appendChild(fill);

      card.append(head, track);
      masteryGrid.appendChild(card);
    }
  };

  const renderTable = () => {
    const data = pyJson('api_stats', searchInput.value.trim(), typeSelect.value, statusSelect.value);
    if (!data) return;
    renderSummaryAndMastery(data);

    const rows = sortStatsRows(data.rows || [], sortSelect.value);
    tbody.textContent = '';

    if (!rows.length) {
      const tr = document.createElement('tr');
      tr.className = 'empty-row';
      const td = document.createElement('td');
      td.colSpan = colNames.length;
      td.className = 'table-empty-cell';
      td.textContent = '当前筛选条件下没有匹配的题目。';
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }

    rows.forEach((row, index) => {
      const tr = document.createElement('tr');
      tr.className = 'clickable';
      tr.tabIndex = 0;

      // 1. 排名
      const tdRank = document.createElement('td');
      tdRank.className = 'c col-rank';
      tdRank.textContent = `#${index + 1}`;

      // 2. 题号
      const tdId = document.createElement('td');
      tdId.className = 'c col-qid';
      tdId.textContent = `第 ${row.id} 题`;

      // 3. 题型
      const tdType = document.createElement('td');
      tdType.className = 'c col-type';
      tdType.textContent = row.type_short || row.type_label || row.type;

      // 4. 作答次数
      const tdAttempts = document.createElement('td');
      tdAttempts.className = 'c col-attempts';
      tdAttempts.textContent = String(row.attempts);

      // 5. 错误次数（纯 textContent，绝不使用 innerHTML）
      const tdErrors = document.createElement('td');
      tdErrors.className = 'c col-errors';
      const errSpan = document.createElement('span');
      if (row.errors > 0) errSpan.className = 'rate-bad';
      errSpan.textContent = String(row.errors);
      tdErrors.appendChild(errSpan);

      // 6. 错误率
      const tdRate = document.createElement('td');
      tdRate.className = 'c col-rate';
      const rateSpan = document.createElement('span');
      if (row.error_rate >= 50) rateSpan.className = 'rate-bad';
      else if (row.error_rate > 0) rateSpan.className = 'rate-warn';
      else if (row.attempts > 0) rateSpan.className = 'rate-ok';
      rateSpan.textContent = `${Number(row.error_rate || 0).toFixed(0)}%`;
      tdRate.appendChild(rateSpan);

      // 7. 题干预览
      const tdPreview = document.createElement('td');
      tdPreview.className = 'preview-cell col-preview';
      const rawText = String(row.text || '');
      tdPreview.textContent = rawText.length > 95 ? rawText.slice(0, 95) + '…' : rawText;

      tr.append(tdRank, tdId, tdType, tdAttempts, tdErrors, tdRate, tdPreview);

      const openRow = () => openDetail(row.id, {
        onJump: () => closeStats(),
        onUpdated: () => renderTable(),
      });
      tr.addEventListener('click', openRow);
      tr.addEventListener('keydown', (event) => {
        if (event.key === 'Enter' || event.key === ' ') {
          event.preventDefault();
          openRow();
        }
      });
      tbody.appendChild(tr);
    });
  };

  searchInput.addEventListener('input', renderTable);
  typeSelect.addEventListener('change', renderTable);
  statusSelect.addEventListener('change', renderTable);
  sortSelect.addEventListener('change', renderTable);

  renderSummaryAndMastery(initialData);
  renderTable();
}

/* ---------- 题目详情弹窗 ---------- */

function openDetail(qid, { onJump = null, onUpdated = null } = {}) {
  const data = pyJson('api_detail', String(qid));
  if (!data) {
    toast('未找到该题详情', 'err');
    return;
  }

  const { panel, close } = openModal(`题目详情 · 第 ${data.id} 题`, { size: 'md' });

  const meta = document.createElement('div');
  meta.className = 'detail-meta';
  const r = data.record || { attempts: 0, errors: 0, streak: 0 };
  const rate = r.attempts > 0 ? ((r.errors / r.attempts) * 100).toFixed(0) : '0';
  meta.textContent =
    `题型：${data.type_label} · 作答 ${r.attempts} 次 · 错误 ${r.errors} 次 · 错误率 ${rate}%` +
    (r.streak >= 2 ? ` · 连对 ${r.streak} 次` : '') +
    (data.edited ? ' · 已手动编辑' : '');
  panel.appendChild(meta);

  const body = document.createElement('div');
  body.className = 'modal-body';

  const makeSection = (title, text, isAnswer = false) => {
    const sec = document.createElement('div');
    sec.className = 'detail-section';
    const h = document.createElement('div');
    h.className = 'detail-section-title';
    h.textContent = title;
    const content = document.createElement('div');
    content.className = isAnswer ? 'detail-answer-box' : 'detail-text';
    content.textContent = text;
    sec.append(h, content);
    return sec;
  };

  body.appendChild(makeSection('题干', data.text || ''));

  if (Array.isArray(data.options) && data.options.length > 0) {
    const optsText = data.options.map((o) => `${o.key}. ${o.text}`).join('\n');
    body.appendChild(makeSection('选项', optsText));
  }

  body.appendChild(makeSection('标准答案', data.answer || '（暂无标准答案）', true));

  if (data.explanation) {
    body.appendChild(makeSection('题目解析', data.explanation));
  }

  panel.appendChild(body);

  const foot = document.createElement('div');
  foot.className = 'modal-foot';

  const editBtn = document.createElement('button');
  editBtn.type = 'button';
  editBtn.className = 'btn btn-ghost btn-compact';
  editBtn.textContent = '编辑本题';
  editBtn.addEventListener('click', () => {
    close();
    openQuestionEditor(data.id, { onUpdated });
  });

  const jumpBtn = document.createElement('button');
  jumpBtn.type = 'button';
  jumpBtn.className = 'btn btn-primary btn-compact';
  jumpBtn.textContent = '跳转练习本题';
  jumpBtn.addEventListener('click', () => {
    close();
    if (typeof onJump === 'function') onJump();
    jumpToQuestion(data.id);
  });

  const closeFooterBtn = document.createElement('button');
  closeFooterBtn.type = 'button';
  closeFooterBtn.className = 'btn btn-ghost btn-compact';
  closeFooterBtn.textContent = '关闭';
  closeFooterBtn.addEventListener('click', close);

  foot.append(editBtn, jumpBtn, closeFooterBtn);
  panel.appendChild(foot);
}

/* ---------- 浏览器内题目编辑器弹窗 ---------- */

function openQuestionEditor(qid, { onUpdated = null } = {}) {
  const detail = pyJson('api_detail', String(qid));
  if (!detail) {
    toast('未找到可编辑的题目', 'err');
    return;
  }

  const { panel, close } = openModal(`编辑题目 · 第 ${detail.id} 题`, { size: 'md' });
  const body = document.createElement('div');
  body.className = 'modal-body';

  const errorBox = document.createElement('div');
  errorBox.className = 'form-error';
  errorBox.hidden = true;
  body.appendChild(errorBox);

  // 题型
  const typeField = document.createElement('div');
  typeField.className = 'form-field';
  const typeLabel = document.createElement('label');
  typeLabel.className = 'form-label';
  typeLabel.textContent = '题型';
  const typeSelect = document.createElement('select');
  typeSelect.className = 'form-select';
  for (const t of TYPE_ORDER) {
    const opt = document.createElement('option');
    opt.value = t;
    opt.textContent = TYPE_META[t].label;
    if (t === detail.type) opt.selected = true;
    typeSelect.appendChild(opt);
  }
  typeField.append(typeLabel, typeSelect);
  body.appendChild(typeField);

  // 题干
  const stemField = document.createElement('div');
  stemField.className = 'form-field';
  const stemLabel = document.createElement('label');
  stemLabel.className = 'form-label';
  stemLabel.textContent = '题干内容';
  const stemInput = document.createElement('textarea');
  stemInput.className = 'form-textarea';
  stemInput.rows = 4;
  stemInput.value = detail.text || '';
  stemField.append(stemLabel, stemInput);
  body.appendChild(stemField);

  // 选项（仅客观题展示）
  const optField = document.createElement('div');
  optField.className = 'form-field';
  const optLabel = document.createElement('label');
  optLabel.className = 'form-label';
  optLabel.textContent = '选项（每行一个，格式如 A: 选项内容）';
  const optInput = document.createElement('textarea');
  optInput.className = 'form-textarea';
  optInput.rows = 4;
  optInput.value = detail.options_text || '';
  optInput.placeholder = 'A: 选项一\nB: 选项二\nC: 选项三\nD: 选项四';
  optField.append(optLabel, optInput);
  body.appendChild(optField);

  // 答案
  const ansField = document.createElement('div');
  ansField.className = 'form-field';
  const ansLabel = document.createElement('label');
  ansLabel.className = 'form-label';
  const ansInput = document.createElement('textarea');
  ansInput.className = 'form-textarea';
  ansInput.rows = 3;
  ansInput.value = detail.answer || '';
  const ansHint = document.createElement('div');
  ansHint.className = 'form-hint';
  ansField.append(ansLabel, ansInput, ansHint);
  body.appendChild(ansField);

  // 解析
  const expField = document.createElement('div');
  expField.className = 'form-field';
  const expLabel = document.createElement('label');
  expLabel.className = 'form-label';
  expLabel.textContent = '题目解析（选填）';
  const expInput = document.createElement('textarea');
  expInput.className = 'form-textarea';
  expInput.rows = 3;
  expInput.value = detail.explanation || '';
  expInput.placeholder = '提交或显示答案后展示的解析说明…';
  expField.append(expLabel, expInput);
  body.appendChild(expField);

  const syncEditorTypeFields = () => {
    const t = typeSelect.value;
    const isObj = OBJECTIVE_TYPES.has(t);
    optField.hidden = !isObj;
    if (t === 'judge' && !optInput.value.trim()) {
      optInput.value = 'A: 正确\nB: 错误';
    }
    if (t === 'single' || t === 'judge') {
      ansLabel.textContent = '标准答案（输入 1 个选项字母）';
      ansHint.textContent = '示例：A 或 B';
      ansInput.rows = 2;
    } else if (t === 'multi') {
      ansLabel.textContent = '标准答案（输入多个选项字母）';
      ansHint.textContent = '示例：ACD（自动去重并排序）';
      ansInput.rows = 2;
    } else {
      ansLabel.textContent = '参考答案';
      ansHint.textContent = t === 'blank' ? '多空可用分号或（1）...；（2）... 分隔' : '可填写多行参考要点';
      ansInput.rows = 4;
    }
  };

  typeSelect.addEventListener('change', syncEditorTypeFields);
  syncEditorTypeFields();

  panel.appendChild(body);

  const foot = document.createElement('div');
  foot.className = 'modal-foot';

  const delBtn = document.createElement('button');
  delBtn.type = 'button';
  delBtn.className = 'btn btn-ghost btn-danger btn-compact';
  delBtn.textContent = '删除本题';
  delBtn.addEventListener('click', async () => {
    const confirmed = await openConfirm({
      title: '删除题目',
      message: `确定要从当前题库永久删除第 ${detail.id} 题吗？`,
      confirmText: '确认删除',
      danger: true,
    });
    if (!confirmed) return;

    const res = pyJson('api_delete_question', String(detail.id));
    if (!res || !res.ok) {
      toast((res && res.error) || '删除题目失败', 'err');
      return;
    }

    const bank = await BankStore.getBank(S.activeBankId);
    if (bank) {
      await BankStore.saveBank({ ...bank, questions: res.questions });
      await refreshBankListUI();
    }

    S.total = res.total;
    S.typeCounts = res.type_counts || {};
    rebuildFilterTypeOptions(S.typeCounts);
    updateHeader();
    close();
    if (typeof onUpdated === 'function') onUpdated();

    if (res.total === 0) {
      showEmptyPracticeState('当前题库已无剩余题目，请导入新的题库。', false);
    } else if (res.was_current) {
      nextQuestion();
    }
    toast(`已删除第 ${detail.id} 题`, 'ok');
  });

  const spacer = document.createElement('div');
  spacer.className = 'spacer';

  const cancelBtn = document.createElement('button');
  cancelBtn.type = 'button';
  cancelBtn.className = 'btn btn-ghost btn-compact';
  cancelBtn.textContent = '取消';
  cancelBtn.addEventListener('click', close);

  const saveBtn = document.createElement('button');
  saveBtn.type = 'button';
  saveBtn.className = 'btn btn-primary btn-compact';
  saveBtn.textContent = '保存修改';
  saveBtn.addEventListener('click', async () => {
    errorBox.hidden = true;
    const payload = {
      type: typeSelect.value,
      text: stemInput.value,
      options_text: OBJECTIVE_TYPES.has(typeSelect.value) ? optInput.value : '',
      answer_text: ansInput.value,
      explanation: expInput.value,
    };

    const res = pyJson('api_edit_question', String(detail.id), JSON.stringify(payload));
    if (!res || !res.ok) {
      errorBox.textContent = (res && res.error) || '保存失败，请检查输入格式。';
      errorBox.hidden = false;
      return;
    }

    const bank = await BankStore.getBank(S.activeBankId);
    if (bank) {
      await BankStore.saveBank({ ...bank, questions: res.questions });
      await refreshBankListUI();
    }

    S.typeCounts = res.type_counts || S.typeCounts;
    rebuildFilterTypeOptions(S.typeCounts);
    if (res.is_current && res.question) {
      applyPickedQuestion(res.question);
    } else {
      updateHeader();
    }

    close();
    if (typeof onUpdated === 'function') onUpdated();
    toast('题目修改已保存（已持久化到本地）', 'ok');
  });

  foot.append(delBtn, spacer, cancelBtn, saveBtn);
  panel.appendChild(foot);
}

/* ---------- 键盘快捷键（严防劫持 Ctrl/Cmd/Alt 与表单/按钮焦点） ---------- */

function normalizeKeyChar(ch) {
  const code = ch.codePointAt(0);
  if (code >= 0xff21 && code <= 0xff3a) return String.fromCharCode(code - 0xfee0);
  if (code >= 0xff41 && code <= 0xff5a) return String.fromCharCode(code - 0xfee0);
  return ch.toUpperCase();
}

function isEditableTarget(target) {
  if (!target || !(target instanceof Element)) return false;
  const tag = target.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true;
  if (target.isContentEditable) return true;
  return Boolean(target.closest('[contenteditable="true"]'));
}

function isNonQuizFocusedControl(active) {
  if (!active || !(active instanceof Element)) return false;
  const tag = active.tagName;
  if (tag === 'A' || tag === 'SELECT' || tag === 'INPUT' || tag === 'TEXTAREA') return true;
  if (tag === 'BUTTON' && !active.classList.contains('option-btn')) return true;
  return false;
}

function onEnter() {
  if (!S.ready || !S.activeBankId) return;
  if (!S.current) {
    nextQuestion();
    return;
  }
  if (S.submitted) {
    nextQuestion();
    return;
  }
  if (OBJECTIVE_TYPES.has(S.current.type)) {
    submitObjective();
    return;
  }
  if (!S.revealed) {
    revealAnswer();
  } else {
    toast('请按 T（答对）或 F（答错）完成自评。');
  }
}

document.addEventListener('keydown', (event) => {
  // 弹窗开启时仅响应 Escape，绝不穿透到刷题区
  if (hasModal()) {
    if (event.key === 'Escape') {
      event.preventDefault();
      closeTopModal();
    }
    return;
  }

  // 绝不劫持浏览器修饰快捷键（Ctrl+F、Ctrl+C、Cmd+A、Alt+...）
  if (event.ctrlKey || event.metaKey || event.altKey) return;

  // 绝不劫持输入控件内的按键
  if (isEditableTarget(event.target)) return;

  if (!S.ready || !S.activeBankId) return;

  if (event.key === 'Enter') {
    // 若焦点位于非选项的按钮、链接或下拉框上，放行浏览器原生 Enter 激活
    if (isNonQuizFocusedControl(document.activeElement)) return;
    event.preventDefault();
    onEnter();
    return;
  }

  if (!S.current || event.key.length !== 1) return;

  const ch = normalizeKeyChar(event.key);
  const type = S.current.type;

  if (OBJECTIVE_TYPES.has(type) && !S.submitted && /^[A-Z]$/.test(ch) && S.current.options && S.current.options[ch]) {
    toggleOption(ch);
    return;
  }

  if ((type === 'blank' || type === 'short') && S.revealed && !S.submitted) {
    if (ch === 'T' || ch === 'Y' || ch === '对') {
      selfEval(true);
    } else if (ch === 'F' || ch === 'N' || ch === '错') {
      selfEval(false);
    }
  }
});

/* ---------- 拖拽区与交互事件绑定 ---------- */

function bindDropzone(zoneEl, inputEl) {
  zoneEl.addEventListener('click', () => inputEl.click());
  zoneEl.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      inputEl.click();
    }
  });

  ['dragenter', 'dragover'].forEach((evName) => {
    zoneEl.addEventListener(evName, (event) => {
      event.preventDefault();
      zoneEl.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach((evName) => {
    zoneEl.addEventListener(evName, (event) => {
      event.preventDefault();
      zoneEl.classList.remove('dragover');
    });
  });

  zoneEl.addEventListener('drop', (event) => {
    const dt = event.dataTransfer;
    if (dt && dt.files && dt.files.length > 0) {
      handleImportFiles(dt.files);
    }
  });

  inputEl.addEventListener('change', () => {
    const files = Array.from(inputEl.files || []);
    inputEl.value = '';
    if (files.length > 0) {
      handleImportFiles(files);
    }
  });
}

bindDropzone(el.welcomeDropzone, el.welcomeFileInput);

el.demoBtn.addEventListener('click', loadDemoSampleBank);
el.pasteImportBtn.addEventListener('click', openPasteImportModal);
el.banksBtn.addEventListener('click', openBankManager);

el.bankSelect.addEventListener('change', async () => {
  const bank = await BankStore.getBank(el.bankSelect.value);
  if (bank) await activateBank(bank);
});

for (const btn of document.querySelectorAll('.seg-btn[data-scope]')) {
  btn.addEventListener('click', () => {
    applyFilterChange(btn.dataset.scope, S.typeFilter, S.orderMode);
  });
}

el.filterType.addEventListener('change', () => {
  applyFilterChange(S.filterMode, el.filterType.value, S.orderMode);
});

el.orderToggle.addEventListener('click', () => {
  const nextOrder = S.orderMode === 'sequential' ? 'weighted' : 'sequential';
  applyFilterChange(S.filterMode, S.typeFilter, nextOrder);
});

el.emptyResetFilterBtn.addEventListener('click', () => {
  applyFilterChange('all', '', S.orderMode);
});

el.editQBtn.addEventListener('click', () => {
  if (S.current) openQuestionEditor(S.current.id);
});

el.nextBtn.addEventListener('click', nextQuestion);
el.submitBtn.addEventListener('click', () => {
  if (!S.current || S.submitted) return;
  onEnter();
});
el.statsBtn.addEventListener('click', openStats);
el.resetBtn.addEventListener('click', resetCurrentBankRecords);

/* ---------- 启动入口 ---------- */

async function boot() {
  initThemeAndFont();
  await BankStore.init();
  await refreshBankListUI();

  const savedActiveId = safeLsGet(ACTIVE_BANK_KEY);
  const initialBank =
    S.banks.find((b) => b.id === savedActiveId) ||
    (S.banks.length > 0 ? S.banks[0] : null);

  if (initialBank) {
    await activateBank(initialBank, { silent: true });
  } else {
    showWelcomeView();
  }

  // 非阻塞后台引导 Pyodide；若已打开本地保存的题库，就绪后自动激活
  startPyodideBoot()
    .then(async () => {
      if (S.activeBankId) {
        const bank = await BankStore.getBank(S.activeBankId);
        if (bank) {
          await activateBank(bank, { silent: true });
        }
      }
    })
    .catch((err) => {
      console.warn('后台加载 Pyodide 失败（用户可点击重试）：', err);
    });
}

boot();
