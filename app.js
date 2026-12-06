/* ==========================================================================
   EXPRESS UPSC — Application Engine
   Handles Multi-Edition Archive, Prelims/Mains Breakdown, MCQ Test Simulator,
   Mains Answer Writing Studio, Persistent Local Storage, and Google Drive Sync
   ========================================================================== */

(() => {
  'use strict';

  const STORAGE_KEY = 'express_upsc_store_v1';
  const SETTINGS_KEY = 'express_upsc_settings_v1';
  const THEME_KEY = 'express_upsc_theme_v1';

  const GAS_CODE = `// Hardened Google Apps Script — Paste at https://script.new & Deploy as Web App
// Security: Fail-closed 16+ char SECRET_KEY, POST-only (no secret in URL), schema + size validation, formula-injection escaping
const FOLDER_NAME = 'UPSC_Express_Responses';
const SHEET_NAME = 'UPSC_Express_Master_Log';
const MAX_PAYLOAD_BYTES = 2 * 1024 * 1024;
const MIN_SECRET_LEN = 16;
const SECRET_KEY = ''; // Recommended: set SECRET_KEY in Project Settings -> Script Properties instead

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function getConfiguredSecret_() {
  return ((PropertiesService.getScriptProperties().getProperty('SECRET_KEY') || '') || SECRET_KEY || '').trim();
}
function timingSafeEqual_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string') return false;
  const maxLen = Math.max(a.length, b.length);
  let diff = a.length ^ b.length;
  for (let i = 0; i < maxLen; i++) diff |= ((i < a.length ? a.charCodeAt(i) : 0) ^ (i < b.length ? b.charCodeAt(i) : 0));
  return diff === 0;
}
function isAuthorized_(provided) {
  const configured = getConfiguredSecret_();
  if (!configured || configured.length < MIN_SECRET_LEN) return false;
  if (typeof provided !== 'string' || provided.length < MIN_SECRET_LEN) return false;
  return timingSafeEqual_(configured, provided.trim());
}
function safeCell_(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const s = String(val);
  return /^[=+\\-@\\t\\r]/.test(s) ? "'" + s : s;
}
function isValidStore_(s) {
  return Boolean(s && typeof s === 'object' && !Array.isArray(s) && Array.isArray(s.prelimsAttempts) && Array.isArray(s.mainsResponses));
}
function getOrCreateFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
function getOrCreateBackupFile_(folder) {
  const it = folder.getFilesByName('responses_store.json');
  if (it.hasNext()) return it.next();
  return folder.createFile('responses_store.json', JSON.stringify({ prelimsAttempts: [], mainsResponses: [], mainsDrafts: {}, revisedPrelims: {} }, null, 2), MimeType.PLAIN_TEXT);
}
function getOrCreateSheet_(folder) {
  const it = folder.getFilesByName(SHEET_NAME);
  if (it.hasNext()) return SpreadsheetApp.open(it.next());
  const ss = SpreadsheetApp.create(SHEET_NAME);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file); DriveApp.getRootFolder().removeFile(file);
  const ps = ss.getActiveSheet(); ps.setName('Prelims_Attempts');
  ps.appendRow(['Timestamp', 'Edition Date', 'Mode', 'Score', 'Max Score', 'Correct', 'Wrong', 'Unattempted', 'Accuracy %', 'Time (s)']);
  const ms = ss.insertSheet('Mains_Answers');
  ms.appendRow(['Timestamp', 'Edition Date', 'Question ID', 'GS Paper', 'Marks', 'Word Count', 'Self Score', 'Time (s)', 'Answer Text', 'Self Notes']);
  return ss;
}
function doGet() { return jsonResponse_({ ok: false, error: 'Method not allowed' }); }
function doPost(e) {
  try {
    if (!e || !e.postData || typeof e.postData.contents !== 'string') return jsonResponse_({ ok: false, error: 'Invalid request' });
    if (e.postData.contents.length > MAX_PAYLOAD_BYTES) return jsonResponse_({ ok: false, error: 'Payload too large' });
    const body = JSON.parse(e.postData.contents);
    if (!body || !isAuthorized_(body.secret)) return jsonResponse_({ ok: false, error: 'Unauthorized' });
    const action = body.action || 'push';
    const folder = getOrCreateFolder_();
    const file = getOrCreateBackupFile_(folder);
    if (action === 'pull') {
      return jsonResponse_({ ok: true, store: JSON.parse(file.getBlob().getDataAsString() || '{}') });
    }
    if (action === 'push') {
      if (!isValidStore_(body.store)) return jsonResponse_({ ok: false, error: 'Invalid payload schema' });
      const existing = JSON.parse(file.getBlob().getDataAsString() || '{}');
      const existingCount = (existing.prelimsAttempts?.length || 0) + (existing.mainsResponses?.length || 0);
      const incomingCount = body.store.prelimsAttempts.length + body.store.mainsResponses.length;
      if (existingCount > 0 && incomingCount === 0 && body.allowEmpty !== true) {
        return jsonResponse_({ ok: false, error: 'Refused empty overwrite of existing Drive data. Pull first.' });
      }
      file.setContent(JSON.stringify({
        prelimsAttempts: body.store.prelimsAttempts,
        mainsResponses: body.store.mainsResponses,
        mainsDrafts: body.store.mainsDrafts || {},
        revisedPrelims: body.store.revisedPrelims || {}
      }, null, 2));
      if (body.event && typeof body.event === 'object') {
        const ss = getOrCreateSheet_(folder);
        if (body.event.type === 'prelims' && body.event.payload) {
          const a = body.event.payload;
          ss.getSheetByName('Prelims_Attempts').appendRow([safeCell_(a.submittedAt), safeCell_(a.editionDate), safeCell_(a.mode), safeCell_(a.score), safeCell_(a.maxScore), safeCell_(a.correct), safeCell_(a.wrong), safeCell_(a.unattempted), safeCell_(a.accuracy), safeCell_(a.timeTakenSec)]);
        } else if (body.event.type === 'mains' && body.event.payload) {
          const m = body.event.payload;
          ss.getSheetByName('Mains_Answers').appendRow([safeCell_(m.savedAt), safeCell_(m.editionDate), safeCell_(m.questionId), safeCell_(m.gs), safeCell_(m.marks), safeCell_(m.wordCount), safeCell_(m.selfScore), safeCell_(m.timeSpentSec || 0), safeCell_(m.answerText), safeCell_(m.selfNotes)]);
        }
      }
      return jsonResponse_({ ok: true, syncedAt: new Date().toISOString() });
    }
    return jsonResponse_({ ok: false, error: 'Unsupported action' });
  } catch (_err) {
    return jsonResponse_({ ok: false, error: 'Request failed' });
  }
}`;

  const state = {
    manifest: null,
    edition: null,
    currentDate: null,
    activeTab: 'overview',

    // Filter state
    prelimsSubject: 'All',
    prelimsQuery: '',
    mainsGs: 'All',
    responsesFilter: 'all',
    responsesDateFilter: 'all',

    // Prelims Quiz runtime state
    quiz: {
      mode: 'exam', // 'exam' | 'practice'
      currentIdx: 0,
      answers: {}, // { [qId]: optionIndex }
      flagged: {}, // { [qId]: true }
      revealed: {}, // for practice mode { [qId]: true }
      submitted: false,
      lastResult: null,
      secondsElapsed: 0,
      timerId: null
    },

    // Mains Studio runtime state
    mainsStudio: {
      selectedId: null,
      showModel: false,
      focusMode: false,
      timerRunning: false,
      secondsElapsed: 0,
      timerId: null
    },

    // Persistent store
    store: {
      prelimsAttempts: [],
      mainsResponses: [],
      mainsDrafts: {}, // key: `${date}::${mqId}` -> { text, selfScore, selfNotes, updatedAt }
      revisedPrelims: {} // key: `${date}::${pId}` -> true
    },

    settings: {
      gdriveUrl: '',
      gdriveSecret: '',
      lastSyncedAt: null
    }
  };

  /* ---------- Utilities ---------- */
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatBullet(str) {
    const safe = esc(str);
    const colonIdx = safe.indexOf(':');
    if (colonIdx > 2 && colonIdx < 56) {
      return `<strong>${safe.slice(0, colonIdx + 1)}</strong>${safe.slice(colonIdx + 1)}`;
    }
    return safe;
  }

  function gsBadgeClass(gs) {
    const s = String(gs || '').toUpperCase();
    if (s.includes('GS IV')) return 'badge-gs4';
    if (s.includes('GS III')) return 'badge-gs3';
    if (s.includes('GS II')) return 'badge-gs2';
    if (s.includes('GS I')) return 'badge-gs1';
    return 'badge-neutral';
  }

  function formatTime(totalSec) {
    const s = Math.max(0, Math.floor(totalSec || 0));
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${String(m).padStart(2, '0')}:${String(r).padStart(2, '0')}`;
  }

  function countWords(text) {
    const trimmed = String(text || '').trim();
    if (!trimmed) return 0;
    return trimmed.split(/\s+/).filter(Boolean).length;
  }

  function formatDateTime(iso) {
    if (!iso) return '—';
    try {
      return new Date(iso).toLocaleString('en-IN', {
        day: '2-digit', month: 'short', year: 'numeric',
        hour: '2-digit', minute: '2-digit'
      });
    } catch {
      return iso;
    }
  }

  function showToast(message) {
    const container = $('#toast-container');
    const el = document.createElement('div');
    el.className = 'toast';
    el.textContent = message;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.25s ease';
      setTimeout(() => el.remove(), 260);
    }, 2800);
  }

  /* ---------- Persistence & Google Drive Sync ---------- */
  function loadLocalState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        state.store = {
          prelimsAttempts: Array.isArray(parsed.prelimsAttempts) ? parsed.prelimsAttempts : [],
          mainsResponses: Array.isArray(parsed.mainsResponses) ? parsed.mainsResponses : [],
          mainsDrafts: parsed.mainsDrafts && typeof parsed.mainsDrafts === 'object' ? parsed.mainsDrafts : {},
          revisedPrelims: parsed.revisedPrelims && typeof parsed.revisedPrelims === 'object' ? parsed.revisedPrelims : {}
        };
      }
    } catch (e) {
      console.warn('Could not load local responses:', e);
    }

    try {
      const sraw = localStorage.getItem(SETTINGS_KEY);
      if (sraw) {
        state.settings = { ...state.settings, ...JSON.parse(sraw) };
      }
    } catch (e) {
      console.warn('Could not load settings:', e);
    }

    const savedTheme = localStorage.getItem(THEME_KEY) || 'light';
    applyTheme(savedTheme);
    updateSyncStatusUI();
  }

  function saveLocalState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state.store));
    } catch (e) {
      showToast('Warning: Browser localStorage quota exceeded — export JSON backup.');
    }
    updateSavedCountBadge();
  }

  function saveSettings() {
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(state.settings));
    updateSyncStatusUI();
  }

  function updateSyncStatusUI() {
    const dot = $('#sync-dot');
    const label = $('#sync-status-label');
    const tierBadge = $('#gdrive-tier-badge');
    if (state.settings.gdriveUrl) {
      dot.classList.add('connected');
      label.textContent = 'Drive Sync Ready';
      if (tierBadge) {
        tierBadge.textContent = 'CONNECTED · GOOGLE DRIVE';
        tierBadge.classList.add('active');
      }
    } else {
      dot.classList.remove('connected');
      label.textContent = 'Local Storage';
      if (tierBadge) {
        tierBadge.textContent = 'OPTIONAL CLOUD SYNC';
        tierBadge.classList.remove('active');
      }
    }
  }

  function updateSavedCountBadge() {
    const total = state.store.prelimsAttempts.length + state.store.mainsResponses.length;
    const el = $('#count-saved');
    if (el) el.textContent = total;
  }

  async function syncToGoogleDrive(eventObj = null, silent = true) {
    if (!state.settings.gdriveUrl) return { ok: false, skipped: true };
    if (!state.settings.gdriveSecret || state.settings.gdriveSecret.length < 16) {
      return { ok: false, error: 'Passphrase must be at least 16 characters.' };
    }
    try {
      const res = await fetch(state.settings.gdriveUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'push',
          secret: state.settings.gdriveSecret,
          store: state.store,
          event: eventObj
        })
      });
      const data = await res.json();
      if (data && data.ok) {
        state.settings.lastSyncedAt = data.syncedAt || new Date().toISOString();
        saveSettings();
        if (!silent) showToast('Synced responses to Google Drive!');
        return { ok: true, data };
      }
      if (!silent) showToast('Drive sync error: ' + (data?.error || 'Unknown error'));
      return { ok: false, error: data?.error || 'Sync failed' };
    } catch (err) {
      if (!silent) showToast('Could not reach Google Drive Apps Script URL.');
      return { ok: false, error: String(err) };
    }
  }

  async function pullFromGoogleDrive() {
    if (!state.settings.gdriveUrl) {
      return { ok: false, error: 'Please enter your Google Apps Script Web App URL first.' };
    }
    if (!state.settings.gdriveSecret || state.settings.gdriveSecret.length < 16) {
      return { ok: false, error: 'Please enter your 16+ character sync passphrase.' };
    }
    try {
      const res = await fetch(state.settings.gdriveUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'pull',
          secret: state.settings.gdriveSecret
        })
      });
      const data = await res.json();
      if (!data || !data.ok || !data.store) {
        return { ok: false, error: data?.error || 'Invalid response from Google Drive.' };
      }
      mergeStore(data.store);
      state.settings.lastSyncedAt = new Date().toISOString();
      saveSettings();
      renderAllActive();
      return { ok: true };
    } catch (err) {
      return { ok: false, error: String(err) };
    }
  }

  function mergeStore(incoming) {
    if (!incoming || typeof incoming !== 'object') return;
    const byId = (arr, key) => {
      const map = new Map();
      arr.forEach((item) => map.set(item[key], item));
      return map;
    };

    if (Array.isArray(incoming.prelimsAttempts)) {
      const m = byId(state.store.prelimsAttempts, 'id');
      incoming.prelimsAttempts.forEach((item) => { if (item && item.id) m.set(item.id, item); });
      state.store.prelimsAttempts = Array.from(m.values()).sort((a, b) => (b.submittedAt || '').localeCompare(a.submittedAt || ''));
    }
    if (Array.isArray(incoming.mainsResponses)) {
      const m = byId(state.store.mainsResponses, 'id');
      incoming.mainsResponses.forEach((item) => { if (item && item.id) m.set(item.id, item); });
      state.store.mainsResponses = Array.from(m.values()).sort((a, b) => (b.savedAt || '').localeCompare(a.savedAt || ''));
    }
    if (incoming.mainsDrafts && typeof incoming.mainsDrafts === 'object') {
      state.store.mainsDrafts = { ...state.store.mainsDrafts, ...incoming.mainsDrafts };
    }
    if (incoming.revisedPrelims && typeof incoming.revisedPrelims === 'object') {
      state.store.revisedPrelims = { ...state.store.revisedPrelims, ...incoming.revisedPrelims };
    }
    saveLocalState();
  }

  /* ---------- Theme ---------- */
  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem(THEME_KEY, theme);
    const icon = $('#theme-icon');
    if (icon) icon.textContent = theme === 'dark' ? '☀' : '☾';
  }

  /* ---------- Data Loading & Historical Edition Switching ---------- */
  async function init() {
    loadLocalState();
    bindGlobalEvents();
    $('#gas-code-preview').textContent = GAS_CODE;

    try {
      const mRes = await fetch(`data/manifest.json?v=${Date.now()}`);
      if (!mRes.ok) throw new Error('Could not load data/manifest.json');
      state.manifest = await mRes.json();

      populateEditionSwitcher();
      $('#count-editions').textContent = state.manifest.editions.length;
      if (state.manifest.updatedAt) {
        $('#footer-updated').textContent = `Last edition sync: ${formatDateTime(state.manifest.updatedAt)} · Daily 07:00 AM IST`;
      }

      const params = new URLSearchParams(window.location.search);
      const requestedDate = params.get('date');
      const validDates = state.manifest.editions.map((e) => e.date);
      const targetDate = requestedDate && validDates.includes(requestedDate)
        ? requestedDate
        : state.manifest.latestDate;

      await loadEdition(targetDate, false);
    } catch (err) {
      $('#loading-state').innerHTML = `
        <div class="empty-state">
          <h3>Unable to load edition data</h3>
          <p>${esc(err.message)}</p>
          <p class="muted">If you opened index.html directly via file://, run a local web server (e.g. <code>python -m http.server 8000</code>) or open the deployed GitHub Pages link.</p>
        </div>`;
    }
  }

  function populateEditionSwitcher() {
    const sel = $('#edition-switcher');
    sel.innerHTML = '';
    state.manifest.editions.forEach((ed, idx) => {
      const opt = document.createElement('option');
      opt.value = ed.date;
      opt.textContent = `${ed.date}${idx === 0 ? ' (Latest)' : ''}`;
      sel.appendChild(opt);
    });
  }

  async function loadEdition(dateStr, pushUrl = true) {
    stopQuizTimer();
    stopMainsTimer();
    $('#loading-state').classList.remove('hidden');
    $$('.tab-panel').forEach((p) => p.classList.add('hidden'));

    const meta = state.manifest.editions.find((e) => e.date === dateStr) || state.manifest.editions[0];
    const res = await fetch(`${meta.file}?v=${Date.now()}`);
    if (!res.ok) throw new Error(`Failed to fetch ${meta.file}`);
    state.edition = await res.json();
    state.currentDate = state.edition.date;

    $('#edition-switcher').value = state.currentDate;
    if (pushUrl) {
      const url = new URL(window.location.href);
      url.searchParams.set('date', state.currentDate);
      window.history.replaceState({}, '', url.toString());
    }

    // Update Masthead
    const isHistorical = state.currentDate !== state.manifest.latestDate;
    $('#edition-badge').textContent = isHistorical ? `ARCHIVE · ${state.currentDate}` : `LATEST · ${state.currentDate}`;
    $('#current-display-date').textContent = state.edition.displayDate;
    $('#current-newspaper').textContent = `${state.edition.newspaper} · ${state.edition.pages} Pages`;
    $('#historical-banner-slot').innerHTML = isHistorical
      ? `<span class="historical-pill">Viewing Historical Edition · <button class="link-btn" id="btn-jump-latest" type="button">Return to Latest (${esc(state.manifest.latestDate)})</button></span>`
      : '';

    const jumpBtn = $('#btn-jump-latest');
    if (jumpBtn) {
      jumpBtn.addEventListener('click', () => loadEdition(state.manifest.latestDate, true));
    }

    // Update Nav Counts
    $('#count-prelims').textContent = state.edition.prelims.length;
    $('#count-mains').textContent = state.edition.mains.length;
    $('#count-mcqs').textContent = state.edition.prelimsMcqs.length;
    $('#count-mq').textContent = state.edition.mainsQuestions.length;
    updateSavedCountBadge();

    // Reset Quiz & Mains Studio for new edition
    resetQuizState();
    state.mainsStudio.selectedId = state.edition.mainsQuestions[0]?.id || null;
    state.mainsStudio.showModel = false;
    state.mainsStudio.secondsElapsed = 0;

    $('#loading-state').classList.add('hidden');
    switchTab(state.activeTab);
  }

  function switchTab(tabName) {
    state.activeTab = tabName;
    $$('.nav-tab').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    $$('.tab-panel').forEach((panel) => {
      panel.classList.toggle('hidden', panel.id !== `tab-${tabName}`);
    });
    renderAllActive();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function renderAllActive() {
    if (!state.edition) return;
    if (state.activeTab === 'overview') renderOverview();
    else if (state.activeTab === 'prelims') renderPrelims();
    else if (state.activeTab === 'mains') renderMains();
    else if (state.activeTab === 'mcq-test') renderMcqTest();
    else if (state.activeTab === 'mains-test') renderMainsStudio();
    else if (state.activeTab === 'responses') renderSavedResponses();
    else if (state.activeTab === 'archive') renderArchive();
  }

  /* ---------- TAB 1: OVERVIEW ---------- */
  function renderOverview() {
    const ed = state.edition;
    const revisedCount = ed.prelims.filter((p) => state.store.revisedPrelims[`${ed.date}::${p.id}`]).length;
    const edAttempts = state.store.prelimsAttempts.filter((a) => a.editionDate === ed.date);
    const bestScore = edAttempts.length ? Math.max(...edAttempts.map((a) => a.score)).toFixed(2) : '—';
    const edMainsCount = state.store.mainsResponses.filter((m) => m.editionDate === ed.date).length;
    const totalTasks = ed.prelims.length + ed.mainsQuestions.length + 1;
    const completedTasks = revisedCount + Math.min(edMainsCount, ed.mainsQuestions.length) + (edAttempts.length ? 1 : 0);
    const completionPct = Math.min(100, Math.round((completedTasks / Math.max(1, totalTasks)) * 100));

    $('#tab-overview').innerHTML = `
      <div class="hero-brief">
        <div class="badge badge-accent" style="margin-bottom:8px;">Editorial Intelligence Summary · ${esc(ed.displayDate)}</div>
        <h2>Today's UPSC Newspaper Brief</h2>
        <p>${esc(ed.executiveSummary)}</p>
        <div class="progress-strip">
          <span style="font-size:12.5px; font-weight:600; color:var(--text-muted);">Edition Study Progress: <strong style="color:var(--text);">${completionPct}%</strong></span>
          <div class="progress-track"><div class="progress-fill" style="width:${completionPct}%"></div></div>
          <span class="muted" style="margin:0; font-size:12px;">${revisedCount}/${ed.prelims.length} Prelims · ${edAttempts.length ? 'MCQ Done' : 'MCQ Pending'} · ${edMainsCount} Mains Written</span>
        </div>
      </div>

      <div class="stats-grid">
        <div class="stat-card" data-jump="prelims">
          <div class="stat-label">Prelims Pointers</div>
          <div class="stat-value">${ed.prelims.length}</div>
          <div class="stat-sub">${revisedCount}/${ed.prelims.length} marked revised</div>
        </div>
        <div class="stat-card" data-jump="mains">
          <div class="stat-label">Mains Topics (GS I–IV)</div>
          <div class="stat-value">${ed.mains.length}</div>
          <div class="stat-sub">Structured syllabus breakdowns</div>
        </div>
        <div class="stat-card" data-jump="mcq-test">
          <div class="stat-label">Prelims Mock MCQs</div>
          <div class="stat-value">${ed.prelimsMcqs.length}</div>
          <div class="stat-sub">Best score: ${bestScore}${edAttempts.length ? ` / ${ed.prelimsMcqs.length * 2}` : ' (Not attempted)'}</div>
        </div>
        <div class="stat-card" data-jump="mains-test">
          <div class="stat-label">Mains Questions</div>
          <div class="stat-value">${ed.mainsQuestions.length}</div>
          <div class="stat-sub">${edMainsCount} answer${edMainsCount === 1 ? '' : 's'} stored for this edition</div>
        </div>
      </div>

      <div class="section-header">
        <div>
          <h2 class="section-title">Top Themes in This Edition</h2>
          <p class="section-desc">Highest-yield issues curated from ${esc(ed.newspaper)}</p>
        </div>
      </div>

      <div class="themes-grid">
        ${ed.topThemes.map((t) => `
          <article class="theme-card">
            <div><span class="badge ${gsBadgeClass(t.tag)}">${esc(t.tag)}</span></div>
            <h3>${esc(t.title)}</h3>
            <p>${esc(t.blurb)}</p>
          </article>
        `).join('')}
      </div>

      <div class="quick-actions-banner">
        <div>
          <strong style="font-size:15px;">Ready to test your retention from ${esc(ed.displayDate)}?</strong>
          <div class="muted" style="margin:3px 0 0;">All MCQ scores and typed Mains answers are automatically saved to your Response Vault (and synced to Google Drive if connected).</div>
        </div>
        <div style="display:flex; gap:10px; flex-wrap:wrap;">
          <button class="btn btn-primary" data-jump="mcq-test" type="button">Start Prelims MCQ Test →</button>
          <button class="btn btn-secondary" data-jump="mains-test" type="button">Open Mains Writing Studio</button>
        </div>
      </div>
    `;

    $$('#tab-overview [data-jump]').forEach((el) => {
      el.addEventListener('click', () => switchTab(el.dataset.jump));
    });
  }

  /* ---------- TAB 2: PRELIMS DIGEST ---------- */
  function renderPrelims() {
    const ed = state.edition;
    const subjects = ['All', ...Array.from(new Set(ed.prelims.map((p) => p.subject)))];
    const query = state.prelimsQuery.trim().toLowerCase();

    const filtered = ed.prelims.filter((p) => {
      const subOk = state.prelimsSubject === 'All' || p.subject === state.prelimsSubject;
      const qOk = !query || [p.title, p.summary, p.prelimsTrap, ...p.keyFacts].join(' ').toLowerCase().includes(query);
      return subOk && qOk;
    });

    const revisedTotal = ed.prelims.filter((p) => state.store.revisedPrelims[`${ed.date}::${p.id}`]).length;

    $('#tab-prelims').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">UPSC Prelims Digest</h2>
          <p class="section-desc">High-yield facts, constitutional provisions, institutions, places in news &amp; common exam traps (${revisedTotal}/${ed.prelims.length} revised).</p>
        </div>
        <button class="btn btn-primary btn-sm" id="prelims-to-quiz" type="button">Take Prelims MCQ Test →</button>
      </div>

      <div class="filter-bar">
        <div class="chip-group">
          ${subjects.map((sub) => `
            <button class="filter-chip ${state.prelimsSubject === sub ? 'active' : ''}" data-sub="${esc(sub)}" type="button">${esc(sub)}</button>
          `).join('')}
        </div>
        <input type="search" id="prelims-search" class="search-input" placeholder="Search articles, laws, schemes..." value="${esc(state.prelimsQuery)}" />
      </div>

      ${filtered.length === 0 ? `<div class="empty-state">No Prelims briefs match your current filter.</div>` : `
        <div class="prelims-grid">
          ${filtered.map((item) => {
            const key = `${ed.date}::${item.id}`;
            const isRev = Boolean(state.store.revisedPrelims[key]);
            return `
              <article class="prelims-card ${isRev ? 'revised' : ''}">
                <div class="card-top-row">
                  <div class="badge-row">
                    <span class="badge ${gsBadgeClass(item.gs)}">${esc(item.gs)}</span>
                    <span class="badge badge-accent">${esc(item.subject)}</span>
                    <span class="badge badge-neutral">${esc(item.page)}</span>
                  </div>
                  <label class="revise-toggle">
                    <input type="checkbox" data-rev-key="${esc(key)}" ${isRev ? 'checked' : ''} />
                    <span>${isRev ? 'Revised' : 'Mark Revised'}</span>
                  </label>
                </div>
                <h3>${esc(item.title)}</h3>
                <p class="prelims-summary">${esc(item.summary)}</p>

                ${item.laymanTerms ? `
                  <div class="layman-box">
                    <div class="block-kicker">💡 What It Means in Layman's Terms</div>
                    <div>${esc(item.laymanTerms)}</div>
                  </div>
                ` : ''}

                ${item.whyItMatters ? `
                  <div class="why-matters-line"><strong>🎯 UPSC Exam Angle:</strong> ${esc(item.whyItMatters)}</div>
                ` : ''}

                <div class="points-section">
                  <div class="block-kicker">📌 Important Bullet Points &amp; Key Facts</div>
                  <ul class="facts-list">
                    ${item.keyFacts.map((f) => `<li>${formatBullet(f)}</li>`).join('')}
                  </ul>
                </div>

                <div class="trap-box">
                  <div class="block-kicker">⚠️ Prelims Watch-Out / Exam Trap</div>
                  <div>${esc(item.prelimsTrap)}</div>
                </div>

                ${Array.isArray(item.followUpReading) && item.followUpReading.length ? `
                  <div class="followup-box">
                    <div class="block-kicker">📚 Must-Do Follow-Up Reading &amp; Static Linkages</div>
                    <ul class="followup-list">
                      ${item.followUpReading.map((r) => `<li>${formatBullet(r)}</li>`).join('')}
                    </ul>
                  </div>
                ` : ''}
              </article>
            `;
          }).join('')}
        </div>
      `}
    `;

    $('#prelims-to-quiz').addEventListener('click', () => switchTab('mcq-test'));
    $$('#tab-prelims .filter-chip').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.prelimsSubject = btn.dataset.sub;
        renderPrelims();
      });
    });
    const searchEl = $('#prelims-search');
    searchEl.addEventListener('input', (e) => {
      state.prelimsQuery = e.target.value;
      renderPrelims();
      const el = $('#prelims-search');
      if (el) {
        el.focus();
        el.setSelectionRange(el.value.length, el.value.length);
      }
    });
    $$('#tab-prelims [data-rev-key]').forEach((cb) => {
      cb.addEventListener('change', (e) => {
        const key = e.target.dataset.revKey;
        if (e.target.checked) state.store.revisedPrelims[key] = true;
        else delete state.store.revisedPrelims[key];
        saveLocalState();
        syncToGoogleDrive(null, true);
        renderPrelims();
      });
    });
  }

  /* ---------- TAB 3: MAINS ANALYSIS ---------- */
  function renderMains() {
    const ed = state.edition;
    const gsOptions = ['All', 'GS I', 'GS II', 'GS III', 'GS IV'];
    const filtered = ed.mains.filter((m) => state.mainsGs === 'All' || m.gs === state.mainsGs);

    $('#tab-mains').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">UPSC Mains Analysis (GS I–IV)</h2>
          <p class="section-desc">Multi-dimensional issue breakdowns with syllabus mapping, constitutional/data substantiation, and way forward.</p>
        </div>
        <button class="btn btn-primary btn-sm" id="mains-to-studio" type="button">Go to Answer Writing Studio →</button>
      </div>

      <div class="filter-bar">
        <div class="chip-group">
          ${gsOptions.map((gs) => `
            <button class="filter-chip ${state.mainsGs === gs ? 'active' : ''}" data-gs="${esc(gs)}" type="button">${esc(gs)}</button>
          `).join('')}
        </div>
      </div>

      ${filtered.length === 0 ? `<div class="empty-state">No Mains topics under ${esc(state.mainsGs)} in this edition.</div>` : `
        <div class="mains-list">
          ${filtered.map((item) => `
            <article class="mains-card">
              <div class="badge-row">
                <span class="badge ${gsBadgeClass(item.gs)}">${esc(item.gs)}</span>
                <span class="badge badge-accent">${esc(item.category)}</span>
                <span class="badge badge-neutral">${esc(item.page)}</span>
              </div>
              <h3>${esc(item.title)}</h3>
              <div class="syllabus-line">Syllabus: ${esc(item.syllabus)}</div>

              ${item.laymanTerms ? `
                <div class="layman-box">
                  <div class="block-kicker">💡 In Layman's Terms (The Core Issue)</div>
                  <div>${esc(item.laymanTerms)}</div>
                </div>
              ` : ''}

              <div class="context-box"><strong>News Context:</strong> ${esc(item.context)}</div>

              <div class="dimensions-grid">
                ${item.dimensions.map((d) => `
                  <div class="dimension-box">
                    <h4>${esc(d.heading)}</h4>
                    <ul>${d.points.map((pt) => `<li>${formatBullet(pt)}</li>`).join('')}</ul>
                  </div>
                `).join('')}
              </div>

              <div class="way-forward-box">
                <div class="block-kicker">✅ Way Forward &amp; Policy Recommendations</div>
                <ul>${item.wayForward.map((w) => `<li>${formatBullet(w)}</li>`).join('')}</ul>
              </div>

              ${Array.isArray(item.followUpReading) && item.followUpReading.length ? `
                <div class="followup-box">
                  <div class="block-kicker">📚 Must-Do Follow-Up Reading &amp; Static Linkages</div>
                  <ul class="followup-list">
                    ${item.followUpReading.map((r) => `<li>${formatBullet(r)}</li>`).join('')}
                  </ul>
                </div>
              ` : ''}

              ${item.linkedQuestionId ? `
                <div>
                  <button class="btn btn-primary btn-sm" data-practice-mq="${esc(item.linkedQuestionId)}" type="button">
                    Practice Linked Mains Question →
                  </button>
                </div>
              ` : ''}
            </article>
          `).join('')}
        </div>
      `}
    `;

    $('#mains-to-studio').addEventListener('click', () => switchTab('mains-test'));
    $$('#tab-mains .filter-chip').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.mainsGs = btn.dataset.gs;
        renderMains();
      });
    });
    $$('#tab-mains [data-practice-mq]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.mainsStudio.selectedId = btn.dataset.practiceMq;
        state.mainsStudio.showModel = false;
        switchTab('mains-test');
      });
    });
  }

  /* ---------- TAB 4: PRELIMS MCQ TEST ---------- */
  function resetQuizState() {
    stopQuizTimer();
    state.quiz = {
      mode: 'exam',
      currentIdx: 0,
      answers: {},
      flagged: {},
      revealed: {},
      submitted: false,
      lastResult: null,
      secondsElapsed: 0,
      timerId: null
    };
  }

  function startQuizTimer() {
    if (state.quiz.timerId || state.quiz.submitted) return;
    state.quiz.timerId = setInterval(() => {
      state.quiz.secondsElapsed += 1;
      const el = $('#quiz-timer-val');
      if (el) el.textContent = formatTime(state.quiz.secondsElapsed);
    }, 1000);
  }

  function stopQuizTimer() {
    if (state.quiz.timerId) {
      clearInterval(state.quiz.timerId);
      state.quiz.timerId = null;
    }
  }

  function evaluateAndSaveQuiz() {
    stopQuizTimer();
    const mcqs = state.edition.prelimsMcqs;
    let correct = 0;
    let wrong = 0;
    let unattempted = 0;
    const perQuestion = [];

    mcqs.forEach((q) => {
      const sel = state.quiz.answers[q.id];
      const isAttempted = sel !== undefined && sel !== null;
      const isCorrect = isAttempted && sel === q.correctIndex;
      if (!isAttempted) unattempted++;
      else if (isCorrect) correct++;
      else wrong++;
      perQuestion.push({
        id: q.id,
        subject: q.subject,
        selectedIndex: isAttempted ? sel : null,
        correctIndex: q.correctIndex,
        isCorrect
      });
    });

    const rawScore = Number((correct * 2 - wrong * (2 / 3)).toFixed(2));
    const maxScore = mcqs.length * 2;
    const attempted = correct + wrong;
    const accuracy = attempted ? Math.round((correct / attempted) * 100) : 0;

    const attempt = {
      id: `pre_${state.edition.date}_${Date.now()}`,
      editionDate: state.edition.date,
      editionDisplay: state.edition.displayDate,
      mode: state.quiz.mode,
      submittedAt: new Date().toISOString(),
      totalQuestions: mcqs.length,
      correct,
      wrong,
      unattempted,
      score: rawScore,
      maxScore,
      accuracy,
      timeTakenSec: state.quiz.secondsElapsed,
      responses: perQuestion
    };

    state.quiz.submitted = true;
    state.quiz.lastResult = attempt;
    state.store.prelimsAttempts.unshift(attempt);
    saveLocalState();
    showToast(`Test submitted & saved! Score: ${rawScore} / ${maxScore}`);
    syncToGoogleDrive({ type: 'prelims', payload: attempt }, true);
    renderMcqTest();
  }

  function renderMcqTest() {
    const ed = state.edition;
    const mcqs = ed.prelimsMcqs;
    const qz = state.quiz;
    const q = mcqs[qz.currentIdx] || mcqs[0];
    if (!q) return;

    if (!qz.submitted) startQuizTimer();

    const selected = qz.answers[q.id];
    const showAnswer = qz.submitted || (qz.mode === 'practice' && qz.revealed[q.id]);
    const answeredCount = Object.keys(qz.answers).length;
    const letters = ['A', 'B', 'C', 'D'];

    $('#tab-mcq-test').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">UPSC Prelims MCQ Test</h2>
          <p class="section-desc">Official UPSC marking (+2.00 correct, −0.66 negative). Every submitted test is stored permanently.</p>
        </div>
        <div style="display:flex; gap:8px;">
          <button class="btn btn-secondary btn-sm" id="btn-reset-quiz" type="button">↻ Retake Fresh Test</button>
        </div>
      </div>

      ${qz.submitted && qz.lastResult ? `
        <div class="score-summary-banner">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <div>
              <span class="badge badge-gs3">RESULT STORED IN VAULT</span>
              <h3 style="font-family:var(--font-serif); margin:6px 0 0; font-size:1.4rem;">Prelims Mock Test Evaluation — ${esc(ed.displayDate)}</h3>
            </div>
            <button class="btn btn-secondary btn-sm" id="btn-view-all-attempts" type="button">View All Saved Attempts →</button>
          </div>
          <div class="score-metrics">
            <div class="score-metric"><div class="num">${qz.lastResult.score} / ${qz.lastResult.maxScore}</div><div class="lbl">UPSC Score</div></div>
            <div class="score-metric"><div class="num" style="color:var(--green);">${qz.lastResult.correct}</div><div class="lbl">Correct (+2)</div></div>
            <div class="score-metric"><div class="num" style="color:var(--danger);">${qz.lastResult.wrong}</div><div class="lbl">Wrong (−0.66)</div></div>
            <div class="score-metric"><div class="num">${qz.lastResult.unattempted}</div><div class="lbl">Skipped (0)</div></div>
            <div class="score-metric"><div class="num">${qz.lastResult.accuracy}%</div><div class="lbl">Accuracy</div></div>
            <div class="score-metric"><div class="num">${formatTime(qz.lastResult.timeTakenSec)}</div><div class="lbl">Time Taken</div></div>
          </div>
        </div>
      ` : ''}

      <div class="quiz-toolbar">
        <div style="display:flex; align-items:center; gap:12px; flex-wrap:wrap;">
          <div class="mode-switch">
            <button class="mode-btn ${qz.mode === 'exam' ? 'active' : ''}" data-mode="exam" type="button" ${qz.submitted ? 'disabled' : ''}>Exam Mode</button>
            <button class="mode-btn ${qz.mode === 'practice' ? 'active' : ''}" data-mode="practice" type="button" ${qz.submitted ? 'disabled' : ''}>Practice Mode (Instant Check)</button>
          </div>
          <span class="muted" style="margin:0;">Answered: <strong>${answeredCount}/${mcqs.length}</strong></span>
        </div>
        <div style="display:flex; align-items:center; gap:10px;">
          <span class="timer-pill">⏱ <span id="quiz-timer-val">${formatTime(qz.secondsElapsed)}</span></span>
          ${!qz.submitted ? `<button class="btn btn-success btn-sm" id="btn-submit-quiz" type="button">Submit &amp; Save Test</button>` : ''}
        </div>
      </div>

      <div class="quiz-layout">
        <div class="mcq-card">
          <div class="card-top-row">
            <div class="badge-row">
              <span class="badge badge-accent">Question ${qz.currentIdx + 1} of ${mcqs.length}</span>
              <span class="badge badge-gs2">${esc(q.subject)}</span>
              <span class="badge badge-neutral">${esc(q.difficulty)}</span>
            </div>
            ${!qz.submitted ? `
              <button class="btn btn-ghost btn-sm" id="btn-flag-q" type="button">
                ${qz.flagged[q.id] ? '⚑ Flagged for Review' : '⚐ Mark for Review'}
              </button>
            ` : ''}
          </div>

          <div class="mcq-question-text">${esc(q.question)}</div>

          <div class="mcq-options">
            ${q.options.map((opt, idx) => {
              let cls = 'mcq-option';
              if (showAnswer) {
                if (idx === q.correctIndex) cls += ' correct';
                else if (idx === selected && idx !== q.correctIndex) cls += ' wrong';
              } else if (idx === selected) {
                cls += ' selected';
              }
              return `
                <button class="${cls}" data-opt-idx="${idx}" type="button" ${qz.submitted ? 'disabled' : ''}>
                  <span class="opt-letter">${letters[idx]}</span>
                  <span>${esc(opt)}</span>
                </button>
              `;
            }).join('')}
          </div>

          ${qz.mode === 'practice' && !qz.submitted && !qz.revealed[q.id] && selected !== undefined ? `
            <div style="margin-top:14px;">
              <button class="btn btn-secondary btn-sm" id="btn-check-one" type="button">Check Answer &amp; Explanation</button>
            </div>
          ` : ''}

          ${showAnswer ? `
            <div class="mcq-explanation">
              <strong>${selected === q.correctIndex ? '✓ Correct Answer' : (selected === undefined ? '• Skipped' : '✕ Incorrect')} — Correct Option: (${letters[q.correctIndex]})</strong>
              <p style="margin:6px 0 0;">${esc(q.explanation)}</p>
              <div class="exp-source">Source: ${esc(q.source)}</div>
            </div>
          ` : ''}

          <div class="mcq-footer">
            <div style="display:flex; gap:8px;">
              <button class="btn btn-secondary btn-sm" id="btn-prev-q" type="button" ${qz.currentIdx === 0 ? 'disabled' : ''}>← Previous</button>
              ${!qz.submitted && selected !== undefined ? `<button class="btn btn-ghost btn-sm" id="btn-clear-q" type="button">Clear Choice</button>` : ''}
            </div>
            <div style="display:flex; gap:8px;">
              ${qz.currentIdx < mcqs.length - 1
                ? `<button class="btn btn-primary btn-sm" id="btn-next-q" type="button">Next Question →</button>`
                : (!qz.submitted ? `<button class="btn btn-success btn-sm" id="btn-submit-quiz-bottom" type="button">Finish &amp; Save Test</button>` : '')}
            </div>
          </div>
        </div>

        <aside class="palette-card">
          <strong style="font-size:13.5px;">Question Palette</strong>
          <div class="palette-grid">
            ${mcqs.map((item, i) => {
              let pcls = 'palette-btn';
              if (i === qz.currentIdx) pcls += ' current';
              const ans = qz.answers[item.id];
              if (qz.submitted) {
                if (ans === item.correctIndex) pcls += ' rev-correct';
                else if (ans !== undefined) pcls += ' rev-wrong';
              } else {
                if (qz.flagged[item.id]) pcls += ' flagged';
                else if (ans !== undefined) pcls += ' answered';
              }
              return `<button class="${pcls}" data-q-idx="${i}" type="button">${i + 1}</button>`;
            }).join('')}
          </div>
          <div class="muted" style="font-size:12px; margin-bottom:0;">
            ${qz.submitted
              ? 'Green = Correct · Red = Wrong · Blank = Skipped'
              : 'Blue = Answered · Amber = Flagged · White = Unattempted'}
          </div>
        </aside>
      </div>
    `;

    // Bindings
    $$('#tab-mcq-test .mode-btn').forEach((b) => {
      b.addEventListener('click', () => {
        state.quiz.mode = b.dataset.mode;
        renderMcqTest();
      });
    });
    $$('#tab-mcq-test [data-opt-idx]').forEach((b) => {
      b.addEventListener('click', () => {
        state.quiz.answers[q.id] = Number(b.dataset.optIdx);
        renderMcqTest();
      });
    });
    const checkOne = $('#btn-check-one');
    if (checkOne) checkOne.addEventListener('click', () => {
      state.quiz.revealed[q.id] = true;
      renderMcqTest();
    });
    const flagBtn = $('#btn-flag-q');
    if (flagBtn) flagBtn.addEventListener('click', () => {
      if (state.quiz.flagged[q.id]) delete state.quiz.flagged[q.id];
      else state.quiz.flagged[q.id] = true;
      renderMcqTest();
    });
    const clearBtn = $('#btn-clear-q');
    if (clearBtn) clearBtn.addEventListener('click', () => {
      delete state.quiz.answers[q.id];
      delete state.quiz.revealed[q.id];
      renderMcqTest();
    });
    const prevBtn = $('#btn-prev-q');
    if (prevBtn) prevBtn.addEventListener('click', () => {
      if (state.quiz.currentIdx > 0) { state.quiz.currentIdx--; renderMcqTest(); }
    });
    const nextBtn = $('#btn-next-q');
    if (nextBtn) nextBtn.addEventListener('click', () => {
      if (state.quiz.currentIdx < mcqs.length - 1) { state.quiz.currentIdx++; renderMcqTest(); }
    });
    $$('#tab-mcq-test [data-q-idx]').forEach((b) => {
      b.addEventListener('click', () => {
        state.quiz.currentIdx = Number(b.dataset.qIdx);
        renderMcqTest();
      });
    });
    const subTop = $('#btn-submit-quiz');
    const subBot = $('#btn-submit-quiz-bottom');
    if (subTop) subTop.addEventListener('click', evaluateAndSaveQuiz);
    if (subBot) subBot.addEventListener('click', evaluateAndSaveQuiz);
    $('#btn-reset-quiz').addEventListener('click', () => {
      resetQuizState();
      renderMcqTest();
    });
    const viewAll = $('#btn-view-all-attempts');
    if (viewAll) viewAll.addEventListener('click', () => switchTab('responses'));
  }

  /* ---------- TAB 5: MAINS ANSWER WRITING STUDIO ---------- */
  function startMainsTimer() {
    if (state.mainsStudio.timerRunning) return;
    state.mainsStudio.timerRunning = true;
    state.mainsStudio.timerId = setInterval(() => {
      state.mainsStudio.secondsElapsed += 1;
      const el = $('#mains-timer-val');
      if (el) el.textContent = formatTime(state.mainsStudio.secondsElapsed);
    }, 1000);
    const btn = $('#btn-mains-timer');
    if (btn) btn.textContent = '⏸ Pause Timer';
  }

  function stopMainsTimer() {
    if (state.mainsStudio.timerId) {
      clearInterval(state.mainsStudio.timerId);
      state.mainsStudio.timerId = null;
    }
    state.mainsStudio.timerRunning = false;
    const btn = $('#btn-mains-timer');
    if (btn) btn.textContent = '▶ Start Timer';
  }

  function renderMainsStudio() {
    const ed = state.edition;
    const list = ed.mainsQuestions;
    const selected = list.find((q) => q.id === state.mainsStudio.selectedId) || list[0];
    if (!selected) return;
    state.mainsStudio.selectedId = selected.id;

    const draftKey = `${ed.date}::${selected.id}`;
    const draft = state.store.mainsDrafts[draftKey] || { text: '', selfScore: '', selfNotes: '' };
    const savedForQ = state.store.mainsResponses.filter((r) => r.editionDate === ed.date && r.questionId === selected.id);
    const selectedIdx = list.findIndex((q) => q.id === selected.id);
    const words = countWords(draft.text);
    const pct = Math.min(100, Math.round((words / selected.wordLimit) * 100));
    const overLimit = words > selected.wordLimit + 25;

    $('#tab-mains-test').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">UPSC Mains Answer Writing Studio</h2>
          <p class="section-desc">Type structured answers within UPSC word limits. Drafts auto-save; submitted responses are archived with timestamps.</p>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn btn-secondary btn-sm desktop-only-btn" id="btn-toggle-focus" type="button">
            ${state.mainsStudio.focusMode ? '◧ Show Question List' : '⛶ Focus Writing'}
          </button>
          <button class="btn btn-secondary btn-sm" id="btn-studio-vault" type="button">View Saved Answers (${state.store.mainsResponses.length})</button>
        </div>
      </div>

      <!-- Mobile Compact Question Picker (never floats over the answer box) -->
      <div class="mobile-mq-bar">
        <label for="mobile-mq-select" style="display:block; font-size:11.5px; font-weight:700; text-transform:uppercase; letter-spacing:0.05em; color:var(--text-subtle); margin-bottom:6px;">
          Select Mains Question (${selectedIdx + 1} of ${list.length})
        </label>
        <div class="mobile-mq-bar-row">
          <select id="mobile-mq-select" class="mobile-mq-select" aria-label="Select Mains question">
            ${list.map((q, idx) => {
              const count = state.store.mainsResponses.filter((r) => r.editionDate === ed.date && r.questionId === q.id).length;
              return `<option value="${esc(q.id)}" ${q.id === selected.id ? 'selected' : ''}>Q${idx + 1} [${q.gs} · ${q.marks}M] ${esc(q.topic)}${count > 0 ? ' ✓' : ''}</option>`;
            }).join('')}
          </select>
        </div>
        <div class="mobile-mq-nav">
          <button class="btn btn-secondary btn-sm" id="mobile-prev-mq" type="button" ${selectedIdx <= 0 ? 'disabled' : ''}>← Prev Q</button>
          <span class="muted" style="margin:0; font-family:var(--font-mono); font-size:12px;">${esc(selected.gs)} · ${selected.marks}M · ${selected.wordLimit}w</span>
          <button class="btn btn-secondary btn-sm" id="mobile-next-mq" type="button" ${selectedIdx >= list.length - 1 ? 'disabled' : ''}>Next Q →</button>
        </div>
      </div>

      <div class="mains-studio-layout ${state.mainsStudio.focusMode ? 'focus-mode' : ''}">
        <aside class="mq-sidebar">
          ${list.map((q, idx) => {
            const count = state.store.mainsResponses.filter((r) => r.editionDate === ed.date && r.questionId === q.id).length;
            const hasDraft = Boolean((state.store.mainsDrafts[`${ed.date}::${q.id}`]?.text || '').trim());
            return `
              <button class="mq-selector-btn ${q.id === selected.id ? 'active' : ''}" data-select-mq="${esc(q.id)}" type="button">
                <div class="badge-row">
                  <span class="badge ${gsBadgeClass(q.gs)}">${esc(q.gs)}</span>
                  <span class="badge badge-neutral">${q.marks}M · ${q.wordLimit}w</span>
                </div>
                <div class="mq-selector-title">Q${idx + 1}. ${esc(q.topic)}</div>
                ${count > 0
                  ? `<div class="mq-status-tag">✓ ${count} saved response${count > 1 ? 's' : ''}</div>`
                  : (hasDraft ? `<div class="mq-status-tag" style="color:var(--amber);">• Draft in progress</div>` : '')}
              </button>
            `;
          }).join('')}
        </aside>

        <div class="writing-desk">
          <div class="card-top-row">
            <div class="badge-row">
              <span class="badge ${gsBadgeClass(selected.gs)}">${esc(selected.gs)}</span>
              <span class="badge badge-accent">${selected.marks} Marks · ${selected.wordLimit} Words</span>
              <span class="badge badge-neutral">Target: ${selected.recommendedMinutes} min</span>
            </div>
            <div style="display:flex; align-items:center; gap:8px;">
              <span class="timer-pill">⏱ <span id="mains-timer-val">${formatTime(state.mainsStudio.secondsElapsed)}</span></span>
              <button class="btn btn-secondary btn-sm" id="btn-mains-timer" type="button">${state.mainsStudio.timerRunning ? '⏸ Pause Timer' : '▶ Start Timer'}</button>
            </div>
          </div>

          <div class="mq-prompt-text">${esc(selected.question)}</div>
          <div class="mq-directives"><strong>Approach Directive:</strong> ${esc(selected.directives)}</div>

          <div class="desk-controls">
            <div class="word-meter">
              <span>Words: <strong id="live-word-count">${words}</strong> / ${selected.wordLimit}</span>
              <div class="word-bar">
                <div id="live-word-fill" class="word-bar-fill ${overLimit ? 'over' : ''}" style="width:${pct}%"></div>
              </div>
            </div>
            <span class="muted" id="draft-save-indicator" style="margin:0; font-size:12px;">Auto-save enabled</span>
          </div>

          <textarea id="mains-answer-input" class="answer-textarea" placeholder="Structure your UPSC Mains answer here:&#10;1. Crisp Introduction (data / constitutional article / context)&#10;2. Multi-dimensional Body (use clear subheadings & bullet points)&#10;3. Substantiation (committee reports, SC judgments, recent figures)&#10;4. Balanced Way Forward / Conclusion">${esc(draft.text)}</textarea>

          <div class="self-eval-bar">
            <div>
              <label for="mains-self-score" style="font-size:12px; font-weight:600; display:block; margin-bottom:4px;">Self-Score (out of ${selected.marks})</label>
              <input type="number" id="mains-self-score" min="0" max="${selected.marks}" step="0.5" placeholder="e.g. ${(selected.marks * 0.6).toFixed(1)}" value="${esc(draft.selfScore)}" />
            </div>
            <div>
              <label for="mains-self-notes" style="font-size:12px; font-weight:600; display:block; margin-bottom:4px;">Self-Review Notes (what to improve / missed points)</label>
              <input type="text" id="mains-self-notes" placeholder="e.g. Mention Art. 324(2) and Goswami Committee next time..." value="${esc(draft.selfNotes)}" />
            </div>
          </div>

          <div style="display:flex; align-items:center; justify-content:space-between; gap:10px; flex-wrap:wrap; margin-top:16px;">
            <div style="display:flex; gap:10px; flex-wrap:wrap;">
              <button class="btn btn-primary" id="btn-save-mains" type="button">Save Final Response</button>
              <button class="btn btn-secondary" id="btn-toggle-model" type="button">
                ${state.mainsStudio.showModel ? 'Hide Model Framework' : 'Reveal Model Framework & Key Points'}
              </button>
            </div>
            <button class="btn btn-ghost btn-sm" id="btn-clear-draft" type="button">Clear Editor</button>
          </div>

          ${state.mainsStudio.showModel ? `
            <div class="model-framework-box">
              <h4>Model Answer Structure &amp; Value Additions</h4>
              <p style="margin:0 0 10px; font-size:13.8px;"><strong>Introduction:</strong> ${esc(selected.modelFramework.intro)}</p>
              <strong style="font-size:13.5px;">Core Body Dimensions:</strong>
              <ul style="margin:6px 0 10px; padding-left:18px; font-size:13.6px;">
                ${selected.modelFramework.bodyPoints.map((pt) => `<li>${esc(pt)}</li>`).join('')}
              </ul>
              <strong style="font-size:13.5px;">Way Forward / Conclusion:</strong>
              <ul style="margin:6px 0 0; padding-left:18px; font-size:13.6px;">
                ${selected.modelFramework.wayForward.map((w) => `<li>${esc(w)}</li>`).join('')}
              </ul>
            </div>
          ` : ''}

          ${savedForQ.length ? `
            <div style="margin-top:22px; padding-top:16px; border-top:1px solid var(--border);">
              <strong style="font-size:13.5px;">Your Stored Submissions for This Question (${savedForQ.length})</strong>
              <div class="response-list" style="margin-top:10px;">
                ${savedForQ.map((r) => `
                  <div class="response-card" style="padding:14px 16px;">
                    <div class="card-top-row">
                      <span class="muted" style="margin:0; font-family:var(--font-mono); font-size:12px;">${formatDateTime(r.savedAt)} · ${r.wordCount} words · ${formatTime(r.timeSpentSec)}</span>
                      ${r.selfScore !== '' && r.selfScore !== null ? `<span class="badge badge-gs3">Self-Score: ${esc(r.selfScore)}/${r.marks}</span>` : ''}
                    </div>
                    <div class="response-answer-preview">${esc(r.answerText)}</div>
                    ${r.selfNotes ? `<div class="muted" style="margin:8px 0 0; font-size:12.5px;"><strong>Self-Note:</strong> ${esc(r.selfNotes)}</div>` : ''}
                  </div>
                `).join('')}
              </div>
            </div>
          ` : ''}
        </div>
      </div>
    `;

    // Bindings
    const selectMainsQuestion = (mqId) => {
      stopMainsTimer();
      state.mainsStudio.selectedId = mqId;
      state.mainsStudio.showModel = false;
      state.mainsStudio.secondsElapsed = 0;
      renderMainsStudio();
    };

    $('#btn-studio-vault').addEventListener('click', () => switchTab('responses'));
    const focusBtn = $('#btn-toggle-focus');
    if (focusBtn) focusBtn.addEventListener('click', () => {
      state.mainsStudio.focusMode = !state.mainsStudio.focusMode;
      renderMainsStudio();
    });

    const mobileSel = $('#mobile-mq-select');
    if (mobileSel) mobileSel.addEventListener('change', (e) => selectMainsQuestion(e.target.value));
    const mobilePrev = $('#mobile-prev-mq');
    if (mobilePrev) mobilePrev.addEventListener('click', () => {
      if (selectedIdx > 0) selectMainsQuestion(list[selectedIdx - 1].id);
    });
    const mobileNext = $('#mobile-next-mq');
    if (mobileNext) mobileNext.addEventListener('click', () => {
      if (selectedIdx < list.length - 1) selectMainsQuestion(list[selectedIdx + 1].id);
    });

    $$('#tab-mains-test [data-select-mq]').forEach((btn) => {
      btn.addEventListener('click', () => selectMainsQuestion(btn.dataset.selectMq));
    });

    $('#btn-mains-timer').addEventListener('click', () => {
      if (state.mainsStudio.timerRunning) stopMainsTimer();
      else startMainsTimer();
    });

    const persistDraft = () => {
      const text = $('#mains-answer-input').value;
      const selfScore = $('#mains-self-score').value;
      const selfNotes = $('#mains-self-notes').value;
      state.store.mainsDrafts[draftKey] = {
        text, selfScore, selfNotes, updatedAt: new Date().toISOString()
      };
      saveLocalState();
      const w = countWords(text);
      $('#live-word-count').textContent = w;
      const fill = $('#live-word-fill');
      fill.style.width = `${Math.min(100, Math.round((w / selected.wordLimit) * 100))}%`;
      fill.classList.toggle('over', w > selected.wordLimit + 25);
      $('#draft-save-indicator').textContent = 'Draft saved locally';
    };

    $('#mains-answer-input').addEventListener('input', persistDraft);
    $('#mains-self-score').addEventListener('input', persistDraft);
    $('#mains-self-notes').addEventListener('input', persistDraft);

    $('#btn-toggle-model').addEventListener('click', () => {
      state.mainsStudio.showModel = !state.mainsStudio.showModel;
      renderMainsStudio();
    });

    $('#btn-clear-draft').addEventListener('click', () => {
      if (!confirm('Clear the current editor text for this question? (Already submitted answers remain safe in Saved Responses.)')) return;
      delete state.store.mainsDrafts[draftKey];
      saveLocalState();
      renderMainsStudio();
    });

    $('#btn-save-mains').addEventListener('click', () => {
      const text = $('#mains-answer-input').value.trim();
      if (!text) {
        showToast('Please write your answer before saving.');
        return;
      }
      stopMainsTimer();
      const entry = {
        id: `mains_${ed.date}_${selected.id}_${Date.now()}`,
        editionDate: ed.date,
        editionDisplay: ed.displayDate,
        questionId: selected.id,
        gs: selected.gs,
        marks: selected.marks,
        topic: selected.topic,
        questionText: selected.question,
        answerText: text,
        wordCount: countWords(text),
        timeSpentSec: state.mainsStudio.secondsElapsed,
        selfScore: $('#mains-self-score').value,
        selfNotes: $('#mains-self-notes').value.trim(),
        savedAt: new Date().toISOString()
      };
      state.store.mainsResponses.unshift(entry);
      saveLocalState();
      showToast('Mains answer saved permanently!');
      syncToGoogleDrive({ type: 'mains', payload: entry }, true);
      state.mainsStudio.secondsElapsed = 0;
      renderMainsStudio();
    });
  }

  /* ---------- TAB 6: SAVED RESPONSES & ANALYTICS ---------- */
  function renderSavedResponses() {
    const pAttempts = state.store.prelimsAttempts;
    const mResponses = state.store.mainsResponses;
    const allDates = Array.from(new Set([
      ...pAttempts.map((a) => a.editionDate),
      ...mResponses.map((m) => m.editionDate)
    ])).sort().reverse();

    const avgAccuracy = pAttempts.length
      ? Math.round(pAttempts.reduce((acc, a) => acc + (a.accuracy || 0), 0) / pAttempts.length)
      : 0;
    const totalWords = mResponses.reduce((acc, m) => acc + (m.wordCount || 0), 0);

    const filterByDate = (arr) => state.responsesDateFilter === 'all'
      ? arr
      : arr.filter((x) => x.editionDate === state.responsesDateFilter);

    const filteredPrelims = state.responsesFilter === 'mains' ? [] : filterByDate(pAttempts);
    const filteredMains = state.responsesFilter === 'prelims' ? [] : filterByDate(mResponses);

    $('#tab-responses').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">Saved Responses &amp; Performance Vault</h2>
          <p class="section-desc">Permanent log of every Prelims MCQ attempt and Mains written answer across all editions.</p>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn btn-primary btn-sm" id="vault-open-sync" type="button">☁ Google Drive Sync &amp; Backup</button>
        </div>
      </div>

      <div class="stats-grid">
        <div class="stat-card">
          <div class="stat-label">Prelims Tests Taken</div>
          <div class="stat-value">${pAttempts.length}</div>
          <div class="stat-sub">Avg accuracy: ${avgAccuracy}%</div>
        </div>
        <div class="stat-card">
          <div class="stat-label">Mains Answers Written</div>
          <div class="stat-value">${mResponses.length}</div>
          <div class="stat-sub">${totalWords.toLocaleString()} total words written</div>
        </div>
        <div class="stat-card">
          <div class="stat-label">Prelims Briefs Revised</div>
          <div class="stat-value">${Object.keys(state.store.revisedPrelims).length}</div>
          <div class="stat-sub">Across all editions</div>
        </div>
        <div class="stat-card">
          <div class="stat-label">Cloud Sync Status</div>
          <div class="stat-value" style="font-size:1.25rem; margin-top:10px;">${state.settings.gdriveUrl ? 'Google Drive Linked' : 'Local Only'}</div>
          <div class="stat-sub">${state.settings.lastSyncedAt ? `Last sync: ${formatDateTime(state.settings.lastSyncedAt)}` : 'Configure in Sync Modal'}</div>
        </div>
      </div>

      <div class="filter-bar">
        <div class="chip-group">
          <button class="filter-chip ${state.responsesFilter === 'all' ? 'active' : ''}" data-rf="all" type="button">All (${pAttempts.length + mResponses.length})</button>
          <button class="filter-chip ${state.responsesFilter === 'prelims' ? 'active' : ''}" data-rf="prelims" type="button">Prelims Attempts (${pAttempts.length})</button>
          <button class="filter-chip ${state.responsesFilter === 'mains' ? 'active' : ''}" data-rf="mains" type="button">Mains Answers (${mResponses.length})</button>
        </div>
        ${allDates.length ? `
          <select id="resp-date-filter" class="search-input" style="min-width:190px;">
            <option value="all" ${state.responsesDateFilter === 'all' ? 'selected' : ''}>All Edition Dates</option>
            ${allDates.map((d) => `<option value="${esc(d)}" ${state.responsesDateFilter === d ? 'selected' : ''}>Edition: ${esc(d)}</option>`).join('')}
          </select>
        ` : ''}
      </div>

      ${filteredPrelims.length === 0 && filteredMains.length === 0 ? `
        <div class="empty-state">
          <h3>No responses stored yet</h3>
          <p>Submit a Prelims MCQ Test or write a Mains answer to see your permanent history here.</p>
          <div style="display:flex; justify-content:center; gap:10px; margin-top:12px;">
            <button class="btn btn-primary btn-sm" id="empty-go-mcq" type="button">Take Prelims MCQ Test</button>
            <button class="btn btn-secondary btn-sm" id="empty-go-mains" type="button">Write a Mains Answer</button>
          </div>
        </div>
      ` : `
        <div class="response-list">
          ${filteredPrelims.map((a) => `
            <article class="response-card">
              <div class="card-top-row">
                <div class="badge-row">
                  <span class="badge badge-gs3">PRELIMS MCQ TEST</span>
                  <span class="badge badge-neutral">${esc(a.editionDate)}</span>
                  <span class="badge badge-accent">${esc(a.mode)} mode</span>
                </div>
                <div style="display:flex; align-items:center; gap:10px;">
                  <span class="muted" style="margin:0; font-family:var(--font-mono); font-size:12px;">${formatDateTime(a.submittedAt)}</span>
                  <button class="btn btn-danger-outline btn-sm" data-del-pre="${esc(a.id)}" type="button">Delete</button>
                </div>
              </div>
              <div class="score-metrics" style="margin-top:12px;">
                <div class="score-metric"><div class="num">${a.score} / ${a.maxScore}</div><div class="lbl">Score</div></div>
                <div class="score-metric"><div class="num" style="color:var(--green);">${a.correct}</div><div class="lbl">Correct</div></div>
                <div class="score-metric"><div class="num" style="color:var(--danger);">${a.wrong}</div><div class="lbl">Wrong</div></div>
                <div class="score-metric"><div class="num">${a.accuracy}%</div><div class="lbl">Accuracy</div></div>
                <div class="score-metric"><div class="num">${formatTime(a.timeTakenSec)}</div><div class="lbl">Time</div></div>
              </div>
            </article>
          `).join('')}

          ${filteredMains.map((m) => `
            <article class="response-card">
              <div class="card-top-row">
                <div class="badge-row">
                  <span class="badge ${gsBadgeClass(m.gs)}">MAINS · ${esc(m.gs)}</span>
                  <span class="badge badge-neutral">${esc(m.editionDate)}</span>
                  <span class="badge badge-accent">${m.wordCount} words · ${m.marks}M</span>
                  ${m.selfScore !== '' && m.selfScore !== null ? `<span class="badge badge-gs3">Self-Score: ${esc(m.selfScore)}/${m.marks}</span>` : ''}
                </div>
                <div style="display:flex; align-items:center; gap:10px;">
                  <span class="muted" style="margin:0; font-family:var(--font-mono); font-size:12px;">${formatDateTime(m.savedAt)}</span>
                  <button class="btn btn-danger-outline btn-sm" data-del-mains="${esc(m.id)}" type="button">Delete</button>
                </div>
              </div>
              <h4 style="font-family:var(--font-serif); margin:10px 0 4px; font-size:1.08rem;">${esc(m.questionText)}</h4>
              <div class="response-answer-preview">${esc(m.answerText)}</div>
              ${m.selfNotes ? `<div class="muted" style="margin:8px 0 0; font-size:12.5px;"><strong>Self-Evaluation Note:</strong> ${esc(m.selfNotes)}</div>` : ''}
            </article>
          `).join('')}
        </div>
      `}
    `;

    $('#vault-open-sync').addEventListener('click', openSyncModal);
    $$('#tab-responses [data-rf]').forEach((b) => {
      b.addEventListener('click', () => {
        state.responsesFilter = b.dataset.rf;
        renderSavedResponses();
      });
    });
    const df = $('#resp-date-filter');
    if (df) df.addEventListener('change', (e) => {
      state.responsesDateFilter = e.target.value;
      renderSavedResponses();
    });
    const eq = $('#empty-go-mcq');
    const em = $('#empty-go-mains');
    if (eq) eq.addEventListener('click', () => switchTab('mcq-test'));
    if (em) em.addEventListener('click', () => switchTab('mains-test'));

    $$('#tab-responses [data-del-pre]').forEach((b) => {
      b.addEventListener('click', () => {
        if (!confirm('Delete this saved Prelims attempt?')) return;
        state.store.prelimsAttempts = state.store.prelimsAttempts.filter((x) => x.id !== b.dataset.delPre);
        saveLocalState();
        syncToGoogleDrive(null, true);
        renderSavedResponses();
      });
    });
    $$('#tab-responses [data-del-mains]').forEach((b) => {
      b.addEventListener('click', () => {
        if (!confirm('Delete this saved Mains response?')) return;
        state.store.mainsResponses = state.store.mainsResponses.filter((x) => x.id !== b.dataset.delMains);
        saveLocalState();
        syncToGoogleDrive(null, true);
        renderSavedResponses();
      });
    });
  }

  /* ---------- TAB 7: HISTORICAL ARCHIVE ---------- */
  function renderArchive() {
    const editions = state.manifest.editions;
    $('#tab-archive').innerHTML = `
      <div class="section-header">
        <div>
          <h2 class="section-title">Historical Editions &amp; Version Archive</h2>
          <p class="section-desc">Every daily 7:00 AM IST edition is preserved as an immutable snapshot. Switch to any date to study or review past tests.</p>
        </div>
        <a class="btn btn-secondary btn-sm" href="https://github.com/Gyaniultimate/upsc-express-daily/commits/main" target="_blank" rel="noopener noreferrer">
          View GitHub Site Commits ↗
        </a>
      </div>

      <div class="archive-grid">
        ${editions.map((ed, idx) => {
          const isCurrent = ed.date === state.currentDate;
          const pCount = state.store.prelimsAttempts.filter((a) => a.editionDate === ed.date).length;
          const mCount = state.store.mainsResponses.filter((m) => m.editionDate === ed.date).length;
          return `
            <article class="archive-card ${isCurrent ? 'current-edition' : ''}">
              <div class="card-top-row">
                <span class="badge ${idx === 0 ? 'badge-accent' : 'badge-neutral'}">${idx === 0 ? 'LATEST EDITION' : 'ARCHIVED EDITION'}</span>
                <span class="muted" style="margin:0; font-family:var(--font-mono); font-size:12px;">${esc(ed.date)}</span>
              </div>
              <h3 style="font-family:var(--font-serif); margin:0; font-size:1.25rem;">${esc(ed.displayDate)}</h3>
              <div class="muted" style="margin:0; font-size:13px;">${esc(ed.edition)} · ${ed.pages} pages</div>
              <p style="margin:4px 0; font-size:13.8px;">${esc(ed.leadHeadline)}</p>
              <div class="badge-row">
                <span class="badge badge-gs2">${ed.counts.prelims} Prelims</span>
                <span class="badge badge-gs3">${ed.counts.mains} Mains</span>
                <span class="badge badge-gs4">${ed.counts.mcqs} MCQs</span>
                <span class="badge badge-gs1">${ed.counts.mainsQuestions} Answers</span>
              </div>
              <div class="muted" style="margin:4px 0 0; font-size:12px;">
                Your activity: <strong>${pCount}</strong> MCQ test${pCount === 1 ? '' : 's'} · <strong>${mCount}</strong> Mains answer${mCount === 1 ? '' : 's'}
              </div>
              <div style="margin-top:auto; padding-top:8px;">
                ${isCurrent
                  ? `<span class="badge badge-gs3">Currently Open</span>`
                  : `<button class="btn btn-primary btn-sm" data-open-edition="${esc(ed.date)}" type="button">Open Historical Edition →</button>`}
              </div>
            </article>
          `;
        }).join('')}
      </div>
    `;

    $$('#tab-archive [data-open-edition]').forEach((b) => {
      b.addEventListener('click', async () => {
        state.activeTab = 'overview';
        await loadEdition(b.dataset.openEdition, true);
        showToast(`Loaded historical edition: ${b.dataset.openEdition}`);
      });
    });
  }

  /* ---------- Modal & Global Events ---------- */
  function openSyncModal() {
    $('#gdrive-webhook-url').value = state.settings.gdriveUrl || '';
    $('#gdrive-secret-key').value = state.settings.gdriveSecret || '';
    $('#gdrive-feedback').classList.add('hidden');
    $('#sync-modal').classList.remove('hidden');
  }

  function closeSyncModal() {
    $('#sync-modal').classList.add('hidden');
  }

  function showModalFeedback(msg, isError = false) {
    const el = $('#gdrive-feedback');
    el.textContent = msg;
    el.classList.toggle('error', isError);
    el.classList.remove('hidden');
  }

  function bindGlobalEvents() {
    $$('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    $('#edition-switcher').addEventListener('change', async (e) => {
      await loadEdition(e.target.value, true);
      showToast(`Switched to edition ${e.target.value}`);
    });

    $('#btn-theme-toggle').addEventListener('click', () => {
      const curr = document.documentElement.getAttribute('data-theme');
      applyTheme(curr === 'dark' ? 'light' : 'dark');
    });

    $('#btn-sync-modal').addEventListener('click', openSyncModal);
    $('#footer-storage-btn').addEventListener('click', openSyncModal);
    $('#close-sync-modal').addEventListener('click', closeSyncModal);
    $('#sync-modal').addEventListener('click', (e) => {
      if (e.target.id === 'sync-modal') closeSyncModal();
    });

    // Export JSON
    $('#btn-export-json').addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(state.store, null, 2)], { type: 'application/json' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `express-upsc-responses-${new Date().toISOString().slice(0, 10)}.json`;
      a.click();
      URL.revokeObjectURL(a.href);
      showToast('Exported all responses to JSON!');
    });

    // Import JSON
    $('#input-import-json').addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const parsed = JSON.parse(reader.result);
          mergeStore(parsed);
          renderAllActive();
          showToast('Imported & merged responses successfully!');
        } catch {
          showToast('Invalid JSON backup file.');
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

    // Save & Test Google Drive URL
    $('#btn-save-gdrive').addEventListener('click', async () => {
      const url = $('#gdrive-webhook-url').value.trim();
      const secret = $('#gdrive-secret-key').value.trim();
      if (!url) {
        state.settings.gdriveUrl = '';
        state.settings.gdriveSecret = '';
        saveSettings();
        showModalFeedback('Cleared Google Drive sync URL. Responses will continue saving locally.');
        return;
      }
      if (!url.startsWith('https://script.google.com/macros/s/')) {
        showModalFeedback('URL must start with https://script.google.com/macros/s/', true);
        return;
      }
      if (secret.length < 16) {
        showModalFeedback('Security requirement: Passphrase must be at least 16 characters and match SECRET_KEY in Code.gs.', true);
        return;
      }
      state.settings.gdriveUrl = url;
      state.settings.gdriveSecret = secret;
      saveSettings();
      showModalFeedback('Testing connection & pulling existing Drive backup...');
      const res = await pullFromGoogleDrive();
      if (res.ok) showModalFeedback('Connected securely! Synced with your Google Drive folder.');
      else showModalFeedback(`Connection failed: ${res.error}. Ensure SECRET_KEY (16+ chars) is set in Code.gs and deployed as a Web App.`, true);
    });

    $('#btn-push-gdrive').addEventListener('click', async () => {
      const res = await syncToGoogleDrive(null, false);
      if (res.ok) showModalFeedback('Pushed all local responses to Google Drive.');
      else showModalFeedback(res.error || 'Enter a valid Apps Script URL first.', true);
    });

    $('#btn-pull-gdrive').addEventListener('click', async () => {
      showModalFeedback('Pulling responses from Google Drive...');
      const res = await pullFromGoogleDrive();
      if (res.ok) showModalFeedback('Pulled & merged responses from Google Drive!');
      else showModalFeedback(`Pull failed: ${res.error}`, true);
    });

    $('#btn-copy-gas').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(GAS_CODE);
        showToast('Copied Code.gs to clipboard!');
      } catch {
        showToast('Select and copy the script from the code block.');
      }
    });
  }

  document.addEventListener('DOMContentLoaded', init);
})();
