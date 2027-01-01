/* ============================================================================
 * app.js — Protected Archive Tracker Viewer
 * Renders Overview, Full Database, By Status/Section, By Content Type,
 * By Console/Tab, Community & Info, multi-facet filters, rich-text devkit
 * checklists, sorting, pagination, export, and detail drawer.
 * ============================================================================ */

(function () {
  'use strict';

  const TA = window.TrackerArchive;
  const STORAGE_KEY = 'archiveTracker.key';
  const STORAGE_REMEMBER = 'archiveTracker.remember';
  const STORAGE_THEME = 'archiveTracker.theme';
  const STORAGE_CACHE = 'archiveTracker.xlsxCache';
  const STORAGE_CACHE_META = 'archiveTracker.xlsxCacheMeta';

  const state = {
    data: null,
    sheetId: null,
    keepKeyInHash: false,
    view: 'overview', // overview | database | info
    viewMode: 'table', // table | cards
    filtersExpanded: false,
    search: '',
    filters: {
      statuses: [], // multi-select: archived | devkit | lost | wanted | other
      tab: '',
      type: '',
      platform: '',
      owner: '',
      studio: '',
      ext: '',
      year: '',
      links: '',
    },
    sortBy: 'sheetOrder', // sheetOrder | title | status | tab | platform | year | links
    sortDir: 'asc',
    filteredItems: [],
    selectedItemId: null,
  };

  const $ = (id) => document.getElementById(id);

  function esc(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function linkifyEscaped(text) {
    const src = String(text == null ? '' : text);
    const re = /(?:https?|pnm):\/\/[^\s<>"')\]}]+/gi;
    let out = '';
    let last = 0;
    let m;
    while ((m = re.exec(src)) !== null) {
      out += esc(src.slice(last, m.index));
      const raw = m[0];
      const trailing = (raw.match(/[.,;:!?]+$/) || [''])[0];
      const urlRaw = raw.slice(0, raw.length - trailing.length);
      const safe = TA.sanitizeUrl(urlRaw);
      if (safe) {
        out += `<a href="${esc(safe)}" target="_blank" rel="noopener noreferrer">${esc(urlRaw)}</a>${esc(trailing)}`;
      } else {
        out += esc(raw);
      }
      last = re.lastIndex;
    }
    out += esc(src.slice(last));
    return out;
  }

  function slugify(s) {
    return String(s || 'archive').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'archive';
  }

  function showToast(msg, ms = 2500) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => el.classList.add('hidden'), ms);
  }

  function formatTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    return d.toLocaleString(undefined, { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  }

  function abToB64(buf) {
    const bytes = new Uint8Array(buf);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    }
    return btoa(bin);
  }

  function b64ToAb(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes.buffer;
  }

  function saveStoredKey(id, remember) {
    sessionStorage.setItem(STORAGE_KEY, id);
    if (remember) {
      localStorage.setItem(STORAGE_KEY, id);
      localStorage.setItem(STORAGE_REMEMBER, '1');
    } else {
      localStorage.removeItem(STORAGE_KEY);
      localStorage.removeItem(STORAGE_REMEMBER);
    }
  }

  function readStoredKey() {
    return sessionStorage.getItem(STORAGE_KEY) || localStorage.getItem(STORAGE_KEY) || null;
  }

  function clearStoredKeyAndCache() {
    sessionStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(STORAGE_REMEMBER);
    localStorage.removeItem(STORAGE_CACHE);
    localStorage.removeItem(STORAGE_CACHE_META);
  }

  function saveCache(buf, meta) {
    try {
      if (localStorage.getItem(STORAGE_REMEMBER) !== '1') return;
      if (buf.byteLength > 2.5 * 1024 * 1024) return;
      localStorage.setItem(STORAGE_CACHE, abToB64(buf));
      localStorage.setItem(STORAGE_CACHE_META, JSON.stringify(meta));
    } catch (_) {}
  }

  function loadCache() {
    try {
      const b64 = localStorage.getItem(STORAGE_CACHE);
      const raw = localStorage.getItem(STORAGE_CACHE_META);
      if (!b64 || !raw || !state.sheetId) return null;
      const meta = JSON.parse(raw);
      if (meta.sheetId !== state.sheetId) return null;
      return { buffer: b64ToAb(b64), meta };
    } catch (_) {
      return null;
    }
  }

  function statusMeta(key) {
    return TA.STATUS_META[key] || TA.STATUS_META.other;
  }

  function setSyncPill(mode, text) {
    $('syncPill').className = `sync-pill ${mode}`;
    $('syncPillText').textContent = text;
  }

  function getDirectShareUrl(id) {
    const target = id || state.sheetId;
    if (!target) return '';
    return `${location.origin}${location.pathname}#key=${encodeURIComponent(target)}`;
  }

  function copyShareLink(id) {
    const url = getDirectShareUrl(id);
    if (!url) return;
    navigator.clipboard?.writeText(url)
      .then(() => showToast('Copied direct #key unlock link'))
      .catch(() => showToast('Clipboard unavailable'));
  }

  // ---------- Gate ----------

  function showGateScreen(errorMsg = '') {
    $('appShell').classList.add('hidden');
    $('gateScreen').classList.remove('hidden');
    document.title = 'Archive Tracker Viewer';
    const errEl = $('gateError');
    if (errorMsg) {
      errEl.textContent = errorMsg;
      errEl.classList.remove('hidden');
    } else {
      errEl.classList.add('hidden');
    }
    setGateLoading(false);
    setTimeout(() => $('gateKeyInput').focus(), 40);
  }

  function setGateLoading(loading) {
    $('gateSubmitBtn').disabled = loading;
    $('gateSubmitText').textContent = loading ? 'Checking key & loading…' : 'Unlock & Load';
  }

  function showAppShell() {
    $('gateScreen').classList.add('hidden');
    $('appShell').classList.remove('hidden');
  }

  function lockAndReset() {
    clearStoredKeyAndCache();
    state.data = null;
    state.sheetId = null;
    state.keepKeyInHash = false;
    state.view = 'overview';
    state.filters = {
      statuses: [], tab: '', type: '', platform: '', owner: '', studio: '', ext: '', year: '', links: '',
    };
    state.sortBy = 'sheetOrder';
    state.sortDir = 'asc';
    state.filtersExpanded = false;
    state.filteredItems = [];
    state.selectedItemId = null;
    state.search = '';
    $('globalSearch').value = '';
    $('gateKeyInput').value = '';
    $('gateRemember').checked = false;
    closeDrawer();
    $('settingsModal').classList.add('hidden');
    history.replaceState(null, '', location.pathname + location.search);
    showGateScreen('');
    showToast('Locked — key and cache cleared');
  }

  // ---------- Hash State ----------

  function readHashState() {
    const hash = location.hash.replace(/^#/, '');
    if (!hash) return { keyFromHash: null };
    const p = new URLSearchParams(hash);
    const rawKey = p.get('key') || p.get('sheet');
    const keyFromHash = rawKey ? TA.extractSheetId(rawKey) : null;
    if (keyFromHash) state.keepKeyInHash = true;

    const view = p.get('view');
    if (['overview', 'database', 'info'].includes(view)) state.view = view;
    if (p.get('status')) state.filters.statuses = p.get('status').split(',').filter(Boolean);
    if (p.get('tab')) state.filters.tab = p.get('tab');
    if (p.get('type')) state.filters.type = p.get('type');
    if (p.get('platform')) state.filters.platform = p.get('platform');
    if (p.get('owner')) state.filters.owner = p.get('owner');
    if (p.get('studio')) state.filters.studio = p.get('studio');
    if (p.get('ext')) state.filters.ext = p.get('ext');
    if (p.get('year')) state.filters.year = p.get('year');
    if (p.get('links')) state.filters.links = p.get('links');
    if (p.get('q')) { state.search = p.get('q'); $('globalSearch').value = state.search; }
    if (p.get('sort')) state.sortBy = p.get('sort');
    if (p.get('dir') === 'asc' || p.get('dir') === 'desc') state.sortDir = p.get('dir');
    return { keyFromHash };
  }

  function writeHashState() {
    if (!state.sheetId) return;
    const p = new URLSearchParams();
    if (state.keepKeyInHash) p.set('key', state.sheetId);
    if (state.view !== 'overview') p.set('view', state.view);
    if (state.filters.statuses.length) p.set('status', state.filters.statuses.join(','));
    if (state.filters.tab) p.set('tab', state.filters.tab);
    if (state.filters.type) p.set('type', state.filters.type);
    if (state.filters.platform) p.set('platform', state.filters.platform);
    if (state.filters.owner) p.set('owner', state.filters.owner);
    if (state.filters.studio) p.set('studio', state.filters.studio);
    if (state.filters.ext) p.set('ext', state.filters.ext);
    if (state.filters.year) p.set('year', state.filters.year);
    if (state.filters.links) p.set('links', state.filters.links);
    if (state.search) p.set('q', state.search);
    if (state.sortBy !== 'sheetOrder') p.set('sort', state.sortBy);
    if (state.sortDir !== 'asc') p.set('dir', state.sortDir);
    const s = p.toString();
    const target = s ? `#${s}` : '';
    if (location.hash !== target) history.replaceState(null, '', target || location.pathname + location.search);
  }

  // ---------- Data Loading ----------

  async function unlockWithKey(rawInput, { remember = false, fromGate = false } = {}) {
    const id = TA.extractSheetId(rawInput);
    if (!id) {
      const msg = 'Invalid key. Paste a full Google Sheets URL or a valid Spreadsheet ID.';
      if (fromGate) showGateScreen(msg);
      else showToast(msg, 3200);
      return false;
    }

    if (fromGate) {
      setGateLoading(true);
      $('gateError').classList.add('hidden');
    } else {
      showAppShell();
      $('loadingState').classList.remove('hidden');
      $('errorState').classList.add('hidden');
      $('appViews').classList.add('hidden');
    }

    try {
      const res = await TA.fetchLiveSheet(id);
      const parsed = await TA.parseXlsxWorkbook(res.buffer, {
        sheetId: res.sheetId,
        sourceMode: 'live',
        title: res.title || undefined,
        fetchedAt: new Date().toISOString(),
      });
      state.sheetId = res.sheetId;
      state.data = parsed;
      saveStoredKey(res.sheetId, remember);
      saveCache(res.buffer, { sheetId: res.sheetId, title: parsed.title, fetchedAt: parsed.fetchedAt });
      if (fromGate) setGateLoading(false);
      showAppShell();
      onDataReady();
      return true;
    } catch (err) {
      console.error(err);
      const msg = err.message || 'Could not load spreadsheet.';
      if (fromGate) {
        showGateScreen(msg);
      } else {
        const cached = loadCache();
        if (cached && state.sheetId === id) {
          try {
            state.data = await TA.parseXlsxWorkbook(cached.buffer, {
              sheetId: cached.meta.sheetId,
              sourceMode: 'cached',
              title: cached.meta.title,
              fetchedAt: cached.meta.fetchedAt,
            });
            showAppShell();
            onDataReady();
            showToast('Offline — showing cached snapshot', 3500);
            return true;
          } catch (_) {}
        }
        $('loadingState').classList.add('hidden');
        $('appViews').classList.add('hidden');
        $('errorState').classList.remove('hidden');
        $('errorMessage').textContent = msg;
        setSyncPill('error', 'Sync failed');
      }
      return false;
    }
  }

  async function loadLiveData(showSpinner = true) {
    if (!state.sheetId) return showGateScreen('');
    if (showSpinner && !state.data) {
      showAppShell();
      $('loadingState').classList.remove('hidden');
      $('errorState').classList.add('hidden');
      $('appViews').classList.add('hidden');
    }
    setSyncPill('loading', 'Syncing…');
    const remember = localStorage.getItem(STORAGE_REMEMBER) === '1';
    const ok = await unlockWithKey(state.sheetId, { remember, fromGate: false });
    if (ok && !showSpinner && state.data) {
      showToast(`Synced ${state.data.stats.totalItems} entries`);
    }
  }

  async function loadFromFile(file) {
    if (!file) return;
    try {
      showAppShell();
      $('loadingState').classList.remove('hidden');
      $('errorState').classList.add('hidden');
      $('appViews').classList.add('hidden');
      const buf = await file.arrayBuffer();
      state.data = await TA.parseXlsxWorkbook(buf, {
        sheetId: state.sheetId || '',
        sourceMode: 'upload',
        title: file.name.replace(/\.xlsx?$/i, ''),
        fetchedAt: new Date().toISOString(),
      });
      onDataReady();
      showToast(`Loaded ${state.data.stats.totalItems} entries from ${file.name}`);
    } catch (err) {
      showGateScreen(`Could not parse ${file.name}: ${err.message}`);
    }
  }

  function onDataReady() {
    $('loadingState').classList.add('hidden');
    $('errorState').classList.add('hidden');
    $('appViews').classList.remove('hidden');

    const d = state.data;
    document.title = `${d.title} — Tracker`;
    $('brandTitle').textContent = d.title;
    $('brandSub').textContent = `${d.stats.dataTabCount} data tabs · Live`;
    $('navTotalCount').textContent = d.stats.totalItems;

    $('openSheetLink').href = d.sheetId ? TA.getSheetViewUrl(d.sheetId) : '#';
    $('openSheetLink').classList.toggle('hidden', !d.sheetId);
    $('copyKeyLinkBtn').classList.toggle('hidden', !d.sheetId);

    const inviteUrl = d.community.links[0]?.url;
    if (inviteUrl) {
      $('sidebarInviteLink').href = inviteUrl;
      $('sidebarInviteLink').classList.remove('hidden');
    } else {
      $('sidebarInviteLink').classList.add('hidden');
    }

    if (d.sourceMode === 'live') {
      setSyncPill('live', `Live · ${d.stats.totalItems} items`);
      $('footerSyncInfo').textContent = `Synced ${formatTime(d.fetchedAt)}`;
    } else if (d.sourceMode === 'cached') {
      setSyncPill('cached', `Cached · ${d.stats.totalItems}`);
      $('footerSyncInfo').textContent = `Cached ${formatTime(d.fetchedAt)}`;
    } else {
      setSyncPill('cached', `File · ${d.stats.totalItems} items`);
      $('footerSyncInfo').textContent = 'Loaded local file';
    }

    renderSidebar();
    recomputeAndRender();
  }

  // ---------- Filtering & Sorting ----------

  function clearAllFilters() {
    state.search = '';
    $('globalSearch').value = '';
    state.filters = {
      statuses: [], tab: '', type: '', platform: '', owner: '', studio: '', ext: '', year: '', links: '',
    };
    state.page = 1;
    recomputeAndRender();
  }

  function computeFiltered() {
    if (!state.data) return [];
    const f = state.filters;
    const tokens = state.search.trim().toLowerCase().split(/\s+/).filter(Boolean);

    const list = state.data.items.filter((it) => {
      if (f.statuses.length && !f.statuses.includes(it.statusCategory)) return false;
      if (f.tab && it.tab !== f.tab) return false;
      if (f.type && !it.types.includes(f.type)) return false;
      if (f.platform && !it.platforms.includes(f.platform)) return false;
      if (f.owner && it.owner !== f.owner) return false;
      if (f.studio && it.studio !== f.studio) return false;
      if (f.ext && it.fileExt !== f.ext) return false;
      if (f.year && String(it.year || '') !== String(f.year)) return false;
      if (f.links === 'yes' && it.linkCount === 0) return false;
      if (f.links === 'no' && it.linkCount > 0) return false;
      for (const tok of tokens) {
        if (!it.searchBlob.includes(tok)) return false;
      }
      return true;
    });

    const dir = state.sortDir === 'desc' ? -1 : 1;
    const cmp = (a, b) => {
      const sa = String(a || '').trim();
      const sb = String(b || '').trim();
      if (!sa && !sb) return 0;
      if (!sa) return 1;
      if (!sb) return -1;
      return sa.localeCompare(sb, undefined, { numeric: true, sensitivity: 'base' }) * dir;
    };

    list.sort((a, b) => {
      let r = 0;
      switch (state.sortBy) {
        case 'title': r = cmp(a.title, b.title); break;
        case 'status': r = (statusMeta(a.statusCategory).order - statusMeta(b.statusCategory).order) * dir; break;
        case 'tab': r = cmp(a.tab, b.tab); break;
        case 'platform': r = cmp(a.platformLabel, b.platformLabel); break;
        case 'year':
          if (!a.year && !b.year) r = 0;
          else if (!a.year) return 1;
          else if (!b.year) return -1;
          else r = (a.year - b.year) * dir;
          break;
        case 'links': r = (a.linkCount - b.linkCount) * dir; break;
        default: r = (a.sheetOrder - b.sheetOrder) * dir; break;
      }
      return r || (a.sheetOrder - b.sheetOrder);
    });
    return list;
  }

  function recomputeAndRender() {
    state.filteredItems = computeFiltered();
    writeHashState();
    updateSidebarActive();
    renderView();
  }

  function navigateTo(view, patch = {}) {
    state.view = view;
    if (patch.resetFilters) {
      state.filters = { statuses: [], tab: '', type: '', platform: '', owner: '', studio: '', ext: '', year: '', links: '' };
    }
    if (patch.filters) Object.assign(state.filters, patch.filters);
    state.page = 1;
    closeMobileSidebar();
    recomputeAndRender();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  // ---------- Sidebar ----------

  function renderSidebar() {
    const d = state.data;
    $('sidebarTypeList').innerHTML = d.facets.types.map((t) => `
      <button class="nav-subitem" data-quick-type="${esc(t.value)}" title="${esc(t.value)}">
        <span class="nav-label">${esc(t.value)}</span>
        <span class="nav-subitem-count">${t.count}</span>
      </button>
    `).join('');
    $('sidebarTypeList').querySelectorAll('[data-quick-type]').forEach((b) => {
      b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { type: b.getAttribute('data-quick-type') } }));
    });
  }

  function updateSidebarActive() {
    document.querySelectorAll('.nav-item[data-view]').forEach((el) => {
      el.classList.toggle('active', el.getAttribute('data-view') === state.view && !(state.view === 'database' && state.filters.type));
    });
    document.querySelectorAll('[data-quick-type]').forEach((el) => {
      el.classList.toggle('active', state.view === 'database' && state.filters.type === el.getAttribute('data-quick-type'));
    });
  }

  function closeMobileSidebar() {
    $('sidebar').classList.remove('open');
    $('sidebarBackdrop').classList.remove('open');
  }

  // ---------- Views ----------

  function renderView() {
    if (!state.data) return;
    const root = $('appViews');
    const isDb = state.view === 'database';
    const contentEl = document.querySelector('.content');
    if (contentEl) contentEl.classList.toggle('db-mode', isDb);
    root.classList.toggle('db-mode', isDb);

    if (state.view === 'overview') renderOverview(root);
    else if (state.view === 'info') renderInfoView(root);
    else renderDatabaseView(root);
  }

  function renderNoticeBanner() {
    const d = state.data;
    const parts = [];
    if (d.sourceMode === 'cached') {
      parts.push(`<div class="notice-banner"><span>Showing cached snapshot from <strong>${esc(formatTime(d.fetchedAt))}</strong>.</span><button class="btn btn-sm btn-secondary" data-action="refresh">Retry live sync</button></div>`);
    }
    if (d.notices.length && d.community.links.length) {
      const n = d.notices[0];
      const inv = d.community.links[0];
      parts.push(`<div class="notice-banner"><span>${esc(n.text)}</span><a class="btn btn-sm btn-secondary" href="${esc(inv.url)}" target="_blank" rel="noopener noreferrer">Open Community Invite</a></div>`);
    }
    return parts.join('');
  }

  function renderOverview(root) {
    const d = state.data;
    const st = d.stats;
    const countOf = (k) => (d.facets.statuses.find((s) => s.key === k) || {}).count || 0;

    const stacked = d.facets.statuses.map((s) => {
      const pct = st.totalItems ? (s.count / st.totalItems) * 100 : 0;
      return `<div class="status-bar-seg ${s.dot}" style="width:${pct.toFixed(2)}%" data-jump-status="${esc(s.key)}" title="${esc(s.label)}: ${s.count}"></div>`;
    }).join('');

    const statusRows = d.facets.statuses.map((s) => {
      const pct = st.totalItems ? Math.round((s.count / st.totalItems) * 100) : 0;
      return `
        <button class="dist-row" data-jump-status="${esc(s.key)}">
          <span style="display:flex;align-items:center;gap:8px;min-width:0;"><span class="status-dot ${s.dot}"></span><span>${esc(s.label)}</span></span>
          <span class="bar-track"><span class="bar-fill ${s.dot}" style="width:${Math.max(2, pct)}%;"></span></span>
          <span class="dist-num">${s.count} · ${pct}%</span>
        </button>
      `;
    }).join('');

    const maxType = d.facets.types[0]?.count || 1;
    const typeRows = d.facets.types.map((t) => `
      <button class="dist-row" data-jump-type="${esc(t.value)}">
        <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(t.value)}</span>
        <span class="bar-track"><span class="bar-fill" style="width:${Math.max(3, Math.round((t.count / maxType) * 100))}%;background:var(--accent-gradient);"></span></span>
        <span class="dist-num">${t.count}</span>
      </button>
    `).join('');

    const tabCards = d.dataTabs.map((t) => `
      <button class="dir-card" data-jump-tab="${esc(t.name)}">
        <div class="dir-card-top">
          <div class="dir-card-title">${esc(t.name)}</div>
          <div class="dir-card-count">${t.rowCount}</div>
        </div>
        <div class="dir-card-meta">${t.headers.length} columns · Header row ${t.headerRowNum}</div>
      </button>
    `).join('');

    const devTotals = st.devkitStatusTotals;
    const devSummary = Object.keys(devTotals).length ? `
      <section class="panel">
        <div class="panel-header">
          <div>
            <h2 class="panel-title">Devkit Content Checklist Summary</h2>
            <div class="panel-sub">Automatically extracted from rich-text font colors in Devkit Content</div>
          </div>
          <button class="btn btn-ghost btn-sm" data-jump-status="devkit">Open Devkits →</button>
        </div>
        <div class="status-pills-row">
          ${Object.entries(devTotals).map(([k, v]) => {
            const m = TA.DEVKIT_ITEM_META[k] || TA.DEVKIT_ITEM_META.unknown;
            return `<span class="status-badge ${m.badge}"><span class="status-dot ${m.dot}"></span>${esc(m.label)}: ${v}</span>`;
          }).join('')}
        </div>
      </section>
    ` : '';

    root.innerHTML = `
      ${renderNoticeBanner()}
      <div class="page-header">
        <div>
          <div class="page-eyebrow">Auto-Synced Archive Tracker</div>
          <h1 class="page-title">${esc(d.title)}</h1>
          <p class="page-subtitle">Live across <strong>${st.dataTabCount}</strong> data tabs, <strong>${st.totalItems}</strong> tracked entries, and <strong>${st.uniqueTypes}</strong> content type tags.</p>
        </div>
        <div class="page-actions">
          <button class="btn btn-primary" data-action="go-database">Open Full Database →</button>
        </div>
      </div>

      <div class="kpi-grid">
        <button class="kpi-card" data-action="go-database">
          <div class="kpi-label">Total Entries</div>
          <div class="kpi-value">${st.totalItems}</div>
          <div class="kpi-foot">${st.dataTabCount} tabs · ${st.uniquePlatforms} platforms</div>
        </button>
        <button class="kpi-card" data-jump-status="archived">
          <div class="kpi-label"><span class="status-dot dot-archived"></span>Archived</div>
          <div class="kpi-value">${countOf('archived')}</div>
          <div class="kpi-foot">${st.totalItems ? Math.round((countOf('archived') / st.totalItems) * 100) : 0}% of tracker</div>
        </button>
        <button class="kpi-card" data-jump-status="devkit">
          <div class="kpi-label"><span class="status-dot dot-devkit"></span>Devkit Dumps</div>
          <div class="kpi-value">${countOf('devkit')}</div>
          <div class="kpi-foot">Color-coded checklists</div>
        </button>
        <button class="kpi-card" data-jump-status="lost">
          <div class="kpi-label"><span class="status-dot dot-lost"></span>Lost Media</div>
          <div class="kpi-value">${countOf('lost')}</div>
          <div class="kpi-foot">Previously online</div>
        </button>
        <button class="kpi-card" data-jump-status="wanted">
          <div class="kpi-label"><span class="status-dot dot-wanted"></span>Wanted Media</div>
          <div class="kpi-value">${countOf('wanted')}</div>
          <div class="kpi-foot">Known, unarchived</div>
        </button>
        <button class="kpi-card" data-kpi="links">
          <div class="kpi-label">Extracted Links</div>
          <div class="kpi-value">${st.totalLinks}</div>
          <div class="kpi-foot">${st.withLinks} entries linked</div>
        </button>
      </div>

      ${devSummary}

      <div class="overview-grid">
        <section class="panel">
          <div class="panel-header">
            <div><h2 class="panel-title">Status / Section Breakdown</h2><div class="panel-sub">Click any row to filter Full Database</div></div>
          </div>
          <div class="status-bar-stacked">${stacked}</div>
          <div class="dist-list">${statusRows}</div>
        </section>

        <section class="panel">
          <div class="panel-header">
            <div><h2 class="panel-title">Top Content Types</h2><div class="panel-sub">All ${st.uniqueTypes} tags parsed from comma-separated cells</div></div>
            <button class="btn btn-ghost btn-sm" data-action="go-database">View all →</button>
          </div>
          <div class="dist-list">${typeRows}</div>
        </section>
      </div>

      <section class="panel">
        <div class="panel-header">
          <div><h2 class="panel-title">Workbook Tabs</h2><div class="panel-sub">Discovered automatically from the live Google Sheet</div></div>
        </div>
        <div class="directory-grid">${tabCards}</div>
      </section>
    `;

    bindJumpHandlers(root);
  }

  function renderInfoView(root) {
    const d = state.data;
    const lines = d.community.lines.length
      ? d.community.lines.map((l) => `<p style="margin:0 0 8px;">${esc(l)}</p>`).join('')
      : '<p class="panel-sub">No community/invite tab detected.</p>';
    const links = d.community.links.length
      ? `<div class="drawer-links-grid">${d.community.links.map((l) => `<a class="drawer-link-card" href="${esc(l.url)}" target="_blank" rel="noopener noreferrer"><span>${esc(l.url)}</span><span class="drawer-link-domain">${esc(l.domain)}</span></a>`).join('')}</div>`
      : '';

    const diagRows = d.tabs.map((t) => `
      <tr>
        <td><strong>${esc(t.name)}</strong></td>
        <td class="cell-mono">${esc(t.kind)}</td>
        <td class="cell-mono">${t.headerRowNum || '—'}</td>
        <td class="cell-mono">${t.rowCount}</td>
        <td style="font-size:11.5px;color:var(--text-secondary);">${esc(t.headers.join(', ') || '—')}</td>
      </tr>
    `).join('');

    root.innerHTML = `
      <div class="page-header">
        <div>
          <div class="page-eyebrow">Source &amp; Diagnostics</div>
          <h1 class="page-title">Info</h1>
          <p class="page-subtitle">Live metadata parsed directly from the unlocked workbook.</p>
        </div>
        <div class="page-actions">
          ${d.sheetId ? `<a class="btn btn-primary" href="${esc(TA.getSheetViewUrl(d.sheetId))}" target="_blank" rel="noopener noreferrer">Open Google Sheet</a>` : ''}
          <button class="btn btn-secondary" data-action="refresh">Refresh Now</button>
        </div>
      </div>
      <div class="about-grid">
        <section class="panel">
          <div class="panel-header"><h2 class="panel-title">From Tab: ${esc(d.community.tabName || 'Community')}</h2></div>
          ${lines}
          ${links}
        </section>
        <section class="panel">
          <div class="panel-header"><h2 class="panel-title">Sync Details</h2></div>
          <dl class="drawer-kv" style="grid-template-columns:120px 1fr;">
            <dt>Mode</dt><dd>${esc(d.sourceMode)}</dd>
            <dt>Last Synced</dt><dd>${esc(formatTime(d.fetchedAt))}</dd>
            <dt>Total Tabs</dt><dd>${d.stats.totalTabs} (${d.stats.dataTabCount} data)</dd>
            <dt>Total Entries</dt><dd>${d.stats.totalItems}</dd>
            <dt>Extracted Links</dt><dd>${d.stats.totalLinks}</dd>
          </dl>
        </section>
      </div>
      <section class="panel">
        <div class="panel-header"><h2 class="panel-title">Detected Tabs &amp; Schemas</h2></div>
        <div style="overflow:auto;">
          <table class="diagnostics-table">
            <thead><tr><th>Tab</th><th>Type</th><th>Header Row</th><th>Rows</th><th>Columns</th></tr></thead>
            <tbody>${diagRows}</tbody>
          </table>
        </div>
      </section>
    `;
    bindJumpHandlers(root);
  }

  function renderDatabaseView(root) {
    const d = state.data;
    const f = state.filters;

    const statusPills = d.facets.statuses.map((s) => `
      <button class="filter-pill ${f.statuses.includes(s.key) ? 'active' : ''}" data-filter-status="${esc(s.key)}">
        <span class="status-dot ${s.dot}"></span>
        <span>${esc(s.label)}</span>
        <span class="pill-count">${s.count}</span>
      </button>
    `).join('');

    const opts = (arr, sel, fmt) => arr.map((x) => {
      const val = typeof x === 'object' ? x.value : x;
      const lbl = fmt ? fmt(x) : (typeof x === 'object' ? `${x.value} (${x.count})` : String(x));
      return `<option value="${esc(val)}" ${String(sel) === String(val) ? 'selected' : ''}>${esc(lbl)}</option>`;
    }).join('');

    const chips = [];
    if (state.search) chips.push({ label: `Search: "${state.search}"`, clear: 'search' });
    f.statuses.forEach((k) => chips.push({ label: `Status: ${statusMeta(k).label}`, clear: `status:${k}` }));
    if (f.tab) chips.push({ label: `Tab: ${f.tab}`, clear: 'tab' });
    if (f.type) chips.push({ label: `Type: ${f.type}`, clear: 'type' });
    if (f.platform) chips.push({ label: `Platform: ${f.platform}`, clear: 'platform' });
    if (f.owner) chips.push({ label: `Owner: ${f.owner}`, clear: 'owner' });
    if (f.studio) chips.push({ label: `Studio: ${f.studio}`, clear: 'studio' });
    if (f.ext) chips.push({ label: `Format: .${f.ext}`, clear: 'ext' });
    if (f.year) chips.push({ label: `Year: ${f.year}`, clear: 'year' });
    if (f.links === 'yes') chips.push({ label: 'Has links', clear: 'links' });
    if (f.links === 'no') chips.push({ label: 'No links', clear: 'links' });

    const total = state.filteredItems.length;
    const allItems = state.filteredItems;
    const extraFilterCount = [f.tab, f.platform, f.owner, f.studio, f.ext, f.year, f.links].filter(Boolean).length;

    let resultsHtml = '';
    if (total === 0) {
      resultsHtml = `<div class="empty-state"><h3>No matching entries</h3><p>Try adjusting your search or clearing active filters.</p><button class="btn btn-primary" id="emptyClearBtn">Clear all filters</button></div>`;
    } else if (state.viewMode === 'cards') {
      resultsHtml = `<div class="cards-scroll-wrap"><div class="item-cards-grid">${allItems.map(renderCard).join('')}</div></div>`;
    } else {
      resultsHtml = renderTable(allItems);
    }

    root.innerHTML = `
      ${renderNoticeBanner()}
      <div class="db-compact-bar">
        <div class="db-compact-left">
          <span class="db-title-inline">${f.tab ? esc(f.tab) : 'Full Database'}</span>
          <span class="db-count-pill"><strong>${total}</strong> / ${d.stats.totalItems}</span>
          <div class="status-pills-row">${statusPills}</div>
        </div>
        <div class="db-compact-right">
          <select id="fType" class="filter-select filter-select-inline" aria-label="Content Type">
            <option value="">All types</option>
            ${opts(d.facets.types, f.type)}
          </select>
          <select id="sortSelect" class="filter-select filter-select-inline" aria-label="Sort">
            <option value="sheetOrder:asc" ${state.sortBy === 'sheetOrder' && state.sortDir === 'asc' ? 'selected' : ''}>Sort: Sheet order</option>
            <option value="title:asc" ${state.sortBy === 'title' && state.sortDir === 'asc' ? 'selected' : ''}>Title A → Z</option>
            <option value="title:desc" ${state.sortBy === 'title' && state.sortDir === 'desc' ? 'selected' : ''}>Title Z → A</option>
            <option value="status:asc" ${state.sortBy === 'status' && state.sortDir === 'asc' ? 'selected' : ''}>Status</option>
            <option value="tab:asc" ${state.sortBy === 'tab' && state.sortDir === 'asc' ? 'selected' : ''}>Tab A → Z</option>
            <option value="platform:asc" ${state.sortBy === 'platform' && state.sortDir === 'asc' ? 'selected' : ''}>Platform A → Z</option>
            <option value="year:desc" ${state.sortBy === 'year' && state.sortDir === 'desc' ? 'selected' : ''}>Year (Newest)</option>
            <option value="year:asc" ${state.sortBy === 'year' && state.sortDir === 'asc' ? 'selected' : ''}>Year (Oldest)</option>
            <option value="links:desc" ${state.sortBy === 'links' && state.sortDir === 'desc' ? 'selected' : ''}>Most links</option>
          </select>
          <button class="btn btn-secondary btn-sm filter-toggle-btn ${state.filtersExpanded || extraFilterCount ? 'active' : ''}" id="toggleFiltersBtn" type="button" aria-expanded="${state.filtersExpanded ? 'true' : 'false'}">
            <span>Filters</span>
            ${extraFilterCount ? `<span class="filter-badge-dot">${extraFilterCount}</span>` : ''}
            <span>${state.filtersExpanded ? '▴' : '▾'}</span>
          </button>
          <div class="segmented">
            <button data-viewmode="table" class="${state.viewMode === 'table' ? 'active' : ''}">Table</button>
            <button data-viewmode="cards" class="${state.viewMode === 'cards' ? 'active' : ''}">Cards</button>
          </div>
          <button class="btn btn-ghost btn-sm" id="exportCsvBtn" title="Export CSV" style="height:30px;padding:0 9px;font-size:11.5px;">CSV</button>
          <button class="btn btn-ghost btn-sm" id="exportJsonBtn" title="Export JSON" style="height:30px;padding:0 9px;font-size:11.5px;">JSON</button>
        </div>
      </div>

      ${state.filtersExpanded ? `
        <section class="filter-drawer">
          <div class="filter-controls-grid">
            <div class="filter-field">
              <label for="fTab">Tab</label>
              <select id="fTab" class="filter-select"><option value="">All tabs (${d.dataTabs.length})</option>${d.dataTabs.map((t) => `<option value="${esc(t.name)}" ${f.tab === t.name ? 'selected' : ''}>${esc(t.name)} (${t.rowCount})</option>`).join('')}</select>
            </div>
            <div class="filter-field">
              <label for="fPlatform">Console / Platform</label>
              <select id="fPlatform" class="filter-select"><option value="">All platforms</option>${opts(d.facets.platforms, f.platform)}</select>
            </div>
            <div class="filter-field">
              <label for="fOwner">Owner</label>
              <select id="fOwner" class="filter-select"><option value="">All owners</option>${opts(d.facets.owners, f.owner)}</select>
            </div>
            <div class="filter-field">
              <label for="fStudio">Studio</label>
              <select id="fStudio" class="filter-select"><option value="">All studios</option>${opts(d.facets.studios, f.studio)}</select>
            </div>
            <div class="filter-field">
              <label for="fExt">File Format</label>
              <select id="fExt" class="filter-select"><option value="">Any format</option>${opts(d.facets.fileExts, f.ext, (x) => `.${x.value} (${x.count})`)}</select>
            </div>
            <div class="filter-field">
              <label for="fYear">Year</label>
              <select id="fYear" class="filter-select"><option value="">All years</option>${opts(d.facets.years, f.year, (y) => String(y))}</select>
            </div>
            <div class="filter-field">
              <label for="fLinks">Links</label>
              <select id="fLinks" class="filter-select">
                <option value="">Any</option>
                <option value="yes" ${f.links === 'yes' ? 'selected' : ''}>With links</option>
                <option value="no" ${f.links === 'no' ? 'selected' : ''}>No links</option>
              </select>
            </div>
          </div>
        </section>
      ` : ''}

      ${chips.length ? `
        <div class="filter-summary-bar">
          <div class="active-chips">${chips.map((c) => `<span class="active-chip">${esc(c.label)}<button data-remove-chip="${esc(c.clear)}">&times;</button></span>`).join('')}</div>
          <button class="btn btn-ghost btn-sm" id="clearAllBtn" style="height:24px;padding:0 8px;font-size:11px;">Clear all</button>
        </div>
      ` : ''}

      ${resultsHtml}
    `;

    bindDatabaseEvents(root);
    bindJumpHandlers(root);
  }

  function renderSortTh(key, label) {
    const active = state.sortBy === key;
    const arrow = active ? (state.sortDir === 'asc' ? '▲' : '▼') : '↕';
    return `<th class="sortable ${active ? 'sort-active' : ''}" data-sort-col="${key}">${esc(label)}<span class="sort-indicator">${arrow}</span></th>`;
  }

  function renderTable(items) {
    const rows = items.map((it) => {
      const sm = statusMeta(it.statusCategory);
      const tags = it.types.map((t) => `<span class="type-tag" data-inline-type="${esc(t)}">${esc(t)}</span>`).join('');
      const links = it.links.slice(0, 2).map((l) => `<a class="link-pill" href="${esc(l.url)}" target="_blank" rel="noopener noreferrer" data-stop-row>${esc(l.domain)}</a>`).join('');
      const extraLinks = it.links.length > 2 ? `<span class="link-pill" style="color:var(--text-muted);">+${it.links.length - 2}</span>` : '';
      const subParts = [];
      if (it.fileExt) subParts.push(`<span class="ext-badge">.${esc(it.fileExt)}</span>`);
      if (it.platformLabel) subParts.push(`<span>${esc(it.platformLabel)}</span>`);
      if (it.owner) subParts.push(`<span>Owner: ${esc(it.owner)}</span>`);
      if (it.studio) subParts.push(`<span>${esc(it.studio)}</span>`);

      const devCountBadges = Object.entries(it.devkitCounts).map(([k, v]) => {
        const m = TA.DEVKIT_ITEM_META[k] || TA.DEVKIT_ITEM_META.unknown;
        return `<span class="status-badge ${m.badge}" style="font-size:10px;padding:1px 6px;">${v} ${esc(m.label)}</span>`;
      }).join('');

      return `
        <tr data-item-id="${it.id}">
          <td>
            <div class="cell-title">${esc(it.title)}</div>
            ${subParts.length ? `<div class="cell-sub">${subParts.join('')}</div>` : ''}
          </td>
          <td><span class="status-badge ${sm.badge}"><span class="status-dot ${sm.dot}"></span>${esc(sm.label)}</span></td>
          <td>${tags ? `<div class="tag-list">${tags}</div>` : (devCountBadges ? `<div class="tag-list">${devCountBadges}</div>` : '<span class="cell-muted">—</span>')}</td>
          <td class="cell-mono">${it.year || '<span class="cell-muted">—</span>'}</td>
          <td>${links ? `<div class="link-pills">${links}${extraLinks}</div>` : '<span class="cell-muted">—</span>'}</td>
          <td>${it.description ? `<div class="cell-notes">${esc(it.description)}</div>` : '<span class="cell-muted">—</span>'}</td>
        </tr>
      `;
    }).join('');

    return `
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              ${renderSortTh('title', 'Name / Archive')}
              ${renderSortTh('status', 'Status / Section')}
              <th>Types / Checklist</th>
              ${renderSortTh('year', 'Year')}
              ${renderSortTh('links', 'Links')}
              <th>Details / Description</th>
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
      </div>
    `;
  }

  function renderCard(it) {
    const sm = statusMeta(it.statusCategory);
    const tags = it.types.map((t) => `<span class="type-tag" data-inline-type="${esc(t)}">${esc(t)}</span>`).join('');
    const links = it.links.slice(0, 3).map((l) => `<a class="link-pill" href="${esc(l.url)}" target="_blank" rel="noopener noreferrer" data-stop-row>${esc(l.domain)}</a>`).join('');
    const meta = [it.tab];
    if (it.platformLabel) meta.push(it.platformLabel);
    if (it.year) meta.push(String(it.year));
    if (it.owner) meta.push(`Owner: ${it.owner}`);

    return `
      <article class="item-card" data-item-id="${it.id}">
        <div class="item-card-head">
          <div class="item-card-title">${esc(it.title)}</div>
          <span class="status-badge ${sm.badge}" style="flex-shrink:0;"><span class="status-dot ${sm.dot}"></span>${esc(sm.label)}</span>
        </div>
        <div class="cell-sub">${meta.map((m) => `<span>${esc(m)}</span>`).join(' · ')}</div>
        ${tags ? `<div class="tag-list">${tags}</div>` : ''}
        ${links ? `<div class="link-pills">${links}</div>` : ''}
        ${it.description ? `<div class="item-card-notes">${esc(it.description)}</div>` : ''}
      </article>
    `;
  }

  function bindDatabaseEvents(root) {
    root.querySelectorAll('[data-filter-status]').forEach((b) => {
      b.addEventListener('click', () => {
        const k = b.getAttribute('data-filter-status');
        const idx = state.filters.statuses.indexOf(k);
        if (idx >= 0) state.filters.statuses.splice(idx, 1);
        else state.filters.statuses.push(k);
        state.page = 1;
        recomputeAndRender();
      });
    });

    const bindSel = (id, key) => {
      const el = root.querySelector(`#${id}`);
      if (el) el.addEventListener('change', () => { state.filters[key] = el.value; state.page = 1; recomputeAndRender(); });
    };
    bindSel('fTab', 'tab');
    bindSel('fType', 'type');
    bindSel('fPlatform', 'platform');
    bindSel('fOwner', 'owner');
    bindSel('fStudio', 'studio');
    bindSel('fExt', 'ext');
    bindSel('fYear', 'year');
    bindSel('fLinks', 'links');

    root.querySelectorAll('[data-remove-chip]').forEach((b) => {
      b.addEventListener('click', () => {
        const spec = b.getAttribute('data-remove-chip');
        if (spec === 'search') { state.search = ''; $('globalSearch').value = ''; }
        else if (spec.startsWith('status:')) state.filters.statuses = state.filters.statuses.filter((x) => x !== spec.slice(7));
        else state.filters[spec] = '';
        state.page = 1;
        recomputeAndRender();
      });
    });

    root.querySelector('#clearAllBtn')?.addEventListener('click', clearAllFilters);
    root.querySelector('#emptyClearBtn')?.addEventListener('click', clearAllFilters);

    root.querySelector('#sortSelect')?.addEventListener('change', (e) => {
      const [by, dir] = e.target.value.split(':');
      state.sortBy = by; state.sortDir = dir || 'asc'; state.page = 1; recomputeAndRender();
    });

    root.querySelector('#toggleFiltersBtn')?.addEventListener('click', () => {
      state.filtersExpanded = !state.filtersExpanded;
      renderDatabaseView(root);
    });

    root.querySelectorAll('[data-sort-col]').forEach((th) => {
      th.addEventListener('click', () => {
        const col = th.getAttribute('data-sort-col');
        if (state.sortBy === col) state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
        else { state.sortBy = col; state.sortDir = (col === 'year' || col === 'links') ? 'desc' : 'asc'; }
        recomputeAndRender();
      });
    });

    root.querySelectorAll('[data-viewmode]').forEach((b) => {
      b.addEventListener('click', () => { state.viewMode = b.getAttribute('data-viewmode'); renderDatabaseView(root); });
    });

    root.querySelectorAll('[data-inline-type]').forEach((el) => {
      el.addEventListener('click', (e) => { e.stopPropagation(); state.filters.type = el.getAttribute('data-inline-type'); recomputeAndRender(); });
    });
    root.querySelectorAll('[data-stop-row]').forEach((el) => el.addEventListener('click', (e) => e.stopPropagation()));
    root.querySelectorAll('[data-item-id]').forEach((el) => el.addEventListener('click', () => openDrawer(parseInt(el.getAttribute('data-item-id'), 10))));

    root.querySelector('#exportCsvBtn')?.addEventListener('click', exportCsv);
    root.querySelector('#exportJsonBtn')?.addEventListener('click', exportJson);
  }

  function bindJumpHandlers(root) {
    root.querySelectorAll('[data-action="refresh"]').forEach((b) => b.addEventListener('click', () => loadLiveData(false)));
    root.querySelectorAll('[data-action="go-database"]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true })));
    root.querySelectorAll('[data-kpi="links"]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { links: 'yes' } })));
    root.querySelectorAll('[data-jump-status]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { statuses: [b.getAttribute('data-jump-status')] } })));
    root.querySelectorAll('[data-jump-type]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { type: b.getAttribute('data-jump-type') } })));
    root.querySelectorAll('[data-jump-tab]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { tab: b.getAttribute('data-jump-tab') } })));
    root.querySelectorAll('[data-jump-platform]').forEach((b) => b.addEventListener('click', () => navigateTo('database', { resetFilters: true, filters: { platform: b.getAttribute('data-jump-platform') } })));
  }

  // ---------- Detail Drawer ----------

  function openDrawer(id) {
    const it = state.data?.items.find((x) => x.id === id);
    if (!it) return;
    state.selectedItemId = id;
    const list = state.filteredItems.length ? state.filteredItems : state.data.items;
    const idx = list.findIndex((x) => x.id === id);
    $('drawerPrevBtn').disabled = idx <= 0;
    $('drawerNextBtn').disabled = idx === -1 || idx >= list.length - 1;

    const sm = statusMeta(it.statusCategory);
    $('drawerHeaderMeta').innerHTML = `<span class="tab-chip" id="drwTabBtn">${esc(it.tab)}</span><span class="cell-mono" style="font-size:11.5px;color:var(--text-muted);">Row ${it.rowNum}</span>`;

    const typeTags = it.types.map((t) => `<span class="type-tag">${esc(t)}</span>`).join('');
    const linksHtml = it.links.length ? `
      <div class="drawer-section">
        <h3 class="drawer-section-title">Links &amp; Archives (${it.links.length})</h3>
        <div class="drawer-links-grid">
          ${it.links.map((l) => `<a class="drawer-link-card" href="${esc(l.url)}" target="_blank" rel="noopener noreferrer"><span>${esc(l.label)}</span><span class="drawer-link-domain">${esc(l.domain)}</span></a>`).join('')}
        </div>
      </div>
    ` : '';

    const devkitHtml = it.devkitItems.length ? `
      <div class="drawer-section">
        <h3 class="drawer-section-title">Devkit Content Checklist (color-coded from sheet)</h3>
        <div class="devkit-checklist">
          ${it.devkitItems.map((di) => `
            <div class="devkit-line">
              <span class="status-badge ${di.badge}" style="flex-shrink:0;"><span class="status-dot ${di.dot}"></span>${esc(di.label)}</span>
              <div class="devkit-line-text">${esc(di.text)}</div>
            </div>
          `).join('')}
        </div>
      </div>
    ` : '';

    const descHtml = it.description && !it.devkitItems.length ? `
      <div class="drawer-section">
        <h3 class="drawer-section-title">Details / Description</h3>
        <div class="drawer-notes-box">${linkifyEscaped(it.description)}</div>
      </div>
    ` : '';

    const rawKv = it.rawFields.map((rf) => `<dt>${esc(rf.header)}</dt><dd>${rf.value ? linkifyEscaped(rf.value) : '<span class="cell-muted">—</span>'}</dd>`).join('');

    $('drawerBody').innerHTML = `
      <h2 class="drawer-title" id="drawerTitle">${esc(it.title)}</h2>
      <div class="drawer-badges">
        <span class="status-badge ${sm.badge}"><span class="status-dot ${sm.dot}"></span>${esc(sm.label)}</span>
        ${it.fileExt ? `<span class="ext-badge">.${esc(it.fileExt)}</span>` : ''}
        ${it.platformLabel ? `<span class="type-tag">${esc(it.platformLabel)}</span>` : ''}
        ${it.year ? `<span class="type-tag">${it.year}</span>` : ''}
        ${typeTags}
      </div>
      ${linksHtml}
      ${devkitHtml}
      ${descHtml}
      <div class="drawer-section">
        <h3 class="drawer-section-title">All Spreadsheet Columns (Row ${it.rowNum})</h3>
        <dl class="drawer-kv">${rawKv}</dl>
      </div>
      <div class="drawer-section" style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="btn btn-secondary btn-sm" id="drwCopyJson">Copy JSON</button>
        <button class="btn btn-ghost btn-sm" id="drwFilterTab">Filter tab: ${esc(it.tab)}</button>
      </div>
    `;

    $('drwTabBtn').addEventListener('click', () => { closeDrawer(); navigateTo('database', { resetFilters: true, filters: { tab: it.tab } }); });
    $('drwFilterTab').addEventListener('click', () => { closeDrawer(); navigateTo('database', { resetFilters: true, filters: { tab: it.tab } }); });
    $('drwCopyJson').addEventListener('click', () => {
      navigator.clipboard?.writeText(JSON.stringify({
        tab: it.tab, row: it.rowNum, title: it.title, status: sm.label, types: it.types,
        platforms: it.platforms, owner: it.owner, studio: it.studio, year: it.year,
        description: it.description, links: it.links,
      }, null, 2)).then(() => showToast('Copied JSON'));
    });

    $('drawerBackdrop').classList.remove('hidden');
    $('detailDrawer').classList.remove('hidden');
  }

  function stepDrawer(delta) {
    if (state.selectedItemId === null) return;
    const list = state.filteredItems.length ? state.filteredItems : state.data.items;
    const idx = list.findIndex((i) => i.id === state.selectedItemId);
    if (idx >= 0 && list[idx + delta]) openDrawer(list[idx + delta].id);
  }

  function closeDrawer() {
    state.selectedItemId = null;
    $('drawerBackdrop').classList.add('hidden');
    $('detailDrawer').classList.add('hidden');
  }

  // ---------- Export ----------

  function download(name, content, mime) {
    const url = URL.createObjectURL(new Blob([content], { type: mime }));
    const a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function csvCell(v) {
    const s = String(v == null ? '' : v).replace(/\r?\n/g, ' | ');
    return /[",]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  }

  function exportCsv() {
    const headers = ['Tab', 'Row', 'Title', 'Status', 'Types', 'Platforms', 'Owner', 'Studio', 'Year', 'Links', 'Description'];
    const lines = [headers.map(csvCell).join(',')];
    for (const it of state.filteredItems) {
      lines.push([it.tab, it.rowNum, it.title, statusMeta(it.statusCategory).label, it.types.join(', '), it.platformLabel, it.owner, it.studio, it.year || '', it.links.map((l) => l.url).join(' ; '), it.description].map(csvCell).join(','));
    }
    download(`${slugify(state.data?.title)}-filtered.csv`, '\uFEFF' + lines.join('\n'), 'text/csv;charset=utf-8');
    showToast(`Exported ${state.filteredItems.length} rows to CSV`);
  }

  function exportJson() {
    download(`${slugify(state.data?.title)}-filtered.json`, JSON.stringify(state.filteredItems, null, 2), 'application/json;charset=utf-8');
    showToast(`Exported ${state.filteredItems.length} entries to JSON`);
  }

  // ---------- Boot ----------

  function init() {
    const savedTheme = localStorage.getItem(STORAGE_THEME) || 'dark';
    const applyTheme = (t) => { document.documentElement.setAttribute('data-theme', t); localStorage.setItem(STORAGE_THEME, t); };
    applyTheme(savedTheme);
    const toggleTheme = () => applyTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark');
    $('themeToggle').addEventListener('click', toggleTheme);
    $('gateThemeToggle').addEventListener('click', toggleTheme);

    const { keyFromHash } = readHashState();
    const initialKey = keyFromHash || readStoredKey();

    $('gateShowKey').addEventListener('change', (e) => { $('gateKeyInput').type = e.target.checked ? 'text' : 'password'; });
    $('gateForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      await unlockWithKey($('gateKeyInput').value.trim(), { remember: $('gateRemember').checked, fromGate: true });
    });
    $('gateFileInput').addEventListener('change', (e) => { loadFromFile(e.target.files[0]); e.target.value = ''; });

    document.querySelectorAll('.nav-item[data-view]').forEach((b) => {
      b.addEventListener('click', () => navigateTo(b.getAttribute('data-view'), b.getAttribute('data-view') === 'database' ? { resetFilters: true } : {}));
    });

    $('typeMenuToggle').addEventListener('click', () => {
      const exp = $('typeMenuToggle').getAttribute('aria-expanded') === 'true';
      $('typeMenuToggle').setAttribute('aria-expanded', String(!exp));
      $('sidebarTypeList').classList.toggle('collapsed', exp);
    });

    $('mobileMenuBtn').addEventListener('click', () => { $('sidebar').classList.add('open'); $('sidebarBackdrop').classList.add('open'); });
    $('sidebarCloseBtn').addEventListener('click', closeMobileSidebar);
    $('sidebarBackdrop').addEventListener('click', closeMobileSidebar);

    let timer = null;
    $('globalSearch').addEventListener('input', (e) => {
      clearTimeout(timer);
      const val = e.target.value;
      timer = setTimeout(() => {
        state.search = val; state.page = 1;
        if (val.trim() && state.view !== 'database') state.view = 'database';
        recomputeAndRender();
      }, 140);
    });

    $('refreshBtn').addEventListener('click', () => loadLiveData(false));
    $('retryBtn').addEventListener('click', () => loadLiveData(true));
    $('errorChangeKeyBtn').addEventListener('click', lockAndReset);
    $('lockBtn').addEventListener('click', lockAndReset);
    $('copyKeyLinkBtn').addEventListener('click', () => copyShareLink(state.sheetId));
    $('fallbackFileInput').addEventListener('change', (e) => loadFromFile(e.target.files[0]));
    $('modalFileInput').addEventListener('change', (e) => { $('settingsModal').classList.add('hidden'); loadFromFile(e.target.files[0]); e.target.value = ''; });

    $('drawerCloseBtn').addEventListener('click', closeDrawer);
    $('drawerBackdrop').addEventListener('click', closeDrawer);
    $('drawerPrevBtn').addEventListener('click', () => stepDrawer(-1));
    $('drawerNextBtn').addEventListener('click', () => stepDrawer(1));

    $('settingsBtn').addEventListener('click', () => {
      $('sheetUrlInput').value = state.sheetId ? TA.getSheetViewUrl(state.sheetId) : '';
      $('settingsModal').classList.remove('hidden');
    });
    $('settingsCloseBtn').addEventListener('click', () => $('settingsModal').classList.add('hidden'));
    $('settingsModal').addEventListener('click', (e) => { if (e.target === $('settingsModal')) $('settingsModal').classList.add('hidden'); });
    $('copyShareModalBtn').addEventListener('click', () => copyShareLink(TA.extractSheetId($('sheetUrlInput').value) || state.sheetId));
    $('saveSheetBtn').addEventListener('click', async () => {
      const id = TA.extractSheetId($('sheetUrlInput').value);
      if (!id) return showToast('Enter a valid Google Sheets URL or ID', 3000);
      $('settingsModal').classList.add('hidden');
      state.data = null;
      await unlockWithKey(id, { remember: localStorage.getItem(STORAGE_REMEMBER) === '1', fromGate: false });
    });
    $('clearCacheBtn').addEventListener('click', lockAndReset);

    document.addEventListener('keydown', (e) => {
      if ($('appShell').classList.contains('hidden')) return;
      const inInput = ['input', 'textarea', 'select'].includes((e.target.tagName || '').toLowerCase());
      if (e.key === 'Escape') {
        if (!$('settingsModal').classList.contains('hidden')) $('settingsModal').classList.add('hidden');
        else if (state.selectedItemId !== null) closeDrawer();
        else closeMobileSidebar();
      } else if ((e.key === '/' && !inInput) || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k')) {
        e.preventDefault(); $('globalSearch').focus(); $('globalSearch').select();
      } else if (state.selectedItemId !== null && !inInput) {
        if (e.key === 'ArrowLeft') stepDrawer(-1);
        if (e.key === 'ArrowRight') stepDrawer(1);
      }
    });

    if (initialKey) {
      state.sheetId = initialKey;
      unlockWithKey(initialKey, { remember: localStorage.getItem(STORAGE_REMEMBER) === '1', fromGate: Boolean(keyFromHash) });
    } else {
      showGateScreen('');
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
