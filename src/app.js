/* global RosterUtils, UlincAutoLogin, XLSX */
(function () {
  'use strict';

  const ULINC_LOGIN_URL = 'https://ulinc.co/login';
  const DEFAULT_SPLIT_RATIO = 0.6667; // Exact 2/3 Ulinc + 1/3 Calendly

  const isElectron = Boolean(window.electronAPI && window.electronAPI.isElectron);
  const isMac = isElectron
    ? window.electronAPI.platform === 'darwin'
    : /Mac|iPod|iPhone|iPad/i.test(navigator.platform || '');

  if (isMac) {
    document.body.classList.add('platform-darwin');
  }

  const SAMPLE_ACCOUNTS = [
    {
      name: 'Sarah Jenkins',
      email: 'sarah.jenkins@growthpod.io',
      code: 'Ulinc#Sarah2026',
      calendar: 'https://calendly.com/acmesales',
      tag: 'Pod A'
    },
    {
      name: 'Marcus Vance',
      email: 'marcus@vanceadvisory.com',
      code: 'Mv!Outreach88',
      calendar: 'https://calendly.com/acmesales/30min',
      tag: 'Pod A'
    },
    {
      name: 'Elena Rostova',
      email: 'elena@nordicscale.co',
      code: 'Nordic$Ulinc9',
      calendar: 'https://calendly.com/acmesales',
      tag: 'Pod B'
    }
  ];

  // =========================================================================
  // Storage Adapter (Electron safeStorage IPC or Browser localStorage fallback)
  // =========================================================================

  const storage = {
    async loadRoster() {
      if (isElectron) {
        return await window.electronAPI.loadRoster();
      }
      try {
        const raw = localStorage.getItem('ulink_viewer_roster_v1');
        return raw ? JSON.parse(raw) : [];
      } catch (_) {
        return [];
      }
    },
    async saveRoster(accounts) {
      if (isElectron) {
        return await window.electronAPI.saveRoster(accounts);
      }
      try {
        localStorage.setItem('ulink_viewer_roster_v1', JSON.stringify(accounts));
      } catch (_) {
        // ignore quota errors in preview
      }
      return true;
    },
    async loadSettings() {
      const defaults = {
        splitRatio: DEFAULT_SPLIT_RATIO,
        calendlyCollapsed: false,
        staggerMs: 3200,
        extensionPath: '',
        snippets: [
          {
            id: 'snip_book',
            shortcut: '/cal',
            label: 'Send Calendly Link',
            body: 'Hi {prospect_first_name}, would love to connect — feel free to grab a time that works best on my calendar here: {calendly}'
          },
          {
            id: 'snip_followup',
            shortcut: '/fu',
            label: 'Quick Follow-up',
            body: 'Hey {prospect_first_name}, just circling back in case a quick 15-min chat makes sense this week: {calendly}'
          }
        ]
      };
      if (isElectron) {
        const loaded = { ...defaults, ...(await window.electronAPI.loadSettings()) };
        if (typeof loaded.staggerMs !== 'number' || loaded.staggerMs < 1500) {
          loaded.staggerMs = 3200;
        }
        return loaded;
      }
      try {
        const raw = localStorage.getItem('ulink_viewer_settings_v1');
        return raw ? { ...defaults, ...JSON.parse(raw) } : defaults;
      } catch (_) {
        return defaults;
      }
    },
    async saveSettings(next) {
      if (isElectron) {
        return await window.electronAPI.saveSettings(next);
      }
      try {
        localStorage.setItem('ulink_viewer_settings_v1', JSON.stringify(next));
      } catch (_) {
        // ignore
      }
      return next;
    }
  };

  // =========================================================================
  // Application State
  // =========================================================================

  const state = {
    roster: [],
    settings: null,
    viewMode: 'roster', // 'roster' | 'workspace'
    rosterSearch: '',
    activeTagFilter: 'ALL',
    showAllCodes: false,
    revealedRows: new Set(),

    // Active mounted tabs keyed by account.id
    tabs: new Map(),
    tabOrder: [],
    activeTabId: null,

    // Staggered anti-429 login queue
    loginQueue: [],
    queueTimer: null,
    queueSafetyTimer: null,
    queueInFlightId: null,
    rateLimitCooldownUntil: 0,
    paletteHighlightIdx: 0
  };

  // DOM References
  const dom = {
    btnToggleRoster: document.getElementById('btn-toggle-roster'),
    rosterCountPill: document.getElementById('roster-count-pill'),
    tabStrip: document.getElementById('account-tab-strip'),
    tabEmptyHint: document.getElementById('tab-empty-hint'),
    queueProgressPill: document.getElementById('queue-progress-pill'),
    queueProgressText: document.getElementById('queue-progress-text'),
    kbdJumpHint: document.getElementById('kbd-jump-hint'),
    btnOpenPalette: document.getElementById('btn-open-palette'),
    btnOpenSnippets: document.getElementById('btn-open-snippets'),

    rosterLayer: document.getElementById('roster-layer'),
    workspaceLayer: document.getElementById('workspace-layer'),
    btnDownloadTemplate: document.getElementById('btn-download-template'),
    btnAddRow: document.getElementById('btn-add-row'),
    btnLaunchTabs: document.getElementById('btn-launch-tabs'),
    launchBtnLabel: document.getElementById('launch-btn-label'),

    excelDropzone: document.getElementById('excel-dropzone'),
    hiddenFileInput: document.getElementById('hidden-file-input'),
    quickPasteInput: document.getElementById('quick-paste-input'),
    btnParsePaste: document.getElementById('btn-parse-paste'),
    btnLoadDemo: document.getElementById('btn-load-demo'),

    rosterSearchInput: document.getElementById('roster-search-input'),
    tagFilterGroup: document.getElementById('tag-filter-group'),
    btnRevealAllCodes: document.getElementById('btn-reveal-all-codes'),
    btnExportRoster: document.getElementById('btn-export-roster'),
    btnClearRoster: document.getElementById('btn-clear-roster'),
    checkboxSelectAll: document.getElementById('checkbox-select-all'),
    rosterTbody: document.getElementById('roster-tbody'),
    emptyRosterState: document.getElementById('empty-roster-state'),
    rosterTable: document.getElementById('roster-table'),
    btnEmptyUpload: document.getElementById('btn-empty-upload'),
    btnEmptySample: document.getElementById('btn-empty-sample'),
    rosterSummaryText: document.getElementById('roster-summary-text'),

    splitWorkspace: document.getElementById('split-workspace'),
    ulincColumn: document.getElementById('ulinc-column'),
    splitResizer: document.getElementById('split-resizer'),
    dragShield: document.getElementById('drag-shield'),
    calendlyColumn: document.getElementById('calendly-column'),
    calendlyCollapsedRail: document.getElementById('calendly-collapsed-rail'),

    btnUlincBack: document.getElementById('btn-ulinc-back'),
    btnUlincForward: document.getElementById('btn-ulinc-forward'),
    btnUlincReload: document.getElementById('btn-ulinc-reload'),
    activeUlincDot: document.getElementById('active-ulinc-dot'),
    activeUlincUrl: document.getElementById('active-ulinc-url'),
    activeUlincBadge: document.getElementById('active-ulinc-badge'),
    btnInsertCalSnippet: document.getElementById('btn-insert-cal-snippet'),
    btnReloginActive: document.getElementById('btn-relogin-active'),
    ulincAlertBanner: document.getElementById('ulinc-alert-banner'),
    ulincAlertText: document.getElementById('ulinc-alert-text'),
    btnEditActiveCreds: document.getElementById('btn-edit-active-creds'),
    btnResetActiveSession: document.getElementById('btn-reset-active-session'),
    ulincDeck: document.getElementById('ulinc-deck'),

    activeCalendlyUrl: document.getElementById('active-calendly-url'),
    btnCopyCalendly: document.getElementById('btn-copy-calendly'),
    copyCalendlyLabel: document.getElementById('copy-calendly-label'),
    btnOpenCalendlyExt: document.getElementById('btn-open-calendly-ext'),
    btnResetRatio: document.getElementById('btn-reset-ratio'),
    btnCollapseCalendly: document.getElementById('btn-collapse-calendly'),
    prospectPrefillForm: document.getElementById('prospect-prefill-form'),
    prefillNameInput: document.getElementById('prefill-name-input'),
    prefillEmailInput: document.getElementById('prefill-email-input'),
    btnClearPrefill: document.getElementById('btn-clear-prefill'),
    calendlyDeck: document.getElementById('calendly-deck'),

    paletteModal: document.getElementById('palette-modal'),
    paletteSearchInput: document.getElementById('palette-search-input'),
    paletteResultsList: document.getElementById('palette-results-list'),

    snippetsModal: document.getElementById('snippets-modal'),
    btnCloseSnippets: document.getElementById('btn-close-snippets'),
    btnDetectTextBlaze: document.getElementById('btn-detect-textblaze'),
    btnPickExtFolder: document.getElementById('btn-pick-ext-folder'),
    extStatusLabel: document.getElementById('ext-status-label'),
    btnAddSnippet: document.getElementById('btn-add-snippet'),
    snippetList: document.getElementById('snippet-list'),

    toastStack: document.getElementById('toast-stack')
  };

  if (!isMac) {
    dom.kbdJumpHint.textContent = 'Ctrl+K';
  }

  // =========================================================================
  // Utilities & Feedback
  // =========================================================================

  let saveRosterTimer = null;
  function scheduleRosterSave() {
    clearTimeout(saveRosterTimer);
    saveRosterTimer = setTimeout(() => {
      storage.saveRoster(state.roster);
    }, 220);
  }

  function showToast(message, type = 'info') {
    const el = document.createElement('div');
    el.className = `toast ${type === 'success' ? 'toast-success' : type === 'error' ? 'toast-error' : ''}`;
    el.textContent = message;
    dom.toastStack.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.2s ease';
      setTimeout(() => el.remove(), 220);
    }, 3200);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function getAccountById(id) {
    return state.roster.find((a) => a.id === id) || null;
  }

  // =========================================================================
  // View Switching (Roster Overlay vs Split Workspace)
  // =========================================================================

  function setViewMode(mode) {
    state.viewMode = mode;
    if (mode === 'roster') {
      dom.rosterLayer.classList.remove('is-hidden');
      dom.btnToggleRoster.classList.add('is-active');
      renderRosterTable();
    } else {
      dom.rosterLayer.classList.add('is-hidden');
      dom.btnToggleRoster.classList.remove('is-active');
    }
  }

  // =========================================================================
  // Roster Rendering & Filtering
  // =========================================================================

  function getFilteredRoster() {
    const q = state.rosterSearch.trim().toLowerCase();
    return state.roster.filter((acct) => {
      if (state.activeTagFilter !== 'ALL' && (acct.tag || '') !== state.activeTagFilter) {
        return false;
      }
      if (!q) return true;
      return (
        String(acct.name || '').toLowerCase().includes(q) ||
        String(acct.email || '').toLowerCase().includes(q) ||
        String(acct.calendar || '').toLowerCase().includes(q) ||
        String(acct.tag || '').toLowerCase().includes(q)
      );
    });
  }

  function renderTagChips() {
    const tags = Array.from(
      new Set(state.roster.map((a) => String(a.tag || '').trim()).filter(Boolean))
    ).sort();

    if (tags.length === 0) {
      dom.tagFilterGroup.innerHTML = '';
      if (state.activeTagFilter !== 'ALL') state.activeTagFilter = 'ALL';
      return;
    }

    const allChips = ['ALL', ...tags];
    dom.tagFilterGroup.innerHTML = allChips
      .map((tag) => {
        const active = state.activeTagFilter === tag ? 'is-active' : '';
        const label = tag === 'ALL' ? 'All Pods' : escapeHtml(tag);
        return `<button type="button" class="tag-chip ${active}" data-tag="${escapeHtml(tag)}">${label}</button>`;
      })
      .join('');
  }

  function updateRosterCounters() {
    const total = state.roster.length;
    const selected = state.roster.filter((a) => a.active !== false).length;

    dom.rosterCountPill.textContent = String(total);
    dom.launchBtnLabel.textContent =
      state.tabOrder.length > 0
        ? `Launch / Sync Tabs (${selected})`
        : `Launch Workspace Tabs (${selected})`;
    dom.btnLaunchTabs.disabled = selected === 0;

    dom.rosterSummaryText.textContent = `${total} account${total === 1 ? '' : 's'} saved locally (${selected} selected to open)`;

    const filtered = getFilteredRoster();
    const allFilteredChecked = filtered.length > 0 && filtered.every((a) => a.active !== false);
    dom.checkboxSelectAll.checked = allFilteredChecked;
    dom.checkboxSelectAll.indeterminate =
      !allFilteredChecked && filtered.some((a) => a.active !== false);

    if (total === 0) {
      dom.rosterTable.style.display = 'none';
      dom.emptyRosterState.style.display = 'block';
    } else {
      dom.rosterTable.style.display = 'table';
      dom.emptyRosterState.style.display = 'none';
    }
  }

  function getTabBadgeMarkup(accountId) {
    const tab = state.tabs.get(accountId);
    if (!tab) {
      return '<span class="row-status-badge badge-idle">Not open</span>';
    }
    if (tab.status === 'ready') {
      return '<span class="row-status-badge badge-ready">Signed in</span>';
    }
    if (tab.status === 'working') {
      return '<span class="row-status-badge badge-working">Signing in…</span>';
    }
    if (tab.status === 'error') {
      return '<span class="row-status-badge badge-error">Check login</span>';
    }
    return '<span class="row-status-badge badge-idle">Queued</span>';
  }

  function renderRosterTable() {
    renderTagChips();
    const filtered = getFilteredRoster();

    dom.rosterTbody.innerHTML = filtered
      .map((acct) => {
        const isRevealed = state.showAllCodes || state.revealedRows.has(acct.id);
        const inactiveClass = acct.active === false ? 'is-inactive' : '';

        return `
          <tr data-id="${escapeHtml(acct.id)}" class="${inactiveClass}">
            <td>
              <input
                type="checkbox"
                class="row-active-checkbox"
                ${acct.active !== false ? 'checked' : ''}
                aria-label="Include ${escapeHtml(acct.name)}"
              />
            </td>
            <td>
              <input
                type="text"
                class="cell-input"
                data-field="name"
                value="${escapeHtml(acct.name)}"
                placeholder="Full name"
              />
            </td>
            <td>
              <input
                type="email"
                class="cell-input is-mono"
                data-field="email"
                value="${escapeHtml(acct.email)}"
                placeholder="user@company.com"
              />
            </td>
            <td>
              <div class="code-cell-wrap">
                <input
                  type="${isRevealed ? 'text' : 'password'}"
                  class="cell-input is-mono"
                  data-field="code"
                  value="${escapeHtml(acct.code)}"
                  placeholder="Ulinc password"
                />
                <button
                  type="button"
                  class="icon-action-btn btn-toggle-row-code"
                  title="${isRevealed ? 'Hide code' : 'Reveal code'}"
                >
                  ${isRevealed ? '🙈' : '👁'}
                </button>
              </div>
            </td>
            <td>
              <input
                type="url"
                class="cell-input is-mono"
                data-field="calendar"
                value="${escapeHtml(acct.calendar)}"
                placeholder="https://calendly.com/..."
              />
            </td>
            <td>
              <input
                type="text"
                class="cell-input"
                data-field="tag"
                value="${escapeHtml(acct.tag || '')}"
                placeholder="Pod A"
              />
            </td>
            <td class="row-status-cell">
              ${getTabBadgeMarkup(acct.id)}
            </td>
            <td style="text-align: right; white-space: nowrap;">
              <button
                type="button"
                class="icon-action-btn btn-open-single"
                title="Open &amp; focus this user's tab now"
              >
                ▶
              </button>
              <button
                type="button"
                class="icon-action-btn btn-clear-cookies"
                title="Reset isolated Ulinc cookies for this user"
              >
                ↺
              </button>
              <button
                type="button"
                class="icon-action-btn danger btn-delete-row"
                title="Remove user from roster"
              >
                ✕
              </button>
            </td>
          </tr>
        `;
      })
      .join('');

    updateRosterCounters();
  }

  // =========================================================================
  // Importing Excel / CSV / Smart Clipboard Paste
  // =========================================================================

  function ingestParsedAccounts(parsed, sourceLabel) {
    if (!parsed || !Array.isArray(parsed.accounts) || parsed.accounts.length === 0) {
      showToast(`No valid user rows found in ${sourceLabel}. Expected Name, Email, Code, Calendar.`, 'error');
      return;
    }

    const { roster: merged, added, updated } = RosterUtils.mergeRoster(state.roster, parsed.accounts);
    state.roster = merged;
    scheduleRosterSave();
    renderRosterTable();

    const parts = [];
    if (added > 0) parts.push(`${added} added`);
    if (updated > 0) parts.push(`${updated} updated`);
    showToast(`Imported ${parsed.accounts.length} user${parsed.accounts.length === 1 ? '' : 's'} (${parts.join(', ')})`, 'success');
  }

  async function handleFileObject(file) {
    if (!file) return;
    const fileName = file.name || 'spreadsheet';
    const ext = fileName.split('.').pop().toLowerCase();

    try {
      if (isElectron) {
        const ab = await file.arrayBuffer();
        const parsed = await window.electronAPI.parseSpreadsheetBuffer(new Uint8Array(ab), fileName);
        ingestParsedAccounts(parsed, fileName);
        return;
      }

      // Browser fallback using SheetJS or plain text parser
      if ((ext === 'xlsx' || ext === 'xls') && typeof XLSX !== 'undefined') {
        const ab = await file.arrayBuffer();
        const wb = XLSX.read(ab, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        ingestParsedAccounts(RosterUtils.rowsToAccounts(matrix), fileName);
      } else {
        const text = await file.text();
        ingestParsedAccounts(RosterUtils.parseTextToAccounts(text), fileName);
      }
    } catch (err) {
      console.error('Spreadsheet import error:', err);
      showToast(`Could not read ${fileName}: ${err.message}`, 'error');
    }
  }

  async function triggerOpenFileDialog() {
    if (isElectron) {
      const res = await window.electronAPI.openSpreadsheetDialog();
      if (!res || res.canceled) return;
      ingestParsedAccounts(res, res.fileName || 'spreadsheet');
    } else {
      dom.hiddenFileInput.value = '';
      dom.hiddenFileInput.click();
    }
  }

  // =========================================================================
  // Tab Generation, Staggered Ulinc Auto-Login & 2/3 + 1/3 Split Deck
  // =========================================================================

  function renderTabStrip() {
    if (state.tabOrder.length === 0) {
      dom.tabStrip.innerHTML = '';
      dom.tabStrip.appendChild(dom.tabEmptyHint);
      dom.tabEmptyHint.hidden = false;
      return;
    }

    dom.tabEmptyHint.hidden = true;
    const html = state.tabOrder
      .map((id, index) => {
        const acct = getAccountById(id);
        const tab = state.tabs.get(id);
        if (!acct || !tab) return '';

        const isSelected = state.activeTabId === id ? 'is-selected' : '';
        const dotClass =
          tab.status === 'ready'
            ? 'status-ready'
            : tab.status === 'working'
              ? 'status-working'
              : tab.status === 'error'
                ? 'status-error'
                : '';

        const shortcutHint = index < 9 ? `<span class="tab-index-hint">${index + 1}</span>` : '';

        return `
          <div
            class="account-tab ${isSelected}"
            data-tab-id="${escapeHtml(id)}"
            role="tab"
            aria-selected="${state.activeTabId === id}"
            title="${escapeHtml(acct.name)} (${escapeHtml(acct.email)}) — ${escapeHtml(tab.statusText)}"
          >
            <span class="tab-status-dot ${dotClass}"></span>
            <span class="tab-label">${escapeHtml(acct.name || acct.email)}</span>
            ${shortcutHint}
            <button
              type="button"
              class="tab-close-btn"
              data-close-id="${escapeHtml(id)}"
              title="Close tab (keeps user in Roster)"
              aria-label="Close ${escapeHtml(acct.name)} tab"
            >
              ×
            </button>
          </div>
        `;
      })
      .join('');

    dom.tabStrip.innerHTML = html;
    updateQueueProgressIndicator();
  }

  function updateQueueProgressIndicator() {
    const total = state.tabOrder.length;
    if (total === 0) {
      dom.queueProgressPill.hidden = true;
      return;
    }
    let pendingOrWorking = 0;
    let readyCount = 0;
    for (const id of state.tabOrder) {
      const t = state.tabs.get(id);
      if (!t) continue;
      if (t.status === 'queued' || t.status === 'working') pendingOrWorking++;
      if (t.status === 'ready') readyCount++;
    }

    if (pendingOrWorking > 0) {
      dom.queueProgressPill.hidden = false;
      dom.queueProgressText.textContent = `Auto-signing in ${readyCount}/${total}…`;
    } else {
      dom.queueProgressPill.hidden = true;
    }
  }

  function updateActivePaneToolbar() {
    const id = state.activeTabId;
    const acct = id ? getAccountById(id) : null;
    const tab = id ? state.tabs.get(id) : null;

    if (!acct || !tab) {
      dom.activeUlincUrl.textContent = ULINC_LOGIN_URL;
      dom.activeCalendlyUrl.textContent = 'No active tab';
      dom.ulincAlertBanner.hidden = true;
      return;
    }

    dom.activeUlincUrl.textContent = tab.currentUrl || ULINC_LOGIN_URL;
    dom.activeUlincDot.className =
      'tab-status-dot ' +
      (tab.status === 'ready'
        ? 'status-ready'
        : tab.status === 'working'
          ? 'status-working'
          : tab.status === 'error'
            ? 'status-error'
            : '');

    dom.activeUlincBadge.className =
      'row-status-badge ' +
      (tab.status === 'ready'
        ? 'badge-ready'
        : tab.status === 'working'
          ? 'badge-working'
          : tab.status === 'error'
            ? 'badge-error'
            : 'badge-idle');
    dom.activeUlincBadge.textContent = tab.statusText || 'Queued';

    if (tab.status === 'error') {
      dom.ulincAlertBanner.hidden = false;
      dom.ulincAlertText.textContent =
        tab.errorMsg || `Auto-login could not verify ${acct.email}. Check Code or retry.`;
    } else {
      dom.ulincAlertBanner.hidden = true;
    }

    const calUrl = getEffectiveCalendlyUrl(acct, tab);
    dom.activeCalendlyUrl.textContent = calUrl || 'No Calendly link set';
    dom.prefillNameInput.value = tab.prospect.name || '';
    dom.prefillEmailInput.value = tab.prospect.email || '';
  }

  function getEffectiveCalendlyUrl(acct, tab) {
    if (!acct || !acct.calendar) return '';
    return RosterUtils.buildPrefilledCalendarUrl(acct.calendar, {
      prospectName: tab && tab.prospect ? tab.prospect.name : '',
      prospectEmail: tab && tab.prospect ? tab.prospect.email : '',
      cleanBanner: true
    });
  }

  function buildSnippetsMapForAccount(acct, tab) {
    const map = {};
    const snippets = (state.settings && state.settings.snippets) || [];
    for (const snip of snippets) {
      if (!snip.shortcut) continue;
      const key = snip.shortcut.trim().toLowerCase();
      map[key] = RosterUtils.expandSnippet(snip.body, {
        name: acct.name,
        email: acct.email,
        calendar: getEffectiveCalendlyUrl(acct, tab) || acct.calendar,
        prospectName: tab && tab.prospect ? tab.prospect.name : '',
        prospectEmail: tab && tab.prospect ? tab.prospect.email : ''
      });
    }
    return map;
  }

  function createCalendlySlotContent(acct, tab) {
    tab.calSlot.innerHTML = '';
    tab.calView = null;

    const targetUrl = getEffectiveCalendlyUrl(acct, tab);
    if (!targetUrl) {
      const card = document.createElement('div');
      card.className = 'missing-calendar-card';
      card.innerHTML = `
        <h4>Add Calendly Link for ${escapeHtml(acct.name)}</h4>
        <p>No link was provided in the <code>Calendar</code> column for this user. Paste their booking URL below to open it automatically:</p>
        <form class="missing-calendar-form">
          <input
            type="url"
            class="cell-input is-mono"
            style="border-color: var(--border-default); background: var(--bg-subtle); height: 34px;"
            placeholder="https://calendly.com/your-link/30min"
            required
          />
          <button type="submit" class="btn btn-primary btn-sm" style="height: 32px;">Save &amp; Open Calendly</button>
        </form>
      `;
      const form = card.querySelector('form');
      const input = card.querySelector('input');
      form.addEventListener('submit', (e) => {
        e.preventDefault();
        const normalized = RosterUtils.normalizeCalendarUrl(input.value);
        if (!normalized) return;
        acct.calendar = normalized;
        scheduleRosterSave();
        createCalendlySlotContent(acct, tab);
        updateActivePaneToolbar();
        showToast(`Saved Calendly link for ${acct.name}`, 'success');
      });
      tab.calSlot.appendChild(card);
      return;
    }

    if (isElectron) {
      const wv = document.createElement('webview');
      wv.setAttribute('partition', RosterUtils.getPartitionName(acct));
      wv.setAttribute('src', targetUrl);
      wv.setAttribute('allowpopups', '');
      tab.calView = wv;
      tab.calSlot.appendChild(wv);
    } else {
      const iframe = document.createElement('iframe');
      iframe.src = targetUrl;
      iframe.title = `${acct.name} Calendly`;
      iframe.setAttribute('loading', 'lazy');
      tab.calView = iframe;
      tab.calSlot.appendChild(iframe);
    }
  }

  function clearTabRetryTimers(tab) {
    if (!tab) return;
    if (tab.retryTimer) {
      clearTimeout(tab.retryTimer);
      tab.retryTimer = null;
    }
    if (tab.countdownInterval) {
      clearInterval(tab.countdownInterval);
      tab.countdownInterval = null;
    }
  }

  function scheduleQueueAdvance(delayMs) {
    clearTimeout(state.queueTimer);
    clearTimeout(state.queueSafetyTimer);
    if (state.loginQueue.length === 0) return;

    const cooldownRemaining = Math.max(0, state.rateLimitCooldownUntil - Date.now());
    const effectiveDelay = Math.max(delayMs, cooldownRemaining);
    state.queueTimer = setTimeout(pumpLoginQueue, effectiveDelay);
  }

  function finishQueueInFlight(accountId, wasCachedSession) {
    if (state.queueInFlightId === accountId) {
      state.queueInFlightId = null;
      clearTimeout(state.queueSafetyTimer);
      const baseStagger = (state.settings && state.settings.staggerMs) || 3200;
      // Already-authenticated cookie sessions didn't send POST /login, so advance much faster
      scheduleQueueAdvance(wasCachedSession ? 550 : baseStagger);
    }
  }

  function scheduleRateLimitRetry(accountId) {
    const tab = state.tabs.get(accountId);
    if (!tab) return;

    clearTabRetryTimers(tab);
    tab.rateLimitRetries = (tab.rateLimitRetries || 0) + 1;

    if (tab.rateLimitRetries > 5) {
      tab.status = 'error';
      tab.statusText = '429 Rate Limit';
      tab.errorMsg = 'Ulinc rate-limited this IP (429 Too Many Requests). Wait ~30s and click Auto-Login.';
      finishQueueInFlight(accountId, false);
      renderTabStrip();
      if (state.activeTabId === accountId) updateActivePaneToolbar();
      return;
    }

    // Backoff schedule (seconds) + stagger offset if multiple tabs hit 429 together
    const backoffTable = [15, 25, 38, 52, 65];
    const baseSec = backoffTable[Math.min(tab.rateLimitRetries - 1, backoffTable.length - 1)];

    let activeCooldownTabs = 0;
    for (const t of state.tabs.values()) {
      if (t.retryTimer) activeCooldownTabs++;
    }
    const totalSec = baseSec + activeCooldownTabs * 3;
    let remainingSec = totalSec;

    // Pause global login queue until this 429 window clears
    state.rateLimitCooldownUntil = Math.max(
      state.rateLimitCooldownUntil,
      Date.now() + (totalSec + 2) * 1000
    );
    if (state.queueInFlightId === accountId) {
      state.queueInFlightId = null;
      clearTimeout(state.queueSafetyTimer);
    }
    scheduleQueueAdvance((totalSec + 3) * 1000);

    // Reset loginAttempts so when /login reloads after cooldown, it fills & submits automatically
    tab.loginAttempts = 0;
    tab.status = 'working';
    tab.statusText = `429 retry in ${remainingSec}s…`;
    tab.errorMsg = '';

    renderTabStrip();
    if (state.activeTabId === accountId) updateActivePaneToolbar();

    tab.countdownInterval = setInterval(() => {
      remainingSec = Math.max(1, remainingSec - 1);
      tab.statusText = `429 retry in ${remainingSec}s…`;
      renderTabStrip();
      if (state.activeTabId === accountId) updateActivePaneToolbar();
    }, 1000);

    tab.retryTimer = setTimeout(() => {
      clearTabRetryTimers(tab);
      tab.loginAttempts = 0;
      tab.status = 'working';
      tab.statusText = 'Signing in…';
      renderTabStrip();
      if (state.activeTabId === accountId) updateActivePaneToolbar();
      if (isElectron && tab.ulincView) {
        tab.ulincView.loadURL(ULINC_LOGIN_URL);
      }
    }, totalSec * 1000);
  }

  async function startTabSession(accountId) {
    const acct = getAccountById(accountId);
    const tab = state.tabs.get(accountId);
    if (!acct || !tab || tab.started) return;

    tab.started = true;
    tab.status = 'working';
    tab.statusText = 'Signing in…';
    state.queueInFlightId = accountId;

    // Safety fallback so a slow network tab never stalls the rest of the queue forever
    clearTimeout(state.queueSafetyTimer);
    state.queueSafetyTimer = setTimeout(() => {
      if (state.queueInFlightId === accountId) {
        finishQueueInFlight(accountId, false);
      }
    }, 6500);

    renderTabStrip();
    if (state.activeTabId === accountId) updateActivePaneToolbar();

    if (!tab.calMounted) {
      tab.calMounted = true;
      createCalendlySlotContent(acct, tab);
    }

    const partition = RosterUtils.getPartitionName(acct);

    if (isElectron) {
      try {
        await window.electronAPI.preparePartition(partition);
      } catch (_) {
        // non-fatal
      }

      const wv = document.createElement('webview');
      wv.setAttribute('partition', partition);
      wv.setAttribute('src', ULINC_LOGIN_URL);
      wv.setAttribute('allowpopups', '');
      tab.ulincView = wv;
      tab.ulincSlot.innerHTML = '';
      tab.ulincSlot.appendChild(wv);

      const syncUrl = (url) => {
        if (!url) return;
        tab.currentUrl = url;
        if (state.activeTabId === accountId) {
          dom.activeUlincUrl.textContent = url;
        }
      };

      wv.addEventListener('did-navigate', (e) => {
        syncUrl(e.url);
        if (e.httpResponseCode === 429) {
          scheduleRateLimitRetry(accountId);
        }
      });
      wv.addEventListener('did-navigate-in-page', (e) => syncUrl(e.url));

      wv.addEventListener('dom-ready', async () => {
        // If already waiting on a 429 retry timer, wait for cooldown reload
        if (tab.retryTimer) return;

        const latestAcct = getAccountById(accountId) || acct;
        syncUrl(wv.getURL());

        try {
          const shouldSubmit = tab.loginAttempts === 0;
          const script = UlincAutoLogin.buildWebviewLoginScript({
            email: latestAcct.email,
            code: latestAcct.code,
            shouldSubmit
          });
          const res = await wv.executeJavaScript(script, true);

          if (res && res.state === 'rate_limited') {
            scheduleRateLimitRetry(accountId);
            return;
          }

          if (res && res.state === 'authenticated') {
            const wasCachedSession = tab.loginAttempts === 0;
            clearTabRetryTimers(tab);
            tab.rateLimitRetries = 0;
            tab.status = 'ready';
            tab.statusText = 'Signed in';
            tab.errorMsg = '';
            finishQueueInFlight(accountId, wasCachedSession);

            // Install per-tab slash-shortcut expander (/cal, /fu, etc.) inside Ulinc
            const snipScript = UlincAutoLogin.buildSlashExpanderScript(
              buildSnippetsMapForAccount(latestAcct, tab)
            );
            wv.executeJavaScript(snipScript, true).catch(() => {});
          } else if (res && res.state === 'submitted') {
            tab.loginAttempts += 1;
            tab.status = 'working';
            tab.statusText = 'Signing in…';
          } else if (res && (res.state === 'missing_credentials' || res.state === 'login_page')) {
            tab.status = 'error';
            tab.statusText = 'Check login';
            tab.errorMsg = res.error || 'Could not auto-sign into Ulinc. Verify Email and Code.';
            finishQueueInFlight(accountId, false);
          }
        } catch (err) {
          console.warn('Auto-login script warning:', err);
        }

        renderTabStrip();
        if (state.viewMode === 'roster') renderRosterTable();
        if (state.activeTabId === accountId) updateActivePaneToolbar();
      });

      wv.addEventListener('did-fail-load', (e) => {
        // Ignore aborted navigations (-3) during normal redirects after login POST
        if (e.errorCode === -3) return;
        tab.status = 'error';
        tab.statusText = 'Load error';
        tab.errorMsg = `Network error loading Ulinc (${e.errorDescription || e.errorCode})`;
        finishQueueInFlight(accountId, false);
        renderTabStrip();
        if (state.activeTabId === accountId) updateActivePaneToolbar();
      });
    } else {
      // Browser Preview Mode Simulation (when running preview outside Electron)
      renderBrowserPreviewUlincCard(acct, tab);
      setTimeout(() => {
        if (!acct.email || !acct.code) {
          tab.status = 'error';
          tab.statusText = 'Check login';
          tab.errorMsg = !acct.email ? 'Missing Ulinc email address' : 'Missing login Code (password)';
        } else {
          tab.status = 'ready';
          tab.statusText = 'Signed in';
          tab.currentUrl = 'https://ulinc.co/dashboard';
        }
        finishQueueInFlight(accountId, true);
        renderBrowserPreviewUlincCard(acct, tab);
        renderTabStrip();
        if (state.viewMode === 'roster') renderRosterTable();
        if (state.activeTabId === accountId) updateActivePaneToolbar();
      }, 450);
    }
  }

  function renderBrowserPreviewUlincCard(acct, tab) {
    const partition = RosterUtils.getPartitionName(acct);
    const statusBadge =
      tab.status === 'ready'
        ? '<span class="row-status-badge badge-ready">Isolated Session Ready</span>'
        : tab.status === 'error'
          ? '<span class="row-status-badge badge-error">Needs Credentials</span>'
          : '<span class="row-status-badge badge-working">Submitting POST https://ulinc.co/login…</span>';

    tab.ulincSlot.innerHTML = `
      <div class="browser-sim-frame">
        <div class="sim-login-card">
          <div class="sim-login-header">
            <strong style="font-size: 14px;">Ulinc Auto-Login Partition (2/3 Pane)</strong>
            ${statusBadge}
          </div>
          <dl class="sim-kv">
            <dt>Account</dt>
            <dd>${escapeHtml(acct.name)}</dd>
            <dt>Email</dt>
            <dd>${escapeHtml(acct.email || '—')}</dd>
            <dt>Partition</dt>
            <dd>${escapeHtml(partition)}</dd>
            <dt>Target</dt>
            <dd>${escapeHtml(tab.currentUrl || ULINC_LOGIN_URL)}</dd>
          </dl>
          <p style="margin: 0; font-size: 12px; color: var(--text-secondary); line-height: 1.5;">
            In the desktop app (<code>npm start</code>), this 2/3 pane runs a native Electron
            <code>&lt;webview&gt;</code> with its own isolated cookie jar, auto-fills
            <code>email</code> + <code>password</code> + Laravel CSRF <code>_token</code> on
            <code>ulinc.co/login</code>, and keeps ${escapeHtml(acct.name)} signed in alongside the live
            1/3 Calendly embed on the right.
          </p>
        </div>
      </div>
    `;
  }

  function pumpLoginQueue() {
    clearTimeout(state.queueTimer);
    if (state.queueInFlightId) return;

    const cooldownRemaining = state.rateLimitCooldownUntil - Date.now();
    if (cooldownRemaining > 50) {
      state.queueTimer = setTimeout(pumpLoginQueue, cooldownRemaining);
      return;
    }

    while (state.loginQueue.length > 0) {
      const nextId = state.loginQueue.shift();
      const tab = state.tabs.get(nextId);
      if (tab && !tab.started) {
        startTabSession(nextId);
        return;
      }
    }
  }

  function ensureTabMounted(accountId) {
    if (state.tabs.has(accountId)) {
      return state.tabs.get(accountId);
    }

    const ulincSlot = document.createElement('div');
    ulincSlot.className = 'webview-slot';
    ulincSlot.dataset.tabId = accountId;
    dom.ulincDeck.appendChild(ulincSlot);

    const calSlot = document.createElement('div');
    calSlot.className = 'webview-slot';
    calSlot.dataset.tabId = accountId;
    dom.calendlyDeck.appendChild(calSlot);

    const tab = {
      id: accountId,
      status: 'queued',
      statusText: 'Queued',
      currentUrl: ULINC_LOGIN_URL,
      errorMsg: '',
      loginAttempts: 0,
      rateLimitRetries: 0,
      retryTimer: null,
      countdownInterval: null,
      started: false,
      calMounted: false,
      prospect: { name: '', email: '' },
      ulincSlot,
      ulincView: null,
      calSlot,
      calView: null
    };

    state.tabs.set(accountId, tab);
    state.tabOrder.push(accountId);
    return tab;
  }

  function selectTab(accountId) {
    if (!state.tabs.has(accountId)) return;
    state.activeTabId = accountId;

    for (const [id, tab] of state.tabs.entries()) {
      const active = id === accountId;
      tab.ulincSlot.classList.toggle('is-active', active);
      tab.calSlot.classList.toggle('is-active', active);
    }

    const activeTab = state.tabs.get(accountId);
    const acct = getAccountById(accountId);

    // Mount Calendly 1/3 pane immediately on focus even if Ulinc is still in 429 cooldown
    if (activeTab && acct && !activeTab.calMounted) {
      activeTab.calMounted = true;
      createCalendlySlotContent(acct, activeTab);
    }

    // If user clicks a queued tab directly (and we aren't inside a 429 cooldown), promote & start it
    if (activeTab && !activeTab.started) {
      const qIdx = state.loginQueue.indexOf(accountId);
      if (qIdx !== -1) state.loginQueue.splice(qIdx, 1);
      if (Date.now() >= state.rateLimitCooldownUntil) {
        startTabSession(accountId);
      } else {
        state.loginQueue.unshift(accountId);
      }
    }

    renderTabStrip();
    updateActivePaneToolbar();

    // Scroll tab strip so selected tab is visible
    const tabEl = dom.tabStrip.querySelector(`[data-tab-id="${CSS.escape(accountId)}"]`);
    if (tabEl && typeof tabEl.scrollIntoView === 'function') {
      tabEl.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }

  function closeTab(accountId) {
    const tab = state.tabs.get(accountId);
    if (!tab) return;

    clearTabRetryTimers(tab);
    if (state.queueInFlightId === accountId) {
      state.queueInFlightId = null;
      scheduleQueueAdvance(300);
    }

    tab.ulincSlot.remove();
    tab.calSlot.remove();
    state.tabs.delete(accountId);
    const idx = state.tabOrder.indexOf(accountId);
    if (idx !== -1) state.tabOrder.splice(idx, 1);

    if (state.activeTabId === accountId) {
      if (state.tabOrder.length > 0) {
        const nextIdx = Math.min(idx, state.tabOrder.length - 1);
        selectTab(state.tabOrder[nextIdx]);
      } else {
        state.activeTabId = null;
        setViewMode('roster');
      }
    }

    renderTabStrip();
    updateActivePaneToolbar();
  }

  function launchSelectedTabs(focusAccountId) {
    const toLaunch = focusAccountId
      ? state.roster.filter((a) => a.id === focusAccountId)
      : state.roster.filter((a) => a.active !== false);

    if (toLaunch.length === 0) {
      showToast('Select at least one user account to launch.', 'error');
      return;
    }

    const newlyQueued = [];
    for (const acct of toLaunch) {
      const existed = state.tabs.has(acct.id);
      const tab = ensureTabMounted(acct.id);
      if (!existed || !tab.started) {
        newlyQueued.push(acct.id);
      }
    }

    setViewMode('workspace');

    const targetFocus =
      focusAccountId ||
      (state.activeTabId && state.tabs.has(state.activeTabId) ? state.activeTabId : toLaunch[0].id);

    selectTab(targetFocus);

    // Queue remaining tabs sequentially so ulinc.co doesn't rate-limit bulk sign-ins (429)
    for (const id of newlyQueued) {
      if (id !== targetFocus && !state.loginQueue.includes(id)) {
        state.loginQueue.push(id);
      }
    }

    if (state.loginQueue.length > 0 && !state.queueInFlightId) {
      const delay = (state.settings && state.settings.staggerMs) || 3200;
      scheduleQueueAdvance(delay);
    }
  }

  async function retryOrResetTabLogin(accountId, clearCookies = false) {
    const acct = getAccountById(accountId);
    const tab = state.tabs.get(accountId);
    if (!acct || !tab) return;

    clearTabRetryTimers(tab);

    if (clearCookies && isElectron) {
      await window.electronAPI.clearPartition(RosterUtils.getPartitionName(acct));
    }

    tab.loginAttempts = 0;
    tab.rateLimitRetries = 0;
    tab.errorMsg = '';
    tab.status = 'working';
    tab.statusText = 'Signing in…';
    renderTabStrip();
    updateActivePaneToolbar();

    if (isElectron && tab.ulincView) {
      tab.ulincView.loadURL(ULINC_LOGIN_URL);
    } else {
      tab.started = false;
      startTabSession(accountId);
    }
  }

  // =========================================================================
  // Resizable 2/3 Ulinc + 1/3 Calendly Split & Collapsible Drawer
  // =========================================================================

  function applySplitSettings() {
    const ratio = Math.min(0.82, Math.max(0.35, Number(state.settings.splitRatio) || DEFAULT_SPLIT_RATIO));
    document.documentElement.style.setProperty('--ulinc-ratio', `${(ratio * 100).toFixed(4)}%`);
    dom.splitWorkspace.classList.toggle('is-calendly-collapsed', Boolean(state.settings.calendlyCollapsed));
  }

  function toggleCalendlyCollapsed(forceValue) {
    state.settings.calendlyCollapsed =
      typeof forceValue === 'boolean' ? forceValue : !state.settings.calendlyCollapsed;
    applySplitSettings();
    storage.saveSettings(state.settings);
  }

  function initSplitResizer() {
    let dragging = false;

    dom.splitResizer.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      dragging = true;
      dom.splitResizer.classList.add('is-dragging');
      dom.dragShield.hidden = false;
    });

    window.addEventListener('pointermove', (e) => {
      if (!dragging) return;
      const rect = dom.splitWorkspace.getBoundingClientRect();
      if (rect.width <= 0) return;
      const relX = e.clientX - rect.left;
      const clamped = Math.min(0.82, Math.max(0.35, relX / rect.width));
      state.settings.splitRatio = clamped;
      document.documentElement.style.setProperty('--ulinc-ratio', `${(clamped * 100).toFixed(4)}%`);
    });

    const stopDrag = () => {
      if (!dragging) return;
      dragging = false;
      dom.splitResizer.classList.remove('is-dragging');
      dom.dragShield.hidden = true;
      storage.saveSettings(state.settings);
    };

    window.addEventListener('pointerup', stopDrag);
    window.addEventListener('pointercancel', stopDrag);

    // Double-click divider -> snap right back to exact 2/3 Ulinc + 1/3 Calendly
    dom.splitResizer.addEventListener('dblclick', () => {
      state.settings.splitRatio = DEFAULT_SPLIT_RATIO;
      applySplitSettings();
      storage.saveSettings(state.settings);
      showToast('Snapped split to 2/3 Ulinc + 1/3 Calendly');
    });
  }

  // =========================================================================
  // Command Palette / Quick Tab Switcher (Cmd/Ctrl + K)
  // =========================================================================

  function openPalette() {
    dom.paletteModal.hidden = false;
    dom.paletteSearchInput.value = '';
    state.paletteHighlightIdx = 0;
    renderPaletteResults();
    setTimeout(() => dom.paletteSearchInput.focus(), 10);
  }

  function closePalette() {
    dom.paletteModal.hidden = true;
  }

  function getPaletteMatches() {
    const q = dom.paletteSearchInput.value.trim().toLowerCase();
    return state.roster.filter((acct) => {
      if (!q) return true;
      return (
        String(acct.name || '').toLowerCase().includes(q) ||
        String(acct.email || '').toLowerCase().includes(q) ||
        String(acct.tag || '').toLowerCase().includes(q)
      );
    });
  }

  function renderPaletteResults() {
    const matches = getPaletteMatches();
    if (state.paletteHighlightIdx >= matches.length) {
      state.paletteHighlightIdx = Math.max(0, matches.length - 1);
    }

    if (matches.length === 0) {
      dom.paletteResultsList.innerHTML =
        '<div style="padding: 18px; text-align: center; color: var(--text-muted);">No matching accounts</div>';
      return;
    }

    dom.paletteResultsList.innerHTML = matches
      .map((acct, idx) => {
        const highlighted = idx === state.paletteHighlightIdx ? 'is-highlighted' : '';
        return `
          <div class="palette-item ${highlighted}" data-acct-id="${escapeHtml(acct.id)}">
            <div class="palette-item-main">
              <strong>${escapeHtml(acct.name)}</strong>
              <span class="palette-item-email">${escapeHtml(acct.email)}</span>
            </div>
            <div style="display: flex; align-items: center; gap: 6px;">
              ${acct.tag ? `<span class="kbd-hint">${escapeHtml(acct.tag)}</span>` : ''}
              ${getTabBadgeMarkup(acct.id)}
            </div>
          </div>
        `;
      })
      .join('');
  }

  // =========================================================================
  // Snippets & Text Blaze Modal
  // =========================================================================

  function renderSnippetsModal() {
    const extPath = (state.settings && state.settings.extensionPath) || '';
    dom.extStatusLabel.textContent = extPath
      ? `Linked: ${extPath}`
      : 'No Chrome extension folder linked (Text Blaze Desktop app works automatically)';

    const snippets = (state.settings && state.settings.snippets) || [];
    dom.snippetList.innerHTML = snippets
      .map(
        (snip, idx) => `
        <div class="snippet-card" data-idx="${idx}">
          <div class="snippet-card-top">
            <input
              type="text"
              class="snippet-shortcut-input"
              data-sfield="shortcut"
              value="${escapeHtml(snip.shortcut)}"
              placeholder="/cal"
            />
            <input
              type="text"
              class="snippet-label-input"
              data-sfield="label"
              value="${escapeHtml(snip.label)}"
              placeholder="Snippet title"
            />
            <button type="button" class="btn btn-sm btn-use-snippet">Insert / Copy</button>
            <button type="button" class="icon-action-btn danger btn-remove-snippet" title="Delete snippet">✕</button>
          </div>
          <textarea class="snippet-body-input" data-sfield="body">${escapeHtml(snip.body)}</textarea>
        </div>
      `
      )
      .join('');
  }

  async function insertOrCopySnippet(snip) {
    const id = state.activeTabId;
    const acct = id ? getAccountById(id) : state.roster[0];
    const tab = id ? state.tabs.get(id) : null;

    const expanded = RosterUtils.expandSnippet(snip.body, {
      name: acct ? acct.name : '',
      email: acct ? acct.email : '',
      calendar: acct ? getEffectiveCalendlyUrl(acct, tab) || acct.calendar : '',
      prospectName: tab && tab.prospect ? tab.prospect.name : '',
      prospectEmail: tab && tab.prospect ? tab.prospect.email : ''
    });

    await navigator.clipboard.writeText(expanded).catch(() => {});

    if (isElectron && tab && tab.ulincView && state.viewMode === 'workspace') {
      try {
        const res = await tab.ulincView.executeJavaScript(
          UlincAutoLogin.buildWebviewInsertScript(expanded),
          true
        );
        if (res && res.inserted) {
          showToast(`Inserted ${snip.shortcut} into Ulinc message`, 'success');
          return;
        }
      } catch (_) {
        // fallback to clipboard toast below
      }
    }

    showToast(`Copied expanded ${snip.shortcut} message to clipboard!`, 'success');
  }

  // =========================================================================
  // Event Wiring
  // =========================================================================

  function bindEvents() {
    // Toggle between Roster and Split Workspace
    dom.btnToggleRoster.addEventListener('click', () => {
      if (state.viewMode === 'roster' && state.tabOrder.length > 0) {
        setViewMode('workspace');
      } else {
        setViewMode('roster');
      }
    });

    // Tab strip clicks
    dom.tabStrip.addEventListener('click', (e) => {
      const closeBtn = e.target.closest('[data-close-id]');
      if (closeBtn) {
        e.stopPropagation();
        closeTab(closeBtn.dataset.closeId);
        return;
      }
      const tabEl = e.target.closest('[data-tab-id]');
      if (tabEl) {
        setViewMode('workspace');
        selectTab(tabEl.dataset.tabId);
      }
    });

    // Launch workspace tabs
    dom.btnLaunchTabs.addEventListener('click', () => launchSelectedTabs());

    // Add manual user row
    dom.btnAddRow.addEventListener('click', () => {
      const fresh = {
        id: RosterUtils.generateId(),
        name: '',
        email: '',
        code: '',
        calendar: '',
        tag: state.activeTagFilter !== 'ALL' ? state.activeTagFilter : '',
        active: true
      };
      state.roster.unshift(fresh);
      state.revealedRows.add(fresh.id);
      scheduleRosterSave();
      renderRosterTable();
      const firstInput = dom.rosterTbody.querySelector('tr input[data-field="name"]');
      if (firstInput) firstInput.focus();
    });

    // File upload & drag-and-drop
    dom.excelDropzone.addEventListener('click', () => triggerOpenFileDialog());
    dom.excelDropzone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        triggerOpenFileDialog();
      }
    });
    dom.btnEmptyUpload.addEventListener('click', () => triggerOpenFileDialog());

    dom.hiddenFileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleFileObject(file);
    });

    // Window-wide drag-and-drop on Roster View
    ['dragenter', 'dragover'].forEach((evtName) => {
      dom.rosterLayer.addEventListener(evtName, (e) => {
        e.preventDefault();
        dom.excelDropzone.classList.add('is-dragover');
      });
    });
    ['dragleave', 'drop'].forEach((evtName) => {
      dom.rosterLayer.addEventListener(evtName, (e) => {
        e.preventDefault();
        dom.excelDropzone.classList.remove('is-dragover');
      });
    });
    dom.rosterLayer.addEventListener('drop', (e) => {
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFileObject(file);
    });

    // Smart Paste Box & Instant Paste Detection
    dom.btnParsePaste.addEventListener('click', () => {
      const raw = dom.quickPasteInput.value;
      if (!raw.trim()) {
        showToast('Paste rows from Excel or Google Sheets first.', 'error');
        return;
      }
      const parsed = RosterUtils.parseTextToAccounts(raw);
      ingestParsedAccounts(parsed, 'clipboard');
      if (parsed.accounts.length > 0) {
        dom.quickPasteInput.value = '';
      }
    });

    dom.quickPasteInput.addEventListener('paste', (e) => {
      const pasted = e.clipboardData && e.clipboardData.getData('text/plain');
      if (pasted && (pasted.includes('\t') || pasted.includes('\n'))) {
        // Auto-import multi-cell spreadsheet pastes immediately!
        const parsed = RosterUtils.parseTextToAccounts(pasted);
        if (parsed.accounts.length >= 1 && (pasted.includes('\t') || parsed.accounts.length > 1)) {
          e.preventDefault();
          ingestParsedAccounts(parsed, 'spreadsheet paste');
          dom.quickPasteInput.value = '';
        }
      }
    });

    // Load Sample accounts
    const loadSample = () => {
      const parsed = { accounts: SAMPLE_ACCOUNTS.map((a) => ({ ...a, id: RosterUtils.generateId() })) };
      ingestParsedAccounts(parsed, 'sample roster');
    };
    dom.btnLoadDemo.addEventListener('click', loadSample);
    dom.btnEmptySample.addEventListener('click', loadSample);

    // Download Template & Export CSV
    dom.btnDownloadTemplate.addEventListener('click', async () => {
      if (isElectron) {
        const res = await window.electronAPI.exportRosterDialog({
          accounts: [],
          format: 'xlsx',
          isTemplate: true
        });
        if (res && !res.canceled) showToast('Saved Excel template!', 'success');
      } else {
        const csv = RosterUtils.accountsToCsv(SAMPLE_ACCOUNTS);
        downloadBrowserCsv(csv, 'ulink-roster-template.csv');
      }
    });

    dom.btnExportRoster.addEventListener('click', async () => {
      if (state.roster.length === 0) {
        showToast('No accounts in roster to export.', 'error');
        return;
      }
      if (isElectron) {
        const res = await window.electronAPI.exportRosterDialog({
          accounts: state.roster,
          format: 'csv',
          isTemplate: false
        });
        if (res && !res.canceled) showToast('Exported roster CSV!', 'success');
      } else {
        downloadBrowserCsv(RosterUtils.accountsToCsv(state.roster), 'ulink-roster-export.csv');
      }
    });

    // Roster Search, Tag Filters, Select All, Show Codes, Clear All
    dom.rosterSearchInput.addEventListener('input', () => {
      state.rosterSearch = dom.rosterSearchInput.value;
      renderRosterTable();
    });

    dom.tagFilterGroup.addEventListener('click', (e) => {
      const chip = e.target.closest('[data-tag]');
      if (!chip) return;
      state.activeTagFilter = chip.dataset.tag;
      renderRosterTable();
    });

    dom.checkboxSelectAll.addEventListener('change', () => {
      const checked = dom.checkboxSelectAll.checked;
      for (const acct of getFilteredRoster()) {
        acct.active = checked;
      }
      scheduleRosterSave();
      renderRosterTable();
    });

    dom.btnRevealAllCodes.addEventListener('click', () => {
      state.showAllCodes = !state.showAllCodes;
      dom.btnRevealAllCodes.textContent = state.showAllCodes ? 'Hide Codes' : 'Show Codes';
      renderRosterTable();
    });

    dom.btnClearRoster.addEventListener('click', () => {
      if (state.roster.length === 0) return;
      if (!window.confirm(`Remove all ${state.roster.length} accounts from the saved roster?`)) return;
      for (const id of [...state.tabOrder]) closeTab(id);
      state.roster = [];
      scheduleRosterSave();
      renderRosterTable();
      showToast('Cleared saved roster.');
    });

    // Inline table edits & row actions
    dom.rosterTbody.addEventListener('input', (e) => {
      const input = e.target.closest('input[data-field]');
      if (!input) return;
      const tr = input.closest('tr[data-id]');
      if (!tr) return;
      const acct = getAccountById(tr.dataset.id);
      if (!acct) return;

      const field = input.dataset.field;
      acct[field] = field === 'calendar' ? input.value.trim() : input.value;
      scheduleRosterSave();

      if (field === 'name' && state.tabs.has(acct.id)) {
        renderTabStrip();
      }
    });

    dom.rosterTbody.addEventListener('change', (e) => {
      const tr = e.target.closest('tr[data-id]');
      if (!tr) return;
      const acct = getAccountById(tr.dataset.id);
      if (!acct) return;

      if (e.target.classList.contains('row-active-checkbox')) {
        acct.active = e.target.checked;
        tr.classList.toggle('is-inactive', !acct.active);
        scheduleRosterSave();
        updateRosterCounters();
      } else if (e.target.dataset.field === 'calendar') {
        acct.calendar = RosterUtils.normalizeCalendarUrl(e.target.value);
        e.target.value = acct.calendar;
        scheduleRosterSave();
        const tab = state.tabs.get(acct.id);
        if (tab && tab.started) {
          createCalendlySlotContent(acct, tab);
          updateActivePaneToolbar();
        }
      } else if (e.target.dataset.field === 'tag') {
        renderTagChips();
      }
    });

    dom.rosterTbody.addEventListener('click', async (e) => {
      const tr = e.target.closest('tr[data-id]');
      if (!tr) return;
      const id = tr.dataset.id;
      const acct = getAccountById(id);
      if (!acct) return;

      if (e.target.closest('.btn-toggle-row-code')) {
        if (state.revealedRows.has(id)) state.revealedRows.delete(id);
        else state.revealedRows.add(id);
        renderRosterTable();
      } else if (e.target.closest('.btn-open-single')) {
        acct.active = true;
        scheduleRosterSave();
        launchSelectedTabs(id);
      } else if (e.target.closest('.btn-clear-cookies')) {
        if (isElectron) {
          await window.electronAPI.clearPartition(RosterUtils.getPartitionName(acct));
        }
        if (state.tabs.has(id)) {
          await retryOrResetTabLogin(id, false);
        }
        showToast(`Reset session cookies for ${acct.name}`, 'success');
      } else if (e.target.closest('.btn-delete-row')) {
        closeTab(id);
        state.roster = state.roster.filter((a) => a.id !== id);
        scheduleRosterSave();
        renderRosterTable();
      }
    });

    // Ulinc 2/3 Pane Controls
    dom.btnUlincBack.addEventListener('click', () => {
      const tab = state.tabs.get(state.activeTabId);
      if (isElectron && tab && tab.ulincView && tab.ulincView.canGoBack()) {
        tab.ulincView.goBack();
      }
    });
    dom.btnUlincForward.addEventListener('click', () => {
      const tab = state.tabs.get(state.activeTabId);
      if (isElectron && tab && tab.ulincView && tab.ulincView.canGoForward()) {
        tab.ulincView.goForward();
      }
    });
    dom.btnUlincReload.addEventListener('click', () => {
      const tab = state.tabs.get(state.activeTabId);
      if (isElectron && tab && tab.ulincView) {
        tab.ulincView.reload();
      } else if (state.activeTabId) {
        retryOrResetTabLogin(state.activeTabId, false);
      }
    });

    dom.btnReloginActive.addEventListener('click', () => {
      if (state.activeTabId) retryOrResetTabLogin(state.activeTabId, false);
    });
    dom.btnResetActiveSession.addEventListener('click', () => {
      if (state.activeTabId) retryOrResetTabLogin(state.activeTabId, true);
    });
    dom.btnEditActiveCreds.addEventListener('click', () => {
      const id = state.activeTabId;
      if (id) state.revealedRows.add(id);
      setViewMode('roster');
    });

    dom.btnInsertCalSnippet.addEventListener('click', () => {
      const snippets = (state.settings && state.settings.snippets) || [];
      const calSnip = snippets.find((s) => s.shortcut === '/cal') || snippets[0];
      if (calSnip) insertOrCopySnippet(calSnip);
    });

    // Calendly 1/3 Pane Controls
    dom.btnCopyCalendly.addEventListener('click', () => copyActiveCalendlyLink());

    dom.btnOpenCalendlyExt.addEventListener('click', () => {
      const acct = getAccountById(state.activeTabId);
      const tab = state.tabs.get(state.activeTabId);
      const url = getEffectiveCalendlyUrl(acct, tab);
      if (!url) {
        showToast('No Calendly link configured for this account.', 'error');
        return;
      }
      if (isElectron) window.electronAPI.openExternal(url);
      else window.open(url, '_blank', 'noopener');
    });

    dom.btnResetRatio.addEventListener('click', () => {
      state.settings.splitRatio = DEFAULT_SPLIT_RATIO;
      state.settings.calendlyCollapsed = false;
      applySplitSettings();
      storage.saveSettings(state.settings);
      showToast('Reset split to 2/3 Ulinc + 1/3 Calendly');
    });

    dom.btnCollapseCalendly.addEventListener('click', () => toggleCalendlyCollapsed(true));
    dom.calendlyCollapsedRail.addEventListener('click', () => toggleCalendlyCollapsed(false));

    // Smart paste into Prospect Name ("Jane Doe <jane@acme.com>")
    dom.prefillNameInput.addEventListener('paste', (e) => {
      const raw = e.clipboardData && e.clipboardData.getData('text/plain');
      if (!raw) return;
      const parsed = RosterUtils.parseSmartProspectInput(raw);
      if (parsed.email) {
        e.preventDefault();
        dom.prefillNameInput.value = parsed.name;
        dom.prefillEmailInput.value = parsed.email;
      }
    });

    dom.prospectPrefillForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const id = state.activeTabId;
      const acct = getAccountById(id);
      const tab = state.tabs.get(id);
      if (!acct || !tab) return;

      // Also check if user typed "Name <email>" without paste event
      let name = dom.prefillNameInput.value.trim();
      let email = dom.prefillEmailInput.value.trim();
      if (!email && name.includes('@')) {
        const parsed = RosterUtils.parseSmartProspectInput(name);
        name = parsed.name;
        email = parsed.email;
        dom.prefillNameInput.value = name;
        dom.prefillEmailInput.value = email;
      }

      tab.prospect = { name, email };
      createCalendlySlotContent(acct, tab);
      updateActivePaneToolbar();

      // Update live slash-snippets in Ulinc webview with prospect's first name!
      if (isElectron && tab.ulincView) {
        const snipScript = UlincAutoLogin.buildSlashExpanderScript(buildSnippetsMapForAccount(acct, tab));
        tab.ulincView.executeJavaScript(snipScript, true).catch(() => {});
      }

      showToast(
        name || email ? `Pre-filled Calendly for ${name || email}` : 'Reloaded clean Calendly form',
        'success'
      );
    });

    dom.btnClearPrefill.addEventListener('click', () => {
      const id = state.activeTabId;
      const acct = getAccountById(id);
      const tab = state.tabs.get(id);
      if (!acct || !tab) return;
      tab.prospect = { name: '', email: '' };
      dom.prefillNameInput.value = '';
      dom.prefillEmailInput.value = '';
      createCalendlySlotContent(acct, tab);
      updateActivePaneToolbar();
    });

    // Quick Account Switcher Modal (Cmd/Ctrl + K)
    dom.btnOpenPalette.addEventListener('click', openPalette);
    dom.paletteModal.addEventListener('click', (e) => {
      if (e.target === dom.paletteModal) closePalette();
      const item = e.target.closest('[data-acct-id]');
      if (item) {
        closePalette();
        launchSelectedTabs(item.dataset.acctId);
      }
    });
    dom.paletteSearchInput.addEventListener('input', () => {
      state.paletteHighlightIdx = 0;
      renderPaletteResults();
    });
    dom.paletteSearchInput.addEventListener('keydown', (e) => {
      const matches = getPaletteMatches();
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        state.paletteHighlightIdx = Math.min(matches.length - 1, state.paletteHighlightIdx + 1);
        renderPaletteResults();
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        state.paletteHighlightIdx = Math.max(0, state.paletteHighlightIdx - 1);
        renderPaletteResults();
      } else if (e.key === 'Enter') {
        e.preventDefault();
        const chosen = matches[state.paletteHighlightIdx];
        if (chosen) {
          closePalette();
          launchSelectedTabs(chosen.id);
        }
      } else if (e.key === 'Escape') {
        closePalette();
      }
    });

    // Snippets & Text Blaze Modal
    dom.btnOpenSnippets.addEventListener('click', () => {
      renderSnippetsModal();
      dom.snippetsModal.hidden = false;
    });
    dom.btnCloseSnippets.addEventListener('click', () => {
      dom.snippetsModal.hidden = true;
    });
    dom.snippetsModal.addEventListener('click', (e) => {
      if (e.target === dom.snippetsModal) dom.snippetsModal.hidden = true;
    });

    dom.btnDetectTextBlaze.addEventListener('click', async () => {
      if (!isElectron) {
        showToast('Run inside Electron desktop app (npm start) to auto-detect local Chrome extensions.');
        return;
      }
      const res = await window.electronAPI.detectTextBlaze();
      if (res && res.found) {
        state.settings.extensionPath = res.path;
        await storage.saveSettings(state.settings);
        renderSnippetsModal();
        showToast('Linked Text Blaze extension from Chrome profile!', 'success');
      } else {
        showToast('Text Blaze extension not found in default Chrome profile — pick folder or use Text Blaze Desktop.', 'error');
      }
    });

    dom.btnPickExtFolder.addEventListener('click', async () => {
      if (!isElectron) {
        showToast('Extension folder picker is available in the Electron desktop app.');
        return;
      }
      const res = await window.electronAPI.pickExtensionFolder();
      if (!res || res.canceled) return;
      if (!res.valid) {
        showToast('Selected folder does not contain a manifest.json file.', 'error');
        return;
      }
      state.settings.extensionPath = res.path;
      await storage.saveSettings(state.settings);
      renderSnippetsModal();
      showToast('Linked Chrome extension folder!', 'success');
    });

    dom.btnAddSnippet.addEventListener('click', () => {
      state.settings.snippets.push({
        id: RosterUtils.generateId(),
        shortcut: '/new',
        label: 'Custom Snippet',
        body: 'Hi {prospect_first_name}, book a time on my calendar here: {calendly}'
      });
      storage.saveSettings(state.settings);
      renderSnippetsModal();
    });

    dom.snippetList.addEventListener('input', (e) => {
      const card = e.target.closest('.snippet-card');
      if (!card) return;
      const idx = Number(card.dataset.idx);
      const snip = state.settings.snippets[idx];
      if (!snip) return;
      const field = e.target.dataset.sfield;
      if (field) {
        snip[field] = e.target.value;
        storage.saveSettings(state.settings);
      }
    });

    dom.snippetList.addEventListener('click', (e) => {
      const card = e.target.closest('.snippet-card');
      if (!card) return;
      const idx = Number(card.dataset.idx);
      const snip = state.settings.snippets[idx];
      if (!snip) return;

      if (e.target.closest('.btn-use-snippet')) {
        dom.snippetsModal.hidden = true;
        insertOrCopySnippet(snip);
      } else if (e.target.closest('.btn-remove-snippet')) {
        state.settings.snippets.splice(idx, 1);
        storage.saveSettings(state.settings);
        renderSnippetsModal();
      }
    });

    // Global Keyboard Shortcuts
    window.addEventListener('keydown', (e) => {
      const mod = isMac ? e.metaKey : e.ctrlKey;

      // Cmd/Ctrl + K -> Quick Tab Switcher
      if (mod && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        if (dom.paletteModal.hidden) openPalette();
        else closePalette();
        return;
      }

      // Cmd/Ctrl + B -> Collapse/Expand 1/3 Calendly Drawer
      if (mod && e.key.toLowerCase() === 'b' && state.viewMode === 'workspace') {
        e.preventDefault();
        toggleCalendlyCollapsed();
        return;
      }

      // Cmd/Ctrl + Shift + C -> Copy active Calendly link
      if (mod && e.shiftKey && e.key.toLowerCase() === 'c' && state.viewMode === 'workspace') {
        e.preventDefault();
        copyActiveCalendlyLink();
        return;
      }

      // Ctrl + Tab / Ctrl + Shift + Tab -> Cycle open tabs
      if (e.ctrlKey && e.key === 'Tab' && state.tabOrder.length > 1) {
        e.preventDefault();
        const curIdx = state.tabOrder.indexOf(state.activeTabId);
        const delta = e.shiftKey ? -1 : 1;
        const nextIdx = (curIdx + delta + state.tabOrder.length) % state.tabOrder.length;
        setViewMode('workspace');
        selectTab(state.tabOrder[nextIdx]);
        return;
      }

      // Alt + 1..9 -> Jump to tab 1..9
      if (e.altKey && /^[1-9]$/.test(e.key)) {
        const idx = Number(e.key) - 1;
        if (idx < state.tabOrder.length) {
          e.preventDefault();
          setViewMode('workspace');
          selectTab(state.tabOrder[idx]);
        }
      }

      if (e.key === 'Escape') {
        if (!dom.paletteModal.hidden) closePalette();
        if (!dom.snippetsModal.hidden) dom.snippetsModal.hidden = true;
      }
    });
  }

  async function copyActiveCalendlyLink() {
    const acct = getAccountById(state.activeTabId);
    const tab = state.tabs.get(state.activeTabId);
    const url = getEffectiveCalendlyUrl(acct, tab);
    if (!url) {
      showToast('No Calendly link set for this user.', 'error');
      return;
    }
    try {
      await navigator.clipboard.writeText(url);
      dom.copyCalendlyLabel.textContent = 'Copied!';
      setTimeout(() => {
        dom.copyCalendlyLabel.textContent = 'Copy Link';
      }, 1500);
      showToast(`Copied ${acct.name}'s Calendly link!`, 'success');
    } catch (_) {
      showToast(url);
    }
  }

  function downloadBrowserCsv(csvContent, fileName) {
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  // =========================================================================
  // Bootstrap
  // =========================================================================

  async function init() {
    state.settings = await storage.loadSettings();
    state.roster = await storage.loadRoster();

    applySplitSettings();
    initSplitResizer();
    bindEvents();
    renderRosterTable();
    renderTabStrip();
  }

  init();
})();
