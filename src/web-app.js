import * as XLSX from 'xlsx';
import RosterUtils from './shared/roster-utils';
import {
  auth,
  db,
  OperationType,
  handleFirestoreError,
  signInWithGooglePopup,
  signOut,
  onAuthStateChanged,
  collection,
  doc,
  query,
  where,
  onSnapshot,
  setDoc,
  updateDoc,
  deleteDoc,
  writeBatch,
  serverTimestamp
} from './firebase-client';

const ULINC_LOGIN_URL = 'https://ulinc.co/login';
const DEFAULT_SPLIT_RATIO = 0.6667;
const isMac = /Mac|iPod|iPhone|iPad/i.test(navigator.platform || '');

const DEFAULT_SNIPPETS = [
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
  },
  {
    id: 'snip_intro',
    shortcut: '/intro',
    label: 'Warm Intro',
    body: "Thanks for connecting, {prospect_first_name}! Happy to share a few ideas — you can book directly on {first_name}'s calendar anytime: {calendly}"
  }
];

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

const EMAIL_REGEX = /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/;

const state = {
  user: null,
  proxyReady: false,
  unsubRoster: null,
  unsubPrefs: null,

  roster: [],
  settings: {
    splitRatio: DEFAULT_SPLIT_RATIO,
    calendlyCollapsed: false,
    staggerMs: 3200,
    snippets: [...DEFAULT_SNIPPETS]
  },

  viewMode: 'roster',
  rosterSearch: '',
  activeTagFilter: 'ALL',
  showAllCodes: false,
  revealedRows: new Set(),

  tabs: new Map(),
  tabOrder: [],
  activeTabId: null,

  loginQueue: [],
  queueTimer: null,
  queueInFlightId: null,
  rateLimitCooldownUntil: 0,
  paletteHighlightIdx: 0
};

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

  btnGoogleSignin: document.getElementById('btn-google-signin'),
  authUserPill: document.getElementById('auth-user-pill'),
  authUserEmail: document.getElementById('auth-user-email'),
  btnGoogleSignout: document.getElementById('btn-google-signout'),
  authFallbackBanner: document.getElementById('auth-fallback-banner'),
  authFallbackMsg: document.getElementById('auth-fallback-msg'),
  authOpenStandaloneLink: document.getElementById('auth-open-standalone-link'),

  rosterLayer: document.getElementById('roster-layer'),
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
  emptyStateHeading: document.getElementById('empty-state-heading'),
  emptyStateDesc: document.getElementById('empty-state-desc'),
  rosterTable: document.getElementById('roster-table'),
  btnEmptyUpload: document.getElementById('btn-empty-upload'),
  btnEmptySample: document.getElementById('btn-empty-sample'),
  rosterSummaryText: document.getElementById('roster-summary-text'),

  splitWorkspace: document.getElementById('split-workspace'),
  splitResizer: document.getElementById('split-resizer'),
  dragShield: document.getElementById('drag-shield'),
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

  addUserModal: document.getElementById('add-user-modal'),
  btnCloseAddUser: document.getElementById('btn-close-add-user'),
  btnCancelAddUser: document.getElementById('btn-cancel-add-user'),
  addUserForm: document.getElementById('add-user-form'),
  newUserName: document.getElementById('new-user-name'),
  newUserEmail: document.getElementById('new-user-email'),
  newUserCode: document.getElementById('new-user-code'),
  newUserCalendar: document.getElementById('new-user-calendar'),
  newUserTag: document.getElementById('new-user-tag'),

  snippetsModal: document.getElementById('snippets-modal'),
  btnCloseSnippets: document.getElementById('btn-close-snippets'),
  btnAddSnippet: document.getElementById('btn-add-snippet'),
  snippetList: document.getElementById('snippet-list'),

  toastStack: document.getElementById('toast-stack')
};

if (isMac) {
  dom.kbdJumpHint.textContent = '⌘K';
}

// Embedded iframe check for "Open in Browser to Sign In" fallback
const standaloneHref = (() => {
  const u = new URL(window.location.href);
  if (u.hostname === '127.0.0.1') u.hostname = 'localhost';
  return u.toString();
})();
dom.authOpenStandaloneLink.href = standaloneHref;
if (window.self !== window.top) {
  dom.authFallbackBanner.hidden = false;
}

// =========================================================================
// Helpers & Validation
// =========================================================================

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

function sanitizeAccountPayload(raw, ownerId) {
  const email = String(raw.email || '').trim().slice(0, 320);
  if (!EMAIL_REGEX.test(email)) {
    return { valid: false, reason: `Invalid email address: "${email || '(empty)'}"` };
  }

  let name = String(raw.name || '').trim().slice(0, 160);
  if (!name) {
    name = email
      .split('@')[0]
      .replace(/[._-]+/g, ' ')
      .replace(/\b\w/g, (c) => c.toUpperCase())
      .trim()
      .slice(0, 160) || 'Account';
  }

  const code = String(raw.code ?? '').slice(0, 256);
  let calendar = RosterUtils.normalizeCalendarUrl(String(raw.calendar || '').trim()).slice(0, 2048);
  if (calendar && !/^https?:\/\/.+/i.test(calendar)) {
    calendar = '';
  }

  const tag = String(raw.tag || '').trim().slice(0, 80);
  const active = raw.active !== false;

  return {
    valid: true,
    docData: {
      ownerId,
      name,
      email,
      code,
      calendar,
      tag,
      active
    }
  };
}

// =========================================================================
// Authentication & Proxy Session Cookie Sync
// =========================================================================

async function syncBackendProxyTicket(user) {
  if (!user) {
    state.proxyReady = false;
    await fetch('/api/proxy-logout', { method: 'POST', credentials: 'same-origin' }).catch(() => {});
    return false;
  }
  try {
    const idToken = await user.getIdToken();
    const res = await fetch('/api/proxy-session', {
      method: 'POST',
      credentials: 'same-origin',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${idToken}`
      },
      body: '{}'
    });
    state.proxyReady = res.ok;
    return res.ok;
  } catch (err) {
    console.warn('Could not initialize proxy ticket:', err);
    state.proxyReady = false;
    return false;
  }
}

async function ensureSignedIn() {
  if (auth.currentUser) {
    if (!state.proxyReady) {
      await syncBackendProxyTicket(auth.currentUser);
    }
    return auth.currentUser;
  }

  try {
    const cred = await signInWithGooglePopup();
    dom.authFallbackBanner.hidden = window.self === window.top;
    await syncBackendProxyTicket(cred.user);
    return cred.user;
  } catch (err) {
    const code = String((err && err.code) || '');
    if (
      code === 'auth/popup-blocked' ||
      code === 'auth/popup-closed-by-user' ||
      code === 'auth/cancelled-popup-request' ||
      code === 'auth/unauthorized-domain'
    ) {
      dom.authFallbackBanner.hidden = false;
      if (code === 'auth/unauthorized-domain') {
        dom.authFallbackMsg.textContent =
          'Sign-in domain authorization is still propagating (~60s). Open in a browser tab or reload shortly:';
      }
    }
    showToast(`Sign-in required to save accounts (${code || err.message})`, 'error');
    return null;
  }
}

function cleanupSubscriptions() {
  if (state.unsubRoster) {
    state.unsubRoster();
    state.unsubRoster = null;
  }
  if (state.unsubPrefs) {
    state.unsubPrefs();
    state.unsubPrefs = null;
  }
}

function attachAuthenticatedListeners(user) {
  cleanupSubscriptions();

  const rosterQ = query(collection(db, 'rosterAccounts'), where('ownerId', '==', user.uid));
  state.unsubRoster = onSnapshot(
    rosterQ,
    (snapshot) => {
      const items = [];
      snapshot.forEach((docSnap) => {
        const d = docSnap.data();
        items.push({
          id: docSnap.id,
          name: d.name || '',
          email: d.email || '',
          code: d.code || '',
          calendar: d.calendar || '',
          tag: d.tag || '',
          active: d.active !== false,
          createdAtMs: d.createdAt && typeof d.createdAt.toMillis === 'function' ? d.createdAt.toMillis() : 0
        });
      });
      items.sort((a, b) => a.createdAtMs - b.createdAtMs || a.name.localeCompare(b.name));
      state.roster = items;
      if (state.viewMode === 'roster') {
        renderRosterTable();
      } else {
        updateRosterCounters();
      }
      renderTabStrip();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.LIST, 'rosterAccounts');
      } else {
        console.error('Roster listener error:', err);
      }
    }
  );

  const prefsRef = doc(db, 'workspacePrefs', user.uid);
  state.unsubPrefs = onSnapshot(
    prefsRef,
    (docSnap) => {
      if (!docSnap.exists()) return;
      const d = docSnap.data();
      let parsedSnippets = DEFAULT_SNIPPETS;
      if (d.snippetsJson) {
        try {
          const arr = JSON.parse(d.snippetsJson);
          if (Array.isArray(arr) && arr.length > 0) parsedSnippets = arr;
        } catch (_) {
          // keep defaults
        }
      }
      state.settings = {
        splitRatio: typeof d.splitRatio === 'number' ? d.splitRatio : DEFAULT_SPLIT_RATIO,
        calendlyCollapsed: Boolean(d.calendlyCollapsed),
        staggerMs: typeof d.staggerMs === 'number' && d.staggerMs >= 1500 ? d.staggerMs : 3200,
        snippets: parsedSnippets
      };
      applySplitSettings();
      broadcastSnippetsToOpenFrames();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.GET, `workspacePrefs/${user.uid}`);
      }
    }
  );
}

let prefsSaveTimer = null;
function scheduleSaveSettings() {
  if (!auth.currentUser) return;
  clearTimeout(prefsSaveTimer);
  prefsSaveTimer = setTimeout(async () => {
    const u = auth.currentUser;
    if (!u) return;
    const payload = {
      ownerId: u.uid,
      splitRatio: Math.min(0.85, Math.max(0.35, Number(state.settings.splitRatio) || DEFAULT_SPLIT_RATIO)),
      calendlyCollapsed: Boolean(state.settings.calendlyCollapsed),
      staggerMs: Math.min(15000, Math.max(1500, Number(state.settings.staggerMs) || 3200)),
      snippetsJson: JSON.stringify(state.settings.snippets || DEFAULT_SNIPPETS).slice(0, 16000),
      updatedAt: serverTimestamp()
    };
    try {
      await setDoc(doc(db, 'workspacePrefs', u.uid), payload);
    } catch (err) {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.WRITE, `workspacePrefs/${u.uid}`);
      }
    }
  }, 350);
}

// =========================================================================
// Firestore Roster Mutations
// =========================================================================

async function upsertAccountsBatch(incomingAccounts, sourceLabel) {
  if (!Array.isArray(incomingAccounts) || incomingAccounts.length === 0) {
    showToast(`No valid user rows found in ${sourceLabel}. Expected Name, Email, Code, Calendar.`, 'error');
    return;
  }

  const user = await ensureSignedIn();
  if (!user) return;

  const existingByEmail = new Map();
  for (const acct of state.roster) {
    existingByEmail.set(acct.email.trim().toLowerCase(), acct);
  }

  const batch = writeBatch(db);
  let added = 0;
  let updated = 0;
  let skippedInvalid = 0;

  for (const raw of incomingAccounts) {
    const emailKey = String(raw.email || '').trim().toLowerCase();
    const existing = emailKey ? existingByEmail.get(emailKey) : null;

    const mergedRaw = existing
      ? {
          name: raw.name || existing.name,
          email: raw.email || existing.email,
          code: raw.code !== '' ? raw.code : existing.code,
          calendar: raw.calendar !== '' ? raw.calendar : existing.calendar,
          tag: raw.tag || existing.tag || '',
          active: true
        }
      : raw;

    const check = sanitizeAccountPayload(mergedRaw, user.uid);
    if (!check.valid) {
      skippedInvalid++;
      continue;
    }

    if (existing) {
      const ref = doc(db, 'rosterAccounts', existing.id);
      batch.update(ref, {
        ...check.docData,
        updatedAt: serverTimestamp()
      });
      updated++;
    } else {
      const ref = doc(collection(db, 'rosterAccounts'));
      batch.set(ref, {
        ...check.docData,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      });
      added++;
    }
  }

  if (added === 0 && updated === 0) {
    showToast(`Skipped ${skippedInvalid} row(s) with missing or invalid Ulinc email addresses.`, 'error');
    return;
  }

  try {
    await batch.commit();
    const parts = [];
    if (added > 0) parts.push(`${added} added`);
    if (updated > 0) parts.push(`${updated} updated`);
    if (skippedInvalid > 0) parts.push(`${skippedInvalid} skipped`);
    showToast(`Saved roster (${parts.join(', ')})`, 'success');
  } catch (err) {
    if (String(err && err.message).includes('Missing or insufficient permissions')) {
      handleFirestoreError(err, OperationType.WRITE, 'rosterAccounts');
    } else {
      showToast(`Failed saving accounts: ${err.message}`, 'error');
    }
  }
}

async function updateAccountFields(accountId, partialUpdates) {
  const user = await ensureSignedIn();
  if (!user) return;
  const current = getAccountById(accountId);
  if (!current) return;

  const candidate = { ...current, ...partialUpdates };
  const check = sanitizeAccountPayload(candidate, user.uid);
  if (!check.valid) {
    showToast(check.reason, 'error');
    renderRosterTable();
    return;
  }

  try {
    await updateDoc(doc(db, 'rosterAccounts', accountId), {
      ...check.docData,
      updatedAt: serverTimestamp()
    });
  } catch (err) {
    if (String(err && err.message).includes('Missing or insufficient permissions')) {
      handleFirestoreError(err, OperationType.UPDATE, `rosterAccounts/${accountId}`);
    } else {
      showToast(`Update failed: ${err.message}`, 'error');
    }
  }
}

async function deleteAccountDoc(accountId) {
  if (!auth.currentUser) return;
  closeTab(accountId);
  try {
    await deleteDoc(doc(db, 'rosterAccounts', accountId));
  } catch (err) {
    if (String(err && err.message).includes('Missing or insufficient permissions')) {
      handleFirestoreError(err, OperationType.DELETE, `rosterAccounts/${accountId}`);
    }
  }
}

// =========================================================================
// Roster View & Excel/CSV/Paste Importer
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
  const tags = Array.from(new Set(state.roster.map((a) => String(a.tag || '').trim()).filter(Boolean))).sort();
  if (tags.length === 0) {
    dom.tagFilterGroup.innerHTML = '';
    if (state.activeTagFilter !== 'ALL') state.activeTagFilter = 'ALL';
    return;
  }
  dom.tagFilterGroup.innerHTML = ['ALL', ...tags]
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
    state.tabOrder.length > 0 ? `Launch / Sync Tabs (${selected})` : `Launch Workspace Tabs (${selected})`;
  dom.btnLaunchTabs.disabled = selected === 0;
  dom.rosterSummaryText.textContent = state.user
    ? `${total} account${total === 1 ? '' : 's'} saved (${selected} selected to open)`
    : 'Sign in with Google to load or save your roster';

  const filtered = getFilteredRoster();
  const allChecked = filtered.length > 0 && filtered.every((a) => a.active !== false);
  dom.checkboxSelectAll.checked = allChecked;
  dom.checkboxSelectAll.indeterminate = !allChecked && filtered.some((a) => a.active !== false);

  if (total === 0) {
    dom.rosterTable.style.display = 'none';
    dom.emptyRosterState.style.display = 'block';
    dom.emptyStateHeading.textContent = state.user
      ? 'Your roster is empty'
      : 'No user accounts loaded yet';
    dom.emptyStateDesc.innerHTML = state.user
      ? 'Drop your <strong>Excel (.xlsx)</strong> or <strong>CSV</strong> sheet above, paste cells from Google Sheets/Excel, or add an account manually.'
      : 'Drop your <strong>Excel (.xlsx)</strong> or <strong>CSV</strong> sheet above or paste rows from Google Sheets/Excel — you\'ll be prompted to sign in with Google to save your roster.';
  } else {
    dom.rosterTable.style.display = 'table';
    dom.emptyRosterState.style.display = 'none';
  }
}

function getTabBadgeMarkup(accountId) {
  const tab = state.tabs.get(accountId);
  if (!tab) return '<span class="row-status-badge badge-idle">Not open</span>';
  if (tab.status === 'ready') return '<span class="row-status-badge badge-ready">Signed in</span>';
  if (tab.status === 'working') {
    return `<span class="row-status-badge badge-working">${escapeHtml(tab.statusText || 'Signing in…')}</span>`;
  }
  if (tab.status === 'error') return '<span class="row-status-badge badge-error">Check login</span>';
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
              title="Reset isolated Ulinc session for this user"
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

async function handleFileObject(file) {
  if (!file) return;
  const fileName = file.name || 'spreadsheet';
  const ext = fileName.split('.').pop().toLowerCase();

  try {
    let parsed;
    if (ext === 'xlsx' || ext === 'xls') {
      const ab = await file.arrayBuffer();
      const wb = XLSX.read(ab, { type: 'array' });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      parsed = RosterUtils.rowsToAccounts(matrix);
    } else {
      const text = await file.text();
      parsed = RosterUtils.parseTextToAccounts(text);
    }
    await upsertAccountsBatch(parsed.accounts, fileName);
  } catch (err) {
    console.error('Spreadsheet import error:', err);
    showToast(`Could not read ${fileName}: ${err.message}`, 'error');
  }
}

// =========================================================================
// Multi-Tab Ulinc Proxy Session + 1/3 Calendly Workspace
// =========================================================================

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
  const snippets = (state.settings && state.settings.snippets) || DEFAULT_SNIPPETS;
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

function sendSnippetsToTabFrame(acct, tab) {
  if (!acct || !tab || !tab.ulincFrame || !tab.ulincFrame.contentWindow) return;
  try {
    tab.ulincFrame.contentWindow.postMessage(
      {
        type: 'ulink:set-snippets',
        snippetsMap: buildSnippetsMapForAccount(acct, tab)
      },
      window.location.origin
    );
  } catch (_) {
    // ignore before frame ready
  }
}

function broadcastSnippetsToOpenFrames() {
  for (const [id, tab] of state.tabs.entries()) {
    const acct = getAccountById(id);
    if (acct) sendSnippetsToTabFrame(acct, tab);
  }
}

function renderTabStrip() {
  if (state.tabOrder.length === 0) {
    dom.tabStrip.innerHTML = '';
    dom.tabStrip.appendChild(dom.tabEmptyHint);
    dom.tabEmptyHint.hidden = false;
    updateQueueProgressIndicator();
    return;
  }

  dom.tabEmptyHint.hidden = true;
  dom.tabStrip.innerHTML = state.tabOrder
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
            title="Close tab"
            aria-label="Close ${escapeHtml(acct.name)} tab"
          >
            ×
          </button>
        </div>
      `;
    })
    .join('');

  updateQueueProgressIndicator();
}

function updateQueueProgressIndicator() {
  const total = state.tabOrder.length;
  if (total === 0) {
    dom.queueProgressPill.hidden = true;
    return;
  }
  let pending = 0;
  let ready = 0;
  for (const id of state.tabOrder) {
    const t = state.tabs.get(id);
    if (!t) continue;
    if (t.status === 'queued' || t.status === 'working') pending++;
    if (t.status === 'ready') ready++;
  }
  if (pending > 0) {
    dom.queueProgressPill.hidden = false;
    dom.queueProgressText.textContent = `Auto-signing in ${ready}/${total}…`;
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

function createCalendlySlotContent(acct, tab) {
  tab.calSlot.innerHTML = '';
  tab.calFrame = null;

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
    form.addEventListener('submit', async (e) => {
      e.preventDefault();
      const normalized = RosterUtils.normalizeCalendarUrl(input.value);
      if (!normalized) return;
      await updateAccountFields(acct.id, { calendar: normalized });
      acct.calendar = normalized;
      createCalendlySlotContent(acct, tab);
      updateActivePaneToolbar();
      showToast(`Saved Calendly link for ${acct.name}`, 'success');
    });
    tab.calSlot.appendChild(card);
    return;
  }

  const iframe = document.createElement('iframe');
  iframe.src = targetUrl;
  iframe.title = `${acct.name} Calendly`;
  tab.calFrame = iframe;
  tab.calSlot.appendChild(iframe);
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
  if (state.loginQueue.length === 0) return;
  const cooldownRemaining = Math.max(0, state.rateLimitCooldownUntil - Date.now());
  state.queueTimer = setTimeout(pumpLoginQueue, Math.max(delayMs, cooldownRemaining));
}

function finishQueueInFlight(accountId, wasCachedSession) {
  if (state.queueInFlightId === accountId) {
    state.queueInFlightId = null;
    const baseStagger = (state.settings && state.settings.staggerMs) || 3200;
    scheduleQueueAdvance(wasCachedSession ? 500 : baseStagger);
  }
}

function scheduleRateLimitRetry(accountId, suggestedSec = 18) {
  const tab = state.tabs.get(accountId);
  if (!tab) return;

  clearTabRetryTimers(tab);
  tab.rateLimitRetries = (tab.rateLimitRetries || 0) + 1;

  if (tab.rateLimitRetries > 5) {
    tab.status = 'error';
    tab.statusText = '429 Rate Limit';
    tab.errorMsg = 'Ulinc rate-limited login attempts (429 Too Many Requests). Wait ~30s and click Auto-Login.';
    if (tab.loadingOverlay) tab.loadingOverlay.hidden = true;
    finishQueueInFlight(accountId, false);
    renderTabStrip();
    if (state.activeTabId === accountId) updateActivePaneToolbar();
    return;
  }

  let activeCooldowns = 0;
  for (const t of state.tabs.values()) {
    if (t.retryTimer) activeCooldowns++;
  }
  const baseSec = Math.max(15, Number(suggestedSec) || 18) + (tab.rateLimitRetries - 1) * 10;
  let remainingSec = baseSec + activeCooldowns * 3;

  state.rateLimitCooldownUntil = Math.max(
    state.rateLimitCooldownUntil,
    Date.now() + (remainingSec + 2) * 1000
  );
  if (state.queueInFlightId === accountId) {
    state.queueInFlightId = null;
  }
  scheduleQueueAdvance((remainingSec + 3) * 1000);

  tab.status = 'working';
  tab.statusText = `429 retry in ${remainingSec}s…`;
  if (tab.loadingLabel) {
    tab.loadingLabel.textContent = `Ulinc rate limit (429) — auto-retrying in ${remainingSec}s…`;
  }

  renderTabStrip();
  if (state.activeTabId === accountId) updateActivePaneToolbar();

  tab.countdownInterval = setInterval(() => {
    remainingSec = Math.max(1, remainingSec - 1);
    tab.statusText = `429 retry in ${remainingSec}s…`;
    if (tab.loadingLabel) {
      tab.loadingLabel.textContent = `Ulinc rate limit (429) — auto-retrying in ${remainingSec}s…`;
    }
    renderTabStrip();
    if (state.activeTabId === accountId) updateActivePaneToolbar();
  }, 1000);

  tab.retryTimer = setTimeout(() => {
    clearTabRetryTimers(tab);
    tab.started = false;
    startTabSession(accountId, false);
  }, remainingSec * 1000);
}

function mountProxiedUlincFrame(acct, tab, entryUrl) {
  if (!tab.ulincFrame) {
    const iframe = document.createElement('iframe');
    iframe.title = `${acct.name} Ulinc`;
    iframe.addEventListener('load', () => {
      if (tab.loadingOverlay) tab.loadingOverlay.hidden = true;
      sendSnippetsToTabFrame(acct, tab);
    });
    tab.ulincFrame = iframe;
    tab.ulincSlot.appendChild(iframe);
  }
  tab.ulincFrame.src = entryUrl;
}

async function startTabSession(accountId, forceReset = false) {
  const acct = getAccountById(accountId);
  const tab = state.tabs.get(accountId);
  if (!acct || !tab || (tab.started && !forceReset)) return;

  const user = await ensureSignedIn();
  if (!user) return;

  tab.started = true;
  tab.status = 'working';
  tab.statusText = 'Signing in…';
  tab.errorMsg = '';
  state.queueInFlightId = accountId;

  if (tab.loadingOverlay) {
    tab.loadingOverlay.hidden = false;
    tab.loadingLabel.textContent = `Auto-signing ${acct.name} into ulinc.co…`;
  }

  if (!tab.calMounted) {
    tab.calMounted = true;
    createCalendlySlotContent(acct, tab);
  }

  renderTabStrip();
  if (state.activeTabId === accountId) updateActivePaneToolbar();

  try {
    const idToken = await user.getIdToken();
    const res = await fetch(`/api/ulinc/${encodeURIComponent(accountId)}/autologin`, {
      method: 'POST',
      credentials: 'same-origin',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${idToken}`
      },
      body: JSON.stringify({ forceReset })
    });

    const data = await res.json();

    if (data.state === 'rate_limited') {
      scheduleRateLimitRetry(accountId, data.retryAfterSec);
      return;
    }

    if (data.state === 'authenticated') {
      clearTabRetryTimers(tab);
      tab.rateLimitRetries = 0;
      tab.status = 'ready';
      tab.statusText = 'Signed in';
      tab.currentUrl = data.upstreamUrl || 'https://ulinc.co/';
      mountProxiedUlincFrame(acct, tab, data.entryUrl);
      finishQueueInFlight(accountId, Boolean(data.cached));
    } else {
      tab.status = 'error';
      tab.statusText = 'Check login';
      tab.errorMsg = data.error || 'Could not sign into Ulinc — verify Email and Code.';
      if (data.entryUrl) {
        mountProxiedUlincFrame(acct, tab, data.entryUrl);
      } else if (tab.loadingOverlay) {
        tab.loadingOverlay.hidden = true;
      }
      finishQueueInFlight(accountId, false);
    }
  } catch (err) {
    tab.status = 'error';
    tab.statusText = 'Load error';
    tab.errorMsg = `Network error signing into Ulinc: ${err.message}`;
    if (tab.loadingOverlay) tab.loadingOverlay.hidden = true;
    finishQueueInFlight(accountId, false);
  }

  renderTabStrip();
  if (state.viewMode === 'roster') renderRosterTable();
  if (state.activeTabId === accountId) updateActivePaneToolbar();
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
      startTabSession(nextId, false);
      return;
    }
  }
}

function ensureTabMounted(accountId) {
  if (state.tabs.has(accountId)) return state.tabs.get(accountId);

  const ulincSlot = document.createElement('div');
  ulincSlot.className = 'webview-slot';
  ulincSlot.dataset.tabId = accountId;

  const loadingOverlay = document.createElement('div');
  loadingOverlay.className = 'iframe-loading-overlay';
  loadingOverlay.innerHTML = `
    <div class="spinner-ring"></div>
    <span class="loading-label">Queued for Ulinc sign-in…</span>
  `;
  ulincSlot.appendChild(loadingOverlay);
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
    rateLimitRetries: 0,
    retryTimer: null,
    countdownInterval: null,
    started: false,
    calMounted: false,
    prospect: { name: '', email: '' },
    ulincSlot,
    ulincFrame: null,
    loadingOverlay,
    loadingLabel: loadingOverlay.querySelector('.loading-label'),
    calSlot,
    calFrame: null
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

  if (activeTab && acct && !activeTab.calMounted) {
    activeTab.calMounted = true;
    createCalendlySlotContent(acct, activeTab);
  }

  if (activeTab && !activeTab.started) {
    const qIdx = state.loginQueue.indexOf(accountId);
    if (qIdx !== -1) state.loginQueue.splice(qIdx, 1);
    if (Date.now() >= state.rateLimitCooldownUntil) {
      startTabSession(accountId, false);
    } else {
      state.loginQueue.unshift(accountId);
    }
  }

  renderTabStrip();
  updateActivePaneToolbar();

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
      selectTab(state.tabOrder[Math.min(idx, state.tabOrder.length - 1)]);
    } else {
      state.activeTabId = null;
      setViewMode('roster');
    }
  }

  renderTabStrip();
  updateActivePaneToolbar();
}

async function launchSelectedTabs(focusAccountId) {
  const user = await ensureSignedIn();
  if (!user) return;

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

  for (const id of newlyQueued) {
    if (id !== targetFocus && !state.loginQueue.includes(id)) {
      state.loginQueue.push(id);
    }
  }

  if (state.loginQueue.length > 0 && !state.queueInFlightId) {
    scheduleQueueAdvance((state.settings && state.settings.staggerMs) || 3200);
  }
}

// =========================================================================
// Resizable 2/3 + 1/3 Split & Modals
// =========================================================================

function applySplitSettings() {
  const ratio = Math.min(0.85, Math.max(0.35, Number(state.settings.splitRatio) || DEFAULT_SPLIT_RATIO));
  document.documentElement.style.setProperty('--ulinc-ratio', `${(ratio * 100).toFixed(4)}%`);
  dom.splitWorkspace.classList.toggle('is-calendly-collapsed', Boolean(state.settings.calendlyCollapsed));
}

function toggleCalendlyCollapsed(forceValue) {
  state.settings.calendlyCollapsed =
    typeof forceValue === 'boolean' ? forceValue : !state.settings.calendlyCollapsed;
  applySplitSettings();
  scheduleSaveSettings();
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
    const clamped = Math.min(0.85, Math.max(0.35, (e.clientX - rect.left) / rect.width));
    state.settings.splitRatio = clamped;
    document.documentElement.style.setProperty('--ulinc-ratio', `${(clamped * 100).toFixed(4)}%`);
  });

  const stopDrag = () => {
    if (!dragging) return;
    dragging = false;
    dom.splitResizer.classList.remove('is-dragging');
    dom.dragShield.hidden = true;
    scheduleSaveSettings();
  };

  window.addEventListener('pointerup', stopDrag);
  window.addEventListener('pointercancel', stopDrag);

  dom.splitResizer.addEventListener('dblclick', () => {
    state.settings.splitRatio = DEFAULT_SPLIT_RATIO;
    applySplitSettings();
    scheduleSaveSettings();
    showToast('Snapped split to 2/3 Ulinc + 1/3 Calendly');
  });
}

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

function renderSnippetsModal() {
  const snippets = (state.settings && state.settings.snippets) || DEFAULT_SNIPPETS;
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

  if (tab && tab.ulincFrame && tab.ulincFrame.contentWindow && state.viewMode === 'workspace') {
    tab.ulincFrame.contentWindow.postMessage(
      { type: 'ulink:insert-text', text: expanded },
      window.location.origin
    );
    showToast(`Inserted / copied ${snip.shortcut} message!`, 'success');
    return;
  }

  showToast(`Copied expanded ${snip.shortcut} message to clipboard!`, 'success');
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
// Event Wiring
// =========================================================================

function bindEvents() {
  // Listen for navigation updates posted from same-origin Ulinc proxy iframes
  window.addEventListener('message', (e) => {
    if (e.origin !== window.location.origin || !e.data) return;
    if (e.data.type === 'ulink:nav' && e.data.accountId) {
      const tab = state.tabs.get(e.data.accountId);
      if (!tab) return;
      if (e.data.upstreamUrl) tab.currentUrl = e.data.upstreamUrl;
      if (state.activeTabId === e.data.accountId) {
        dom.activeUlincUrl.textContent = tab.currentUrl;
      }
    }
  });

  // Google Sign-In / Sign-Out
  dom.btnGoogleSignin.addEventListener('click', () => ensureSignedIn());
  dom.btnGoogleSignout.addEventListener('click', async () => {
    for (const id of [...state.tabOrder]) closeTab(id);
    await syncBackendProxyTicket(null);
    await signOut(auth);
    showToast('Signed out.');
  });

  // Roster / Workspace switcher
  dom.btnToggleRoster.addEventListener('click', () => {
    if (state.viewMode === 'roster' && state.tabOrder.length > 0) {
      setViewMode('workspace');
    } else {
      setViewMode('roster');
    }
  });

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

  dom.btnLaunchTabs.addEventListener('click', () => launchSelectedTabs());

  // Add User Modal
  const openAddModal = () => {
    dom.addUserForm.reset();
    if (state.activeTagFilter !== 'ALL') {
      dom.newUserTag.value = state.activeTagFilter;
    }
    dom.addUserModal.hidden = false;
    setTimeout(() => dom.newUserName.focus(), 10);
  };
  const closeAddModal = () => {
    dom.addUserModal.hidden = true;
  };
  dom.btnAddRow.addEventListener('click', openAddModal);
  dom.btnCloseAddUser.addEventListener('click', closeAddModal);
  dom.btnCancelAddUser.addEventListener('click', closeAddModal);
  dom.addUserModal.addEventListener('click', (e) => {
    if (e.target === dom.addUserModal) closeAddModal();
  });

  dom.addUserForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const raw = {
      name: dom.newUserName.value,
      email: dom.newUserEmail.value,
      code: dom.newUserCode.value,
      calendar: dom.newUserCalendar.value,
      tag: dom.newUserTag.value,
      active: true
    };
    closeAddModal();
    await upsertAccountsBatch([raw], 'manual entry');
  });

  // File Dropzone & Picker
  const triggerFilePicker = () => {
    dom.hiddenFileInput.value = '';
    dom.hiddenFileInput.click();
  };
  dom.excelDropzone.addEventListener('click', triggerFilePicker);
  dom.excelDropzone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      triggerFilePicker();
    }
  });
  dom.btnEmptyUpload.addEventListener('click', triggerFilePicker);

  dom.hiddenFileInput.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handleFileObject(file);
  });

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

  // Smart Paste
  dom.btnParsePaste.addEventListener('click', async () => {
    const raw = dom.quickPasteInput.value;
    if (!raw.trim()) {
      showToast('Paste rows from Excel or Google Sheets first.', 'error');
      return;
    }
    const parsed = RosterUtils.parseTextToAccounts(raw);
    await upsertAccountsBatch(parsed.accounts, 'clipboard');
    if (parsed.accounts.length > 0) dom.quickPasteInput.value = '';
  });

  dom.quickPasteInput.addEventListener('paste', async (e) => {
    const pasted = e.clipboardData && e.clipboardData.getData('text/plain');
    if (pasted && (pasted.includes('\t') || pasted.includes('\n'))) {
      const parsed = RosterUtils.parseTextToAccounts(pasted);
      if (parsed.accounts.length >= 1 && (pasted.includes('\t') || parsed.accounts.length > 1)) {
        e.preventDefault();
        dom.quickPasteInput.value = '';
        await upsertAccountsBatch(parsed.accounts, 'spreadsheet paste');
      }
    }
  });

  // Sample Accounts, Template & Export
  const loadSample = () => upsertAccountsBatch(SAMPLE_ACCOUNTS, 'sample roster');
  dom.btnLoadDemo.addEventListener('click', loadSample);
  dom.btnEmptySample.addEventListener('click', loadSample);

  dom.btnDownloadTemplate.addEventListener('click', () => {
    downloadBrowserCsv(RosterUtils.accountsToCsv(SAMPLE_ACCOUNTS), 'ulink-roster-template.csv');
  });

  dom.btnExportRoster.addEventListener('click', () => {
    if (state.roster.length === 0) {
      showToast('No accounts in roster to export.', 'error');
      return;
    }
    downloadBrowserCsv(RosterUtils.accountsToCsv(state.roster), 'ulink-roster-export.csv');
  });

  // Search, Filters, Bulk toggles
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

  dom.checkboxSelectAll.addEventListener('change', async () => {
    const user = await ensureSignedIn();
    if (!user) return;
    const checked = dom.checkboxSelectAll.checked;
    const batch = writeBatch(db);
    for (const acct of getFilteredRoster()) {
      batch.update(doc(db, 'rosterAccounts', acct.id), {
        active: checked,
        updatedAt: serverTimestamp()
      });
    }
    await batch.commit().catch((err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.UPDATE, 'rosterAccounts');
      }
    });
  });

  dom.btnRevealAllCodes.addEventListener('click', () => {
    state.showAllCodes = !state.showAllCodes;
    dom.btnRevealAllCodes.textContent = state.showAllCodes ? 'Hide Codes' : 'Show Codes';
    renderRosterTable();
  });

  dom.btnClearRoster.addEventListener('click', async () => {
    if (state.roster.length === 0 || !auth.currentUser) return;
    if (!window.confirm(`Remove all ${state.roster.length} accounts from your saved roster?`)) return;
    for (const id of [...state.tabOrder]) closeTab(id);
    const batch = writeBatch(db);
    for (const acct of state.roster) {
      batch.delete(doc(db, 'rosterAccounts', acct.id));
    }
    await batch.commit().catch((err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.DELETE, 'rosterAccounts');
      }
    });
    showToast('Cleared saved roster.');
  });

  // Inline cell edits (committed on change/blur)
  dom.rosterTbody.addEventListener('change', async (e) => {
    const tr = e.target.closest('tr[data-id]');
    if (!tr) return;
    const id = tr.dataset.id;

    if (e.target.classList.contains('row-active-checkbox')) {
      await updateAccountFields(id, { active: e.target.checked });
      return;
    }

    const field = e.target.dataset.field;
    if (!field) return;
    const val = field === 'calendar' ? RosterUtils.normalizeCalendarUrl(e.target.value) : e.target.value;
    await updateAccountFields(id, { [field]: val });

    if (field === 'calendar') {
      const acct = getAccountById(id);
      const tab = state.tabs.get(id);
      if (acct && tab && tab.calMounted) {
        acct.calendar = val;
        createCalendlySlotContent(acct, tab);
        updateActivePaneToolbar();
      }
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
      launchSelectedTabs(id);
    } else if (e.target.closest('.btn-clear-cookies')) {
      const user = await ensureSignedIn();
      if (!user) return;
      const idToken = await user.getIdToken();
      await fetch(`/api/ulinc/${encodeURIComponent(id)}/clear-session`, {
        method: 'POST',
        credentials: 'same-origin',
        headers: { Authorization: `Bearer ${idToken}` }
      }).catch(() => {});
      if (state.tabs.has(id)) {
        await startTabSession(id, true);
      }
      showToast(`Reset Ulinc session for ${acct.name}`, 'success');
    } else if (e.target.closest('.btn-delete-row')) {
      await deleteAccountDoc(id);
    }
  });

  // Left 2/3 Ulinc Toolbar Controls
  dom.btnUlincBack.addEventListener('click', () => {
    const tab = state.tabs.get(state.activeTabId);
    if (tab && tab.ulincFrame && tab.ulincFrame.contentWindow) {
      try {
        tab.ulincFrame.contentWindow.history.back();
      } catch (_) {}
    }
  });

  dom.btnUlincForward.addEventListener('click', () => {
    const tab = state.tabs.get(state.activeTabId);
    if (tab && tab.ulincFrame && tab.ulincFrame.contentWindow) {
      try {
        tab.ulincFrame.contentWindow.history.forward();
      } catch (_) {}
    }
  });

  dom.btnUlincReload.addEventListener('click', () => {
    const tab = state.tabs.get(state.activeTabId);
    if (tab && tab.ulincFrame && tab.ulincFrame.contentWindow) {
      try {
        tab.ulincFrame.contentWindow.location.reload();
        return;
      } catch (_) {}
    }
    if (state.activeTabId) startTabSession(state.activeTabId, false);
  });

  dom.btnReloginActive.addEventListener('click', () => {
    if (state.activeTabId) startTabSession(state.activeTabId, true);
  });
  dom.btnResetActiveSession.addEventListener('click', () => {
    if (state.activeTabId) startTabSession(state.activeTabId, true);
  });
  dom.btnEditActiveCreds.addEventListener('click', () => {
    if (state.activeTabId) state.revealedRows.add(state.activeTabId);
    setViewMode('roster');
  });

  dom.btnInsertCalSnippet.addEventListener('click', () => {
    const snippets = (state.settings && state.settings.snippets) || DEFAULT_SNIPPETS;
    const calSnip = snippets.find((s) => s.shortcut === '/cal') || snippets[0];
    if (calSnip) insertOrCopySnippet(calSnip);
  });

  // Right 1/3 Calendly Toolbar Controls
  dom.btnCopyCalendly.addEventListener('click', copyActiveCalendlyLink);
  dom.btnOpenCalendlyExt.addEventListener('click', () => {
    const acct = getAccountById(state.activeTabId);
    const tab = state.tabs.get(state.activeTabId);
    const url = getEffectiveCalendlyUrl(acct, tab);
    if (!url) {
      showToast('No Calendly link configured for this account.', 'error');
      return;
    }
    window.open(url, '_blank', 'noopener,noreferrer');
  });

  dom.btnResetRatio.addEventListener('click', () => {
    state.settings.splitRatio = DEFAULT_SPLIT_RATIO;
    state.settings.calendlyCollapsed = false;
    applySplitSettings();
    scheduleSaveSettings();
    showToast('Reset split to 2/3 Ulinc + 1/3 Calendly');
  });

  dom.btnCollapseCalendly.addEventListener('click', () => toggleCalendlyCollapsed(true));
  dom.calendlyCollapsedRail.addEventListener('click', () => toggleCalendlyCollapsed(false));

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
    sendSnippetsToTabFrame(acct, tab);
    showToast(name || email ? `Pre-filled Calendly for ${name || email}` : 'Reloaded clean Calendly form', 'success');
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
    sendSnippetsToTabFrame(acct, tab);
  });

  // Quick Switcher Modal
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

  // Snippets Modal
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

  dom.btnAddSnippet.addEventListener('click', async () => {
    const user = await ensureSignedIn();
    if (!user) return;
    state.settings.snippets.push({
      id: RosterUtils.generateId(),
      shortcut: '/new',
      label: 'Custom Snippet',
      body: 'Hi {prospect_first_name}, book a time on my calendar here: {calendly}'
    });
    scheduleSaveSettings();
    broadcastSnippetsToOpenFrames();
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
      scheduleSaveSettings();
      broadcastSnippetsToOpenFrames();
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
      scheduleSaveSettings();
      broadcastSnippetsToOpenFrames();
      renderSnippetsModal();
    }
  });

  // Keyboard Shortcuts
  window.addEventListener('keydown', (e) => {
    const mod = isMac ? e.metaKey : e.ctrlKey;
    if (mod && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      if (dom.paletteModal.hidden) openPalette();
      else closePalette();
      return;
    }
    if (mod && e.key.toLowerCase() === 'b' && state.viewMode === 'workspace') {
      e.preventDefault();
      toggleCalendlyCollapsed();
      return;
    }
    if (mod && e.shiftKey && e.key.toLowerCase() === 'c' && state.viewMode === 'workspace') {
      e.preventDefault();
      copyActiveCalendlyLink();
      return;
    }
    if (e.ctrlKey && e.key === 'Tab' && state.tabOrder.length > 1) {
      e.preventDefault();
      const curIdx = state.tabOrder.indexOf(state.activeTabId);
      const nextIdx = (curIdx + (e.shiftKey ? -1 : 1) + state.tabOrder.length) % state.tabOrder.length;
      setViewMode('workspace');
      selectTab(state.tabOrder[nextIdx]);
      return;
    }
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
      if (!dom.addUserModal.hidden) dom.addUserModal.hidden = true;
    }
  });
}

// =========================================================================
// Initialize Auth Lifecycle & UI
// =========================================================================

applySplitSettings();
initSplitResizer();
bindEvents();
renderRosterTable();
renderTabStrip();

onAuthStateChanged(auth, async (user) => {
  state.user = user || null;
  if (user) {
    dom.btnGoogleSignin.hidden = true;
    dom.authUserPill.hidden = false;
    dom.authUserEmail.textContent = user.email || user.displayName || 'Signed in';
    await syncBackendProxyTicket(user);
    attachAuthenticatedListeners(user);
  } else {
    cleanupSubscriptions();
    state.proxyReady = false;
    state.roster = [];
    dom.btnGoogleSignin.hidden = false;
    dom.authUserPill.hidden = true;
    dom.authUserEmail.textContent = '';
    renderRosterTable();
    renderTabStrip();
  }
});
