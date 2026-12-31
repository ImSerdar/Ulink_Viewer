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
  getDoc,
  query,
  where,
  onSnapshot,
  setDoc,
  updateDoc,
  deleteDoc,
  writeBatch,
  serverTimestamp
} from './firebase-client';

const ADMIN_EMAIL = 'serdaralkan95@gmail.com';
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
  isAdmin: false,
  isApproved: false,
  proxyReady: false,

  unsubOwnedRoster: null,
  unsubSharedRoster: null,
  unsubOwnedQueue: null,
  unsubSharedQueue: null,
  unsubPrefs: null,
  unsubTeam: null,

  ownedMap: new Map(),
  sharedMap: new Map(),
  roster: [],
  ownedQueueMap: new Map(),
  sharedQueueMap: new Map(),
  queueItems: [],
  queueStatusFilter: 'pending',
  autoPollInterval: null,
  teamMembers: [],

  settings: {
    splitRatio: DEFAULT_SPLIT_RATIO,
    calendlyCollapsed: false,
    staggerMs: 3200,
    snippets: [...DEFAULT_SNIPPETS]
  },

  viewMode: 'roster',
  scopeFilter: 'ALL', // 'ALL' | 'TEAM' | 'PERSONAL'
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
  loginGate: document.getElementById('login-gate'),
  loginLoadingState: document.getElementById('login-loading-state'),
  loginSigninState: document.getElementById('login-signin-state'),
  loginRestrictedState: document.getElementById('login-restricted-state'),
  btnLoginGoogle: document.getElementById('btn-login-google'),
  loginPopupFallback: document.getElementById('login-popup-fallback'),
  loginPopupFallbackText: document.getElementById('login-popup-fallback-text'),
  loginOpenStandalone: document.getElementById('login-open-standalone'),
  restrictedEmailLabel: document.getElementById('restricted-email-label'),
  btnRecheckAccess: document.getElementById('btn-recheck-access'),
  btnRestrictedSignout: document.getElementById('btn-restricted-signout'),

  appShell: document.getElementById('app-shell'),
  btnToggleRoster: document.getElementById('btn-toggle-roster'),
  rosterCountPill: document.getElementById('roster-count-pill'),
  tabStrip: document.getElementById('account-tab-strip'),
  tabEmptyHint: document.getElementById('tab-empty-hint'),
  queueProgressPill: document.getElementById('queue-progress-pill'),
  queueProgressText: document.getElementById('queue-progress-text'),
  kbdJumpHint: document.getElementById('kbd-jump-hint'),
  btnOpenPalette: document.getElementById('btn-open-palette'),
  btnOpenSnippets: document.getElementById('btn-open-snippets'),
  btnOpenTeam: document.getElementById('btn-open-team'),
  teamCountPill: document.getElementById('team-count-pill'),

  authUserPill: document.getElementById('auth-user-pill'),
  authRoleTag: document.getElementById('auth-role-tag'),
  authUserEmail: document.getElementById('auth-user-email'),
  btnGoogleSignout: document.getElementById('btn-google-signout'),

  rosterLayer: document.getElementById('roster-layer'),
  importVisibilitySelect: document.getElementById('import-visibility-select'),
  btnDownloadTemplate: document.getElementById('btn-download-template'),
  btnAddRow: document.getElementById('btn-add-row'),
  btnLaunchTabs: document.getElementById('btn-launch-tabs'),
  launchBtnLabel: document.getElementById('launch-btn-label'),

  excelDropzone: document.getElementById('excel-dropzone'),
  hiddenFileInput: document.getElementById('hidden-file-input'),
  quickPasteInput: document.getElementById('quick-paste-input'),
  btnParsePaste: document.getElementById('btn-parse-paste'),
  btnLoadDemo: document.getElementById('btn-load-demo'),

  scopeFilterGroup: document.getElementById('scope-filter-group'),
  countScopeAll: document.getElementById('count-scope-all'),
  countScopeTeam: document.getElementById('count-scope-team'),
  countScopePersonal: document.getElementById('count-scope-personal'),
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
  btnUlincInbox: document.getElementById('btn-ulinc-inbox'),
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
  btnReloadCalendly: document.getElementById('btn-reload-calendly'),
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
  newUserShared: document.getElementById('new-user-shared'),

  teamModal: document.getElementById('team-modal'),
  btnCloseTeam: document.getElementById('btn-close-team'),
  teamAddForm: document.getElementById('team-add-form'),
  teamEmailInput: document.getElementById('team-email-input'),
  teamLabelInput: document.getElementById('team-label-input'),
  teamMemberList: document.getElementById('team-member-list'),

  snippetsModal: document.getElementById('snippets-modal'),
  btnCloseSnippets: document.getElementById('btn-close-snippets'),
  btnAddSnippet: document.getElementById('btn-add-snippet'),
  snippetList: document.getElementById('snippet-list'),

  btnToggleQueue: document.getElementById('btn-toggle-queue'),
  queueCountPill: document.getElementById('queue-count-pill'),
  queueLayer: document.getElementById('queue-layer'),
  chkAutoPoll5m: document.getElementById('chk-auto-poll-5m'),
  btnPollWebhooks: document.getElementById('btn-poll-webhooks'),
  pollBtnLabel: document.getElementById('poll-btn-label'),
  queueStatusFilterGroup: document.getElementById('queue-status-filter'),
  qcountPending: document.getElementById('qcount-pending'),
  qcountSent: document.getElementById('qcount-sent'),
  qcountDismissed: document.getElementById('qcount-dismissed'),
  approvalQueueList: document.getElementById('approval-queue-list'),

  webhooksModal: document.getElementById('webhooks-modal'),
  btnCloseWebhooks: document.getElementById('btn-close-webhooks'),
  btnCancelWebhooks: document.getElementById('btn-cancel-webhooks'),
  webhooksForm: document.getElementById('webhooks-form'),
  webhooksAccountName: document.getElementById('webhooks-account-name'),
  webhooksAccountId: document.getElementById('webhooks-account-id'),
  whNewMessage: document.getElementById('wh-new-message'),
  whConversation: document.getElementById('wh-conversation'),
  whCustomMessage: document.getElementById('wh-custom-message'),
  btnAddLinkedProfile: document.getElementById('btn-add-linked-profile'),
  whLinkedProfilesList: document.getElementById('wh-linked-profiles-list'),
  btnToggleWhBulk: document.getElementById('btn-toggle-wh-bulk'),
  whBulkPasteBox: document.getElementById('wh-bulk-paste-box'),
  whBulkPasteInput: document.getElementById('wh-bulk-paste-input'),
  btnCancelWhBulk: document.getElementById('btn-cancel-wh-bulk'),
  btnApplyWhBulk: document.getElementById('btn-apply-wh-bulk'),

  toastStack: document.getElementById('toast-stack')
};

if (isMac) {
  dom.kbdJumpHint.textContent = '⌘K';
}

const standaloneHref = (() => {
  const u = new URL(window.location.href);
  if (u.hostname === '127.0.0.1') u.hostname = 'localhost';
  return u.toString();
})();
dom.loginOpenStandalone.href = standaloneHref;
if (window.self !== window.top) {
  dom.loginPopupFallback.hidden = false;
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

const ulincLinkedProfilesCache = new Map(); // parentAccountId -> [{ accountId, name, entryUrl }]

function parseTabRef(tabId) {
  const s = String(tabId || '');
  const idx = s.indexOf('::lp::');
  if (idx === -1) return { accountId: s, profileId: '' };
  return { accountId: s.slice(0, idx), profileId: s.slice(idx + 6) };
}

function getLaunchTabIdsForAccount(acct) {
  if (!acct) return [];
  const linked = Array.isArray(acct.linkedProfiles) ? acct.linkedProfiles : [];
  if (linked.length > 0) {
    return linked.map((lp) => `${acct.id}::lp::${lp.id}`);
  }
  return [acct.id];
}

function getAccountById(id) {
  const ref = parseTabRef(id);
  const parent = state.roster.find((a) => a.id === ref.accountId) || null;
  if (!parent) return null;
  if (!ref.profileId) return parent;
  const lp = Array.isArray(parent.linkedProfiles)
    ? parent.linkedProfiles.find((p) => p.id === ref.profileId)
    : null;
  if (!lp) return parent;
  return {
    ...parent,
    id: `${parent.id}::lp::${lp.id}`,
    parentAccountId: parent.id,
    profileId: lp.id,
    name: lp.name || parent.name,
    calendar: lp.calendar || parent.calendar || '',
    isLinkedProfileTab: true
  };
}

function shouldImportAsShared() {
  return dom.importVisibilitySelect.value !== 'personal';
}

function sanitizeAccountPayload(raw, ownerId) {
  const email = String(raw.email || '').trim().slice(0, 320);
  if (!EMAIL_REGEX.test(email)) {
    return { valid: false, reason: `Invalid email address: "${email || '(empty)'}"` };
  }

  let name = String(raw.name || '').trim().slice(0, 160);
  if (!name) {
    name =
      email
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
  const isShared = Boolean(raw.isShared);
  const cleanUrl = (u) => {
    const s = String(u || '').trim().slice(0, 2048);
    return /^https?:\/\/.+/i.test(s) ? s : '';
  };

  let linkedProfilesJson = '[]';
  if (typeof raw.linkedProfilesJson === 'string' && raw.linkedProfilesJson.trim()) {
    try {
      const parsed = JSON.parse(raw.linkedProfilesJson);
      if (Array.isArray(parsed)) {
        const cleaned = parsed
          .filter((p) => p && typeof p === 'object')
          .map((p, idx) => ({
            id: String(p.id || `lp_${Date.now()}_${idx}`).slice(0, 80),
            name: String(p.name || '').trim().slice(0, 120),
            calendar: cleanUrl(RosterUtils.normalizeCalendarUrl(String(p.calendar || '').trim())),
            webhookNewMessage: cleanUrl(p.webhookNewMessage),
            webhookConversation: cleanUrl(p.webhookConversation),
            webhookCustomMessage: cleanUrl(p.webhookCustomMessage)
          }))
          .filter(
            (p) =>
              p.name || p.calendar || p.webhookNewMessage || p.webhookConversation || p.webhookCustomMessage
          );
        const serialized = JSON.stringify(cleaned);
        linkedProfilesJson = serialized.length <= 24000 ? serialized : '[]';
      }
    } catch (_) {
      linkedProfilesJson = '[]';
    }
  }

  return {
    valid: true,
    docData: {
      ownerId,
      isShared,
      name,
      email,
      code,
      calendar,
      tag,
      active,
      webhookNewMessage: cleanUrl(raw.webhookNewMessage),
      webhookConversation: cleanUrl(raw.webhookConversation),
      webhookCustomMessage: cleanUrl(raw.webhookCustomMessage),
      linkedProfilesJson
    }
  };
}

// =========================================================================
// Login Gate, Allowlist Verification & Proxy Session
// =========================================================================

function setLoginGateScreen(screenName) {
  if (screenName === 'authenticated') {
    dom.loginGate.hidden = true;
    dom.appShell.hidden = false;
    return;
  }

  dom.appShell.hidden = true;
  dom.loginGate.hidden = false;
  dom.loginLoadingState.hidden = screenName !== 'loading';
  dom.loginSigninState.hidden = screenName !== 'signin';
  dom.loginRestrictedState.hidden = screenName !== 'restricted';
}

async function checkUserAllowlistApproval(user) {
  if (!user || !user.email || !user.emailVerified) {
    return { approved: false, isAdmin: false };
  }
  const emailLower = user.email.trim().toLowerCase();
  if (emailLower === ADMIN_EMAIL) {
    return { approved: true, isAdmin: true };
  }

  try {
    const memberSnap = await getDoc(doc(db, 'allowedMembers', emailLower));
    return { approved: memberSnap.exists(), isAdmin: false };
  } catch (err) {
    if (String(err && err.message).includes('Missing or insufficient permissions')) {
      handleFirestoreError(err, OperationType.GET, `allowedMembers/${emailLower}`);
    }
    return { approved: false, isAdmin: false };
  }
}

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

async function handleGoogleLoginClick() {
  try {
    await signInWithGooglePopup();
    dom.loginPopupFallback.hidden = window.self === window.top;
  } catch (err) {
    const code = String((err && err.code) || '');
    if (
      code === 'auth/popup-blocked' ||
      code === 'auth/popup-closed-by-user' ||
      code === 'auth/cancelled-popup-request' ||
      code === 'auth/unauthorized-domain'
    ) {
      dom.loginPopupFallback.hidden = false;
      if (code === 'auth/unauthorized-domain') {
        dom.loginPopupFallbackText.textContent =
          'Sign-in domain authorization is finishing propagation (~60s). Open in a full browser tab or try again shortly:';
      }
    }
    if (code && code !== 'auth/popup-closed-by-user') {
      showToast(`Sign-in error: ${code}`, 'error');
    }
  }
}

function cleanupSubscriptions() {
  if (state.unsubOwnedRoster) {
    state.unsubOwnedRoster();
    state.unsubOwnedRoster = null;
  }
  if (state.unsubSharedRoster) {
    state.unsubSharedRoster();
    state.unsubSharedRoster = null;
  }
  if (state.unsubOwnedQueue) {
    state.unsubOwnedQueue();
    state.unsubOwnedQueue = null;
  }
  if (state.unsubSharedQueue) {
    state.unsubSharedQueue();
    state.unsubSharedQueue = null;
  }
  if (state.unsubPrefs) {
    state.unsubPrefs();
    state.unsubPrefs = null;
  }
  if (state.unsubTeam) {
    state.unsubTeam();
    state.unsubTeam = null;
  }
  state.ownedMap.clear();
  state.sharedMap.clear();
  state.ownedQueueMap.clear();
  state.sharedQueueMap.clear();
}

function rebuildMergedQueue() {
  const merged = new Map();
  for (const [id, item] of state.sharedQueueMap.entries()) merged.set(id, item);
  for (const [id, item] of state.ownedQueueMap.entries()) merged.set(id, item);
  const items = Array.from(merged.values());
  items.sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
  state.queueItems = items;
  renderApprovalQueue();
}

function rebuildMergedRoster() {
  const merged = new Map();
  for (const [id, item] of state.sharedMap.entries()) {
    merged.set(id, item);
  }
  for (const [id, item] of state.ownedMap.entries()) {
    merged.set(id, item);
  }
  const items = Array.from(merged.values());
  items.sort((a, b) => a.createdAtMs - b.createdAtMs || a.name.localeCompare(b.name));
  state.roster = items;

  if (state.viewMode === 'roster') {
    renderRosterTable();
  } else {
    updateRosterCounters();
  }
  renderTabStrip();
}

function parseLinkedProfiles(rawJson) {
  if (!rawJson || typeof rawJson !== 'string') return [];
  try {
    const parsed = JSON.parse(rawJson);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter((p) => p && typeof p === 'object')
      .map((p, idx) => ({
        id: String(p.id || `lp_${Date.now()}_${idx}`).slice(0, 80),
        name: String(p.name || '').trim().slice(0, 120),
        calendar: String(p.calendar || '').trim().slice(0, 2048),
        webhookNewMessage: String(p.webhookNewMessage || '').trim().slice(0, 2048),
        webhookConversation: String(p.webhookConversation || '').trim().slice(0, 2048),
        webhookCustomMessage: String(p.webhookCustomMessage || '').trim().slice(0, 2048)
      }));
  } catch (_) {
    return [];
  }
}

function getAccountWebhookCount(acct) {
  const primary = acct && acct.webhookNewMessage ? 1 : 0;
  const linked = Array.isArray(acct && acct.linkedProfiles)
    ? acct.linkedProfiles.filter((p) => p.webhookNewMessage).length
    : 0;
  return primary + linked;
}

function mapRosterDocSnap(docSnap) {
  const d = docSnap.data();
  const linkedProfilesJson = typeof d.linkedProfilesJson === 'string' ? d.linkedProfilesJson : '[]';
  return {
    id: docSnap.id,
    ownerId: d.ownerId || '',
    isShared: Boolean(d.isShared),
    name: d.name || '',
    email: d.email || '',
    code: d.code || '',
    calendar: d.calendar || '',
    tag: d.tag || '',
    active: d.active !== false,
    webhookNewMessage: d.webhookNewMessage || '',
    webhookConversation: d.webhookConversation || '',
    webhookCustomMessage: d.webhookCustomMessage || '',
    linkedProfilesJson,
    linkedProfiles: parseLinkedProfiles(linkedProfilesJson),
    createdAtMs: d.createdAt && typeof d.createdAt.toMillis === 'function' ? d.createdAt.toMillis() : 0
  };
}

function attachAuthenticatedListeners(user, isAdmin) {
  cleanupSubscriptions();

  // 1. Owned accounts query (includes personal private + any team accounts created by this user)
  const ownedQ = query(collection(db, 'rosterAccounts'), where('ownerId', '==', user.uid));
  state.unsubOwnedRoster = onSnapshot(
    ownedQ,
    (snapshot) => {
      state.ownedMap.clear();
      snapshot.forEach((docSnap) => {
        state.ownedMap.set(docSnap.id, mapRosterDocSnap(docSnap));
      });
      rebuildMergedRoster();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.LIST, 'rosterAccounts');
      }
    }
  );

  // 2. Team shared accounts query (shared across all approved team members)
  const sharedQ = query(collection(db, 'rosterAccounts'), where('isShared', '==', true));
  state.unsubSharedRoster = onSnapshot(
    sharedQ,
    (snapshot) => {
      state.sharedMap.clear();
      snapshot.forEach((docSnap) => {
        state.sharedMap.set(docSnap.id, mapRosterDocSnap(docSnap));
      });
      rebuildMergedRoster();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.LIST, 'rosterAccounts');
      }
    }
  );

  // 2b. Approval Queue listeners (owned + team shared)
  const ownedQueueQ = query(collection(db, 'approvalQueue'), where('ownerId', '==', user.uid));
  state.unsubOwnedQueue = onSnapshot(
    ownedQueueQ,
    (snapshot) => {
      state.ownedQueueMap.clear();
      snapshot.forEach((docSnap) => {
        state.ownedQueueMap.set(docSnap.id, { id: docSnap.id, ...docSnap.data() });
      });
      rebuildMergedQueue();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.LIST, 'approvalQueue');
      }
    }
  );

  const sharedQueueQ = query(collection(db, 'approvalQueue'), where('isShared', '==', true));
  state.unsubSharedQueue = onSnapshot(
    sharedQueueQ,
    (snapshot) => {
      state.sharedQueueMap.clear();
      snapshot.forEach((docSnap) => {
        state.sharedQueueMap.set(docSnap.id, { id: docSnap.id, ...docSnap.data() });
      });
      rebuildMergedQueue();
    },
    (err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.LIST, 'approvalQueue');
      }
    }
  );

  // 3. Per-user workspace preferences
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
        } catch (_) {}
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

  // 4. Admin-only listener for approved team allowlist
  if (isAdmin) {
    state.unsubTeam = onSnapshot(
      collection(db, 'allowedMembers'),
      (snapshot) => {
        const list = [];
        snapshot.forEach((docSnap) => {
          const d = docSnap.data();
          list.push({
            email: d.email || docSnap.id,
            label: d.label || ''
          });
        });
        list.sort((a, b) => a.email.localeCompare(b.email));
        state.teamMembers = list;
        // +1 includes the permanent workspace admin
        dom.teamCountPill.textContent = String(list.length + 1);
        if (!dom.teamModal.hidden) renderTeamModal();
      },
      (err) => {
        if (String(err && err.message).includes('Missing or insufficient permissions')) {
          handleFirestoreError(err, OperationType.LIST, 'allowedMembers');
        }
      }
    );
  }
}

let prefsSaveTimer = null;
function scheduleSaveSettings() {
  if (!state.user || !state.isApproved) return;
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
// Firestore Roster & Team Allowlist Mutations
// =========================================================================

async function upsertAccountsBatch(incomingAccounts, sourceLabel, explicitIsShared) {
  if (!Array.isArray(incomingAccounts) || incomingAccounts.length === 0) {
    showToast(`No valid user rows found in ${sourceLabel}. Expected Name, Email, Code, Calendar.`, 'error');
    return;
  }

  const user = auth.currentUser;
  if (!user || !state.isApproved) return;

  const targetShared = typeof explicitIsShared === 'boolean' ? explicitIsShared : shouldImportAsShared();

  // Match duplicates within the same scope (or owned by user)
  const existingByEmail = new Map();
  for (const acct of state.roster) {
    if (acct.isShared === targetShared) {
      existingByEmail.set(acct.email.trim().toLowerCase(), acct);
    }
  }

  const batch = writeBatch(db);
  let added = 0;
  let updated = 0;
  let skippedInvalid = 0;

  for (const raw of incomingAccounts) {
    const emailKey = String(raw.email || '').trim().toLowerCase();
    const existing = emailKey ? existingByEmail.get(emailKey) : null;

    if (existing) {
      const mergedLinked = Array.isArray(raw.linkedProfiles) && raw.linkedProfiles.length > 0
        ? RosterUtils.mergeLinkedProfiles(existing.linkedProfiles || [], raw.linkedProfiles)
        : existing.linkedProfiles || [];
      const mergedRaw = {
        name: raw.name || existing.name,
        email: raw.email || existing.email,
        code: raw.code !== '' ? raw.code : existing.code,
        calendar: raw.calendar !== '' ? raw.calendar : existing.calendar,
        tag: raw.tag || existing.tag || '',
        active: true,
        isShared: existing.isShared,
        webhookNewMessage: raw.webhookNewMessage || existing.webhookNewMessage || '',
        webhookConversation: raw.webhookConversation || existing.webhookConversation || '',
        webhookCustomMessage: raw.webhookCustomMessage || existing.webhookCustomMessage || '',
        linkedProfilesJson: JSON.stringify(mergedLinked)
      };
      const check = sanitizeAccountPayload(mergedRaw, existing.ownerId);
      if (!check.valid) {
        skippedInvalid++;
        continue;
      }
      batch.update(doc(db, 'rosterAccounts', existing.id), {
        ...check.docData,
        updatedAt: serverTimestamp()
      });
      updated++;
    } else {
      const linkedJson =
        Array.isArray(raw.linkedProfiles) && raw.linkedProfiles.length > 0
          ? JSON.stringify(raw.linkedProfiles)
          : raw.linkedProfilesJson || '[]';
      const check = sanitizeAccountPayload(
        { ...raw, isShared: targetShared, linkedProfilesJson: linkedJson },
        user.uid
      );
      if (!check.valid) {
        skippedInvalid++;
        continue;
      }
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
    const scopeLabel = targetShared ? 'Team Shared' : 'My Personal';
    const parts = [];
    if (added > 0) parts.push(`${added} added`);
    if (updated > 0) parts.push(`${updated} updated`);
    showToast(`Saved to ${scopeLabel} (${parts.join(', ')})`, 'success');
  } catch (err) {
    if (String(err && err.message).includes('Missing or insufficient permissions')) {
      handleFirestoreError(err, OperationType.WRITE, 'rosterAccounts');
    } else {
      showToast(`Failed saving accounts: ${err.message}`, 'error');
    }
  }
}

async function updateAccountFields(accountId, partialUpdates) {
  const user = auth.currentUser;
  if (!user || !state.isApproved) return;
  const current = getAccountById(accountId);
  if (!current) return;

  const candidate = { ...current, ...partialUpdates };
  // Preserve immutable ownerId from existing document
  const check = sanitizeAccountPayload(candidate, current.ownerId);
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
  const user = auth.currentUser;
  if (!user || !state.isApproved) return;
  const acct = getAccountById(accountId);
  if (!acct) return;

  const canDelete = acct.ownerId === user.uid || (state.isAdmin && acct.isShared);
  if (!canDelete) {
    showToast('Only the creator or workspace admin can delete a shared team account.', 'error');
    return;
  }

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
// Roster View & Scope Filtering (Both Team Shared + Personal Private)
// =========================================================================

function setViewMode(mode) {
  state.viewMode = mode;
  dom.rosterLayer.classList.toggle('is-hidden', mode !== 'roster');
  dom.queueLayer.classList.toggle('is-hidden', mode !== 'queue');
  dom.btnToggleRoster.classList.toggle('is-active', mode === 'roster');
  dom.btnToggleQueue.classList.toggle('is-active', mode === 'queue');

  if (mode === 'roster') {
    renderRosterTable();
  } else if (mode === 'queue') {
    renderApprovalQueue();
  }
}

function isPersonalAccount(acct) {
  return !acct.isShared && state.user && acct.ownerId === state.user.uid;
}

function getScopeFilteredRoster() {
  return state.roster.filter((acct) => {
    if (state.scopeFilter === 'TEAM') return acct.isShared === true;
    if (state.scopeFilter === 'PERSONAL') return isPersonalAccount(acct);
    return true;
  });
}

function getFilteredRoster() {
  const q = state.rosterSearch.trim().toLowerCase();
  return getScopeFilteredRoster().filter((acct) => {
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
    new Set(getScopeFilteredRoster().map((a) => String(a.tag || '').trim()).filter(Boolean))
  ).sort();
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
  const totalAll = state.roster.length;
  const totalTeam = state.roster.filter((a) => a.isShared).length;
  const totalPersonal = state.roster.filter((a) => isPersonalAccount(a)).length;

  dom.countScopeAll.textContent = String(totalAll);
  dom.countScopeTeam.textContent = String(totalTeam);
  dom.countScopePersonal.textContent = String(totalPersonal);
  dom.rosterCountPill.textContent = String(totalAll);

  const scopeList = getScopeFilteredRoster();
  const selectedInScope = scopeList.filter((a) => a.active !== false).length;

  dom.launchBtnLabel.textContent =
    state.tabOrder.length > 0
      ? `Launch / Sync Tabs (${selectedInScope})`
      : `Launch Workspace Tabs (${selectedInScope})`;
  dom.btnLaunchTabs.disabled = selectedInScope === 0;
  dom.rosterSummaryText.textContent = `${totalTeam} Team Shared · ${totalPersonal} My Personal (${selectedInScope} selected in current view)`;

  const filtered = getFilteredRoster();
  const allChecked = filtered.length > 0 && filtered.every((a) => a.active !== false);
  dom.checkboxSelectAll.checked = allChecked;
  dom.checkboxSelectAll.indeterminate = !allChecked && filtered.some((a) => a.active !== false);

  if (scopeList.length === 0) {
    dom.rosterTable.style.display = 'none';
    dom.emptyRosterState.style.display = 'block';
    dom.emptyStateHeading.textContent =
      state.scopeFilter === 'PERSONAL'
        ? 'No private accounts in My Personal yet'
        : state.scopeFilter === 'TEAM'
          ? 'No accounts in Team Shared yet'
          : 'No user accounts loaded yet';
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
  const myUid = state.user ? state.user.uid : '';

  dom.rosterTbody.innerHTML = filtered
    .map((acct) => {
      const isRevealed = state.showAllCodes || state.revealedRows.has(acct.id);
      const inactiveClass = acct.active === false ? 'is-inactive' : '';
      const canToggleVisibility = acct.ownerId === myUid || (state.isAdmin && acct.isShared);
      const canDelete = acct.ownerId === myUid || (state.isAdmin && acct.isShared);

      const visButton = acct.isShared
        ? `<button type="button" class="visibility-pill is-team btn-toggle-visibility" ${canToggleVisibility ? '' : 'disabled'} title="${canToggleVisibility ? 'Shared with approved team — click to make Private' : 'Shared with approved team'}">Team</button>`
        : `<button type="button" class="visibility-pill is-private btn-toggle-visibility" ${canToggleVisibility ? '' : 'disabled'} title="Visible only to you — click to share with Team">Private</button>`;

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
          <td>
            ${visButton}
          </td>
          <td class="row-status-cell">
            ${getTabBadgeMarkup(acct.id)}
          </td>
          <td style="text-align: right; white-space: nowrap;">
            <button
              type="button"
              class="icon-action-btn btn-config-webhooks ${getAccountWebhookCount(acct) > 0 ? 'has-webhooks' : ''}"
              title="${
                getAccountWebhookCount(acct) > 0
                  ? `${getAccountWebhookCount(acct)} Ulinc webhook profile${getAccountWebhookCount(acct) === 1 ? '' : 's'} configured — click to edit`
                  : 'Configure Ulinc Webhooks for AI Queue'
              }"
            >
              ⚡${getAccountWebhookCount(acct) > 1 ? `<span style="font-size:10px;font-weight:700;margin-left:2px;">${getAccountWebhookCount(acct)}</span>` : ''}
            </button>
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
            ${
              canDelete
                ? `<button type="button" class="icon-action-btn danger btn-delete-row" title="Remove user from roster">✕</button>`
                : ''
            }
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
// Admin Team Allowlist Modal
// =========================================================================

function renderTeamModal() {
  const adminRow = `
    <div class="team-member-item">
      <div>
        <span class="team-member-email">${escapeHtml(ADMIN_EMAIL)}</span>
        <span class="team-member-note">Workspace Owner</span>
      </div>
      <span class="auth-role-tag">Admin</span>
    </div>
  `;

  const memberRows = state.teamMembers
    .map(
      (m) => `
      <div class="team-member-item" data-member-email="${escapeHtml(m.email)}">
        <div>
          <span class="team-member-email">${escapeHtml(m.email)}</span>
          ${m.label ? `<span class="team-member-note">${escapeHtml(m.label)}</span>` : ''}
        </div>
        <button type="button" class="btn btn-sm btn-ghost btn-revoke-member" style="color: var(--status-error);">
          Revoke
        </button>
      </div>
    `
    )
    .join('');

  dom.teamMemberList.innerHTML = adminRow + memberRows;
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
  } catch (_) {}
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
  // Allow full Calendly booking functionality while blocking both top-window redirects and external popup tabs
  iframe.setAttribute(
    'sandbox',
    'allow-scripts allow-same-origin allow-forms allow-modals'
  );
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

async function resolveLinkedProfileEntryUrl(parentAccountId, profileName, idToken, fallbackEntryUrl) {
  let profiles = ulincLinkedProfilesCache.get(parentAccountId);
  if (!profiles) {
    try {
      const res = await fetch(`/api/ulinc/${encodeURIComponent(parentAccountId)}/linked-profiles`, {
        headers: { Authorization: `Bearer ${idToken}` },
        credentials: 'same-origin'
      });
      if (res.ok) {
        const data = await res.json();
        if (data.ok && Array.isArray(data.profiles)) {
          profiles = data.profiles;
          ulincLinkedProfilesCache.set(parentAccountId, profiles);
        }
      }
    } catch (_) {}
  }

  if (!Array.isArray(profiles) || profiles.length === 0) {
    return fallbackEntryUrl;
  }

  const target = String(profileName || '').trim().toLowerCase();
  const targetParts = target.split(/\s+/).filter(Boolean);
  const targetFirst = targetParts[0] || '';
  const targetLast = targetParts.length > 1 ? targetParts[targetParts.length - 1] : '';

  const matched =
    profiles.find((p) => String(p.name || '').trim().toLowerCase() === target) ||
    profiles.find((p) => {
      const pn = String(p.name || '').toLowerCase();
      return targetLast && targetLast.length >= 3 && pn.includes(targetLast);
    }) ||
    profiles.find((p) => {
      const pn = String(p.name || '').toLowerCase();
      const pf = pn.split(/\s+/)[0] || '';
      return targetFirst.length >= 3 && pf.length >= 3 && (pf.startsWith(targetFirst.slice(0, 4)) || targetFirst.startsWith(pf.slice(0, 4)));
    });

  return matched && matched.entryUrl ? matched.entryUrl : fallbackEntryUrl;
}

async function startTabSession(accountId, forceReset = false) {
  const acct = getAccountById(accountId);
  const tab = state.tabs.get(accountId);
  if (!acct || !tab || (tab.started && !forceReset)) return;

  const user = auth.currentUser;
  if (!user || !state.isApproved) return;
  if (!state.proxyReady) {
    await syncBackendProxyTicket(user);
  }

  const { accountId: parentAccountId } = parseTabRef(accountId);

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
    if (forceReset) {
      ulincLinkedProfilesCache.delete(parentAccountId);
    }
    const res = await fetch(`/api/ulinc/${encodeURIComponent(parentAccountId)}/autologin`, {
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
      let targetEntryUrl = data.entryUrl;
      if (acct.isLinkedProfileTab) {
        targetEntryUrl = await resolveLinkedProfileEntryUrl(
          parentAccountId,
          acct.name,
          idToken,
          data.entryUrl
        );
      }
      tab.inboxEntryUrl = targetEntryUrl || data.inboxEntryUrl || data.entryUrl || '';
      mountProxiedUlincFrame(acct, tab, targetEntryUrl);
      finishQueueInFlight(accountId, Boolean(data.cached || acct.isLinkedProfileTab));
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
  if (!auth.currentUser || !state.isApproved) return;

  const toLaunch = focusAccountId
    ? state.roster.filter((a) => a.id === focusAccountId)
    : getScopeFilteredRoster().filter((a) => a.active !== false);

  if (toLaunch.length === 0) {
    showToast('Select at least one user account in the current view to launch.', 'error');
    return;
  }

  const expandedTabIds = [];
  for (const acct of toLaunch) {
    for (const tabId of getLaunchTabIdsForAccount(acct)) {
      expandedTabIds.push(tabId);
    }
  }

  const newlyQueued = [];
  for (const tabId of expandedTabIds) {
    const existed = state.tabs.has(tabId);
    const tab = ensureTabMounted(tabId);
    if (!existed || !tab.started) {
      newlyQueued.push(tabId);
    }
  }

  setViewMode('workspace');

  const targetFocus =
    (focusAccountId && state.tabs.has(focusAccountId) ? focusAccountId : '') ||
    (state.activeTabId && state.tabs.has(state.activeTabId) ? state.activeTabId : expandedTabIds[0]);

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
      const scopeTag = acct.isShared ? 'Team' : 'Private';
      return `
        <div class="palette-item ${highlighted}" data-acct-id="${escapeHtml(acct.id)}">
          <div class="palette-item-main">
            <strong>${escapeHtml(acct.name)}</strong>
            <span class="palette-item-email">${escapeHtml(acct.email)}</span>
          </div>
          <div style="display: flex; align-items: center; gap: 6px;">
            <span class="kbd-hint">${scopeTag}</span>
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

async function evaluateCurrentAuthUser(user) {
  state.user = user || null;
  if (!user) {
    cleanupSubscriptions();
    for (const id of [...state.tabOrder]) closeTab(id);
    state.isAdmin = false;
    state.isApproved = false;
    state.proxyReady = false;
    state.roster = [];
    setLoginGateScreen('signin');
    return;
  }

  setLoginGateScreen('loading');
  const { approved, isAdmin } = await checkUserAllowlistApproval(user);
  state.isAdmin = isAdmin;
  state.isApproved = approved;

  if (!approved) {
    cleanupSubscriptions();
    await syncBackendProxyTicket(null);
    dom.restrictedEmailLabel.textContent = user.email || 'your Google account';
    setLoginGateScreen('restricted');
    return;
  }

  dom.authUserEmail.textContent = user.email || user.displayName || 'Signed in';
  dom.authRoleTag.hidden = !isAdmin;
  dom.btnOpenTeam.hidden = !isAdmin;

  await syncBackendProxyTicket(user);
  attachAuthenticatedListeners(user, isAdmin);
  setLoginGateScreen('authenticated');
}

// =========================================================================
// Event Wiring
// =========================================================================

function bindEvents() {
  window.addEventListener('message', (e) => {
    if (e.origin !== window.location.origin || !e.data) return;
    if (e.data.type === 'ulink:nav' && e.data.accountId) {
      const tab = state.tabs.get(e.data.accountId);
      if (!tab) return;
      if (e.data.upstreamUrl) tab.currentUrl = e.data.upstreamUrl;
      if (state.activeTabId === e.data.accountId) {
        dom.activeUlincUrl.textContent = tab.currentUrl;
      }

      if (e.data.inboxHref) {
        tab.inboxEntryUrl = e.data.inboxHref;
        if (!tab.autoRedirectedToInbox && !e.data.isLoginPage && tab.ulincFrame) {
          tab.autoRedirectedToInbox = true;
          try {
            const currentPath = new URL(tab.ulincFrame.contentWindow.location.href).pathname +
              new URL(tab.ulincFrame.contentWindow.location.href).search;
            const targetUrl = new URL(e.data.inboxHref, window.location.origin);
            const targetPath = targetUrl.pathname + targetUrl.search;
            if (currentPath !== targetPath) {
              tab.ulincFrame.src = e.data.inboxHref;
            }
          } catch (_) {
            tab.ulincFrame.src = e.data.inboxHref;
          }
        }
      }
    }
  });

  // Login Gate Controls
  dom.btnLoginGoogle.addEventListener('click', handleGoogleLoginClick);

  dom.btnRecheckAccess.addEventListener('click', async () => {
    if (auth.currentUser) {
      await auth.currentUser.getIdToken(true).catch(() => {});
      await evaluateCurrentAuthUser(auth.currentUser);
      if (!state.isApproved) {
        showToast('Still waiting on admin approval for this email.', 'error');
      }
    }
  });

  const performSignOut = async () => {
    for (const id of [...state.tabOrder]) closeTab(id);
    await syncBackendProxyTicket(null);
    await signOut(auth);
  };
  dom.btnRestrictedSignout.addEventListener('click', performSignOut);
  dom.btnGoogleSignout.addEventListener('click', performSignOut);

  // Scope Switcher (All / Team Shared / My Personal)
  dom.scopeFilterGroup.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-scope]');
    if (!btn) return;
    state.scopeFilter = btn.dataset.scope;
    dom.scopeFilterGroup.querySelectorAll('.scope-seg-btn').forEach((el) => {
      el.classList.toggle('is-active', el === btn);
    });
    // Sync default import destination naturally with active tab
    if (state.scopeFilter === 'PERSONAL') {
      dom.importVisibilitySelect.value = 'personal';
    } else if (state.scopeFilter === 'TEAM') {
      dom.importVisibilitySelect.value = 'team';
    }
    renderRosterTable();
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
    dom.newUserShared.checked = shouldImportAsShared();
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
    const isShared = dom.newUserShared.checked;
    const raw = {
      name: dom.newUserName.value,
      email: dom.newUserEmail.value,
      code: dom.newUserCode.value,
      calendar: dom.newUserCalendar.value,
      tag: dom.newUserTag.value,
      active: true
    };
    closeAddModal();
    await upsertAccountsBatch([raw], 'manual entry', isShared);
  });

  // Admin Team Access Modal
  dom.btnOpenTeam.addEventListener('click', () => {
    renderTeamModal();
    dom.teamModal.hidden = false;
    setTimeout(() => dom.teamEmailInput.focus(), 10);
  });
  dom.btnCloseTeam.addEventListener('click', () => {
    dom.teamModal.hidden = true;
  });
  dom.teamModal.addEventListener('click', (e) => {
    if (e.target === dom.teamModal) dom.teamModal.hidden = true;
  });

  dom.teamAddForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!state.isAdmin || !auth.currentUser) return;
    const emailLower = dom.teamEmailInput.value.trim().toLowerCase();
    const label = dom.teamLabelInput.value.trim().slice(0, 120);

    if (!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(emailLower)) {
      showToast('Enter a valid Google email address.', 'error');
      return;
    }
    if (emailLower === ADMIN_EMAIL) {
      showToast('Your admin email already has permanent access.');
      return;
    }

    try {
      await setDoc(doc(db, 'allowedMembers', emailLower), {
        email: emailLower,
        label,
        addedByUid: auth.currentUser.uid,
        createdAt: serverTimestamp()
      });
      dom.teamEmailInput.value = '';
      dom.teamLabelInput.value = '';
      showToast(`Approved ${emailLower} for workspace access!`, 'success');
    } catch (err) {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.CREATE, `allowedMembers/${emailLower}`);
      } else {
        showToast(`Could not add member: ${err.message}`, 'error');
      }
    }
  });

  dom.teamMemberList.addEventListener('click', async (e) => {
    const btn = e.target.closest('.btn-revoke-member');
    if (!btn || !state.isAdmin) return;
    const row = btn.closest('[data-member-email]');
    if (!row) return;
    const emailLower = row.dataset.memberEmail;
    try {
      await deleteDoc(doc(db, 'allowedMembers', emailLower));
      showToast(`Revoked access for ${emailLower}.`);
    } catch (err) {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.DELETE, `allowedMembers/${emailLower}`);
      }
    }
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
    const visible = getFilteredRoster();
    if (visible.length === 0) {
      showToast('No accounts in current view to export.', 'error');
      return;
    }
    downloadBrowserCsv(RosterUtils.accountsToCsv(visible), 'ulink-roster-export.csv');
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
    if (!auth.currentUser || !state.isApproved) return;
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
    const user = auth.currentUser;
    if (!user || !state.isApproved) return;
    const deletable = getFilteredRoster().filter(
      (a) => a.ownerId === user.uid || (state.isAdmin && a.isShared)
    );
    if (deletable.length === 0) {
      showToast('No deletable accounts in current view.', 'error');
      return;
    }
    if (!window.confirm(`Remove ${deletable.length} account(s) from this roster view?`)) return;
    for (const acct of deletable) closeTab(acct.id);
    const batch = writeBatch(db);
    for (const acct of deletable) {
      batch.delete(doc(db, 'rosterAccounts', acct.id));
    }
    await batch.commit().catch((err) => {
      if (String(err && err.message).includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.DELETE, 'rosterAccounts');
      }
    });
    showToast(`Removed ${deletable.length} account(s).`);
  });

  // Inline cell edits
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

    if (e.target.closest('.btn-toggle-visibility')) {
      const nextShared = !acct.isShared;
      await updateAccountFields(id, { isShared: nextShared });
      showToast(
        nextShared
          ? `Shared ${acct.name} with Team Roster`
          : `Moved ${acct.name} to My Personal Roster`,
        'success'
      );
    } else if (e.target.closest('.btn-toggle-row-code')) {
      if (state.revealedRows.has(id)) state.revealedRows.delete(id);
      else state.revealedRows.add(id);
      renderRosterTable();
    } else if (e.target.closest('.btn-config-webhooks')) {
      openWebhooksModal(acct);
    } else if (e.target.closest('.btn-open-single')) {
      launchSelectedTabs(id);
    } else if (e.target.closest('.btn-clear-cookies')) {
      const user = auth.currentUser;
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

  dom.btnUlincInbox.addEventListener('click', () => {
    const id = state.activeTabId;
    const tab = state.tabs.get(id);
    if (!tab) return;
    if (tab.inboxEntryUrl && tab.ulincFrame) {
      if (tab.loadingOverlay) {
        tab.loadingOverlay.hidden = false;
        tab.loadingLabel.textContent = 'Opening Ulinc Inbox…';
      }
      tab.ulincFrame.src = tab.inboxEntryUrl;
    } else if (tab.ulincFrame && tab.ulincFrame.contentWindow) {
      tab.ulincFrame.contentWindow.postMessage({ type: 'ulink:go-inbox' }, window.location.origin);
    } else if (id) {
      startTabSession(id, false);
    }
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
  dom.btnReloadCalendly.addEventListener('click', () => {
    const id = state.activeTabId;
    const acct = getAccountById(id);
    const tab = state.tabs.get(id);
    if (!acct || !tab) return;
    createCalendlySlotContent(acct, tab);
    updateActivePaneToolbar();
    showToast(`Reset ${acct.name}'s Calendly to booking page`);
  });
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

  dom.btnAddSnippet.addEventListener('click', () => {
    if (!auth.currentUser || !state.isApproved) return;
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

  // Keyboard Shortcuts (active only when authenticated inside app-shell)
  window.addEventListener('keydown', (e) => {
    if (!state.isApproved) return;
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
      if (!dom.teamModal.hidden) dom.teamModal.hidden = true;
      if (!dom.webhooksModal.hidden) dom.webhooksModal.hidden = true;
    }
  });
}

// =========================================================================
// AI Approval Queue & Per-Client Ulinc Webhooks
// =========================================================================

const RECEIVER_TIMEZONES = [
  { id: 'America/New_York', label: 'Eastern (ET — New York)' },
  { id: 'America/Toronto', label: 'Eastern (ET — Toronto)' },
  { id: 'America/Chicago', label: 'Central (CT — Chicago)' },
  { id: 'America/Denver', label: 'Mountain (MT — Denver)' },
  { id: 'America/Phoenix', label: 'Arizona (MST — Phoenix)' },
  { id: 'America/Los_Angeles', label: 'Pacific (PT — Los Angeles)' },
  { id: 'America/Vancouver', label: 'Pacific (PT — Vancouver)' },
  { id: 'Europe/London', label: 'UK (GMT/BST — London)' },
  { id: 'Europe/Berlin', label: 'Central Europe (CET — Berlin)' },
  { id: 'Australia/Sydney', label: 'Australia (AEST — Sydney)' }
];

function renderLinkedProfilesEditor(profiles) {
  if (!dom.whLinkedProfilesList) return;
  if (!Array.isArray(profiles) || profiles.length === 0) {
    dom.whLinkedProfilesList.innerHTML =
      '<div class="wh-linked-empty">No linked profiles yet. Click <strong>+ Add Profile</strong> if this Ulinc login has multiple LinkedIn accounts.</div>';
    return;
  }

  dom.whLinkedProfilesList.innerHTML = profiles
    .map(
      (p, idx) => `
      <div class="wh-linked-profile-card" data-lp-id="${escapeHtml(p.id || `lp_${Date.now()}_${idx}`)}">
        <div class="wh-linked-card-top">
          <strong style="font-size: 12px;">Profile #${idx + 1}</strong>
          <button type="button" class="btn btn-sm btn-ghost btn-remove-linked-profile">Remove</button>
        </div>
        <div class="wh-linked-grid">
          <input
            type="text"
            class="lp-name"
            maxlength="120"
            placeholder="LinkedIn profile name (e.g. Andersan Luong)"
            value="${escapeHtml(p.name || '')}"
          />
          <input
            type="url"
            class="lp-calendar mono"
            maxlength="2048"
            placeholder="Calendly URL (optional, defaults to row's link)"
            value="${escapeHtml(p.calendar || '')}"
          />
          <input
            type="url"
            class="lp-wh-new mono span-2"
            maxlength="2048"
            placeholder="1. New Message Webhook URL (Retrieve Poll)"
            value="${escapeHtml(p.webhookNewMessage || '')}"
          />
          <input
            type="url"
            class="lp-wh-conv mono span-2"
            maxlength="2048"
            placeholder="2. Complete Conversation Webhook URL (optional)"
            value="${escapeHtml(p.webhookConversation || '')}"
          />
          <input
            type="url"
            class="lp-wh-custom mono span-2"
            maxlength="2048"
            placeholder="3. Custom Message Webhook URL (sends approved replies)"
            value="${escapeHtml(p.webhookCustomMessage || '')}"
          />
        </div>
      </div>
    `
    )
    .join('');
}

function readLinkedProfilesFromEditor() {
  if (!dom.whLinkedProfilesList) return [];
  const cards = Array.from(dom.whLinkedProfilesList.querySelectorAll('.wh-linked-profile-card'));
  const result = [];
  for (const card of cards) {
    const id = String(card.dataset.lpId || `lp_${Date.now()}_${result.length}`).slice(0, 80);
    const name = String(card.querySelector('.lp-name')?.value || '').trim().slice(0, 120);
    const calendar = String(card.querySelector('.lp-calendar')?.value || '').trim().slice(0, 2048);
    const webhookNewMessage = String(card.querySelector('.lp-wh-new')?.value || '').trim().slice(0, 2048);
    const webhookConversation = String(card.querySelector('.lp-wh-conv')?.value || '').trim().slice(0, 2048);
    const webhookCustomMessage = String(card.querySelector('.lp-wh-custom')?.value || '').trim().slice(0, 2048);
    // Skip completely empty rows
    if (!name && !calendar && !webhookNewMessage && !webhookConversation && !webhookCustomMessage) {
      continue;
    }
    result.push({
      id,
      name: name || `Profile ${result.length + 1}`,
      calendar,
      webhookNewMessage,
      webhookConversation,
      webhookCustomMessage
    });
  }
  return result;
}

function openWebhooksModal(acct) {
  dom.webhooksAccountId.value = acct.id;
  dom.webhooksAccountName.textContent = acct.name || acct.email;
  dom.whNewMessage.value = acct.webhookNewMessage || '';
  dom.whConversation.value = acct.webhookConversation || '';
  dom.whCustomMessage.value = acct.webhookCustomMessage || '';
  renderLinkedProfilesEditor(acct.linkedProfiles || []);
  dom.webhooksModal.hidden = false;
  setTimeout(() => dom.whNewMessage.focus(), 10);
}

function renderApprovalQueue() {
  const pendingCount = state.queueItems.filter((i) => i.status === 'pending').length;
  const sentCount = state.queueItems.filter((i) => i.status === 'sent').length;
  const dismissedCount = state.queueItems.filter((i) => i.status === 'dismissed').length;

  dom.queueCountPill.textContent = String(pendingCount);
  dom.qcountPending.textContent = String(pendingCount);
  dom.qcountSent.textContent = String(sentCount);
  dom.qcountDismissed.textContent = String(dismissedCount);

  const visible = state.queueItems.filter((i) => i.status === state.queueStatusFilter);

  if (visible.length === 0) {
    const configuredCount = state.roster.reduce((sum, a) => sum + getAccountWebhookCount(a), 0);
    dom.approvalQueueList.innerHTML = `
      <div class="empty-roster-state" style="padding: 36px 20px;">
        <h3>No ${escapeHtml(state.queueStatusFilter)} AI drafts right now</h3>
        <p>
          ${
            configuredCount > 0
              ? `${configuredCount} client profile${configuredCount === 1 ? '' : 's'} connected via Ulinc Webhooks. Click <strong>Check New Messages</strong> above to pull new replies and draft 2 live Calendly timeslots.`
              : 'Go to <strong>Roster</strong> and click the <strong>⚡</strong> button on any client row to paste their Ulinc Webhook URLs, then click <strong>Check New Messages</strong>.'
          }
        </p>
      </div>
    `;
    return;
  }

  dom.approvalQueueList.innerHTML = visible
    .map((item) => {
      let slots = [];
      try {
        slots = JSON.parse(item.slotsJson || '[]');
      } catch (_) {}

      const intentLabel = String(item.intent || 'other').replace(/_/g, ' ');
      const intentClass = `intent-${escapeHtml(item.intent || 'other')}`;
      const tzValue = item.receiverTimezone || 'America/New_York';
      const tzOptions = RECEIVER_TIMEZONES.map(
        (tz) =>
          `<option value="${escapeHtml(tz.id)}" ${tz.id === tzValue ? 'selected' : ''}>${escapeHtml(tz.label)}</option>`
      ).join('');
      const hasCustomTz = !RECEIVER_TIMEZONES.some((tz) => tz.id === tzValue);
      const extraTzOption = hasCustomTz
        ? `<option value="${escapeHtml(tzValue)}" selected>${escapeHtml(tzValue)}</option>`
        : '';

      const detectedEmail =
        item.prospectEmail ||
        (String(`${item.latestMessage || ''} ${item.conversationText || ''}`).match(
          /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/
        ) || [''])[0];
      const slotSelectOptions =
        slots.length > 0
          ? slots
              .map(
                (s) =>
                  `<option value="${escapeHtml(s.startTime)}">${escapeHtml(s.label)}</option>`
              )
              .join('')
          : '<option value="">No slots — click Refresh 2 Times</option>';
      const showBookByDefault = item.status === 'pending' && item.intent === 'ready_to_book';

      const slotsMarkup =
        slots.length > 0
          ? slots.map((s) => `<span class="slot-chip">📅 ${escapeHtml(s.label)}</span>`).join('')
          : '<span style="font-size: 11.5px; color: var(--text-muted);">No live Calendly slots fetched yet</span>';

      return `
        <article class="queue-card" data-qitem-id="${escapeHtml(item.id)}">
          <div class="queue-card-header">
            <div class="queue-card-meta">
              <strong style="font-size: 13.5px;">${escapeHtml(item.prospectName)}</strong>
              <span style="font-size: 12px; color: var(--text-muted);">via <strong>${escapeHtml(item.accountName)}</strong></span>
              ${item.prospectLocation ? `<span class="kbd-hint">${escapeHtml(item.prospectLocation)}</span>` : ''}
              <span class="intent-badge ${intentClass}">${escapeHtml(intentLabel)}</span>
            </div>
            <div style="display: flex; align-items: center; gap: 6px;">
              <label style="font-size: 11.5px; color: var(--text-muted);">Receiver TZ:</label>
              <select class="queue-tz-select" aria-label="Receiver timezone">
                ${extraTzOption}${tzOptions}
              </select>
              <button type="button" class="btn btn-sm btn-refresh-slots" title="Re-fetch 2 live Calendly timeslots in this receiver timezone">
                Refresh 2 Times
              </button>
            </div>
          </div>

          ${item.summary ? `<div style="font-size: 12px; color: var(--text-secondary);">AI Summary: ${escapeHtml(item.summary)}</div>` : ''}

          <div class="queue-prospect-msg">${escapeHtml(item.latestMessage)}</div>

          <div class="queue-slots-row">
            <span style="font-weight: 600; color: var(--text-secondary);">Live Calendly Slots:</span>
            ${slotsMarkup}
          </div>

          ${
            item.status === 'pending'
              ? `
          <div class="queue-book-panel" ${showBookByDefault ? '' : 'hidden'}>
            <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
              <strong style="font-size:12px;">Book on Calendly</strong>
              <span style="font-size:11.5px;color:var(--text-muted);">Booked in Receiver TZ: <strong>${escapeHtml(tzValue)}</strong></span>
            </div>
            <div class="queue-book-grid">
              <input type="text" class="book-name-input" placeholder="Full name" value="${escapeHtml(item.prospectName || '')}" aria-label="Invitee name" />
              <input type="email" class="book-email-input" placeholder="Prospect email" value="${escapeHtml(detectedEmail)}" aria-label="Invitee email" />
              <select class="book-slot-select" aria-label="Calendly timeslot">${slotSelectOptions}</select>
            </div>
            <div class="queue-book-footer">
              <span style="font-size:11px;color:var(--text-muted);">Uses the Receiver TZ dropdown above so the invite matches their local time.</span>
              <button type="button" class="btn btn-sm btn-primary btn-confirm-book-calendly" ${slots.length === 0 ? 'disabled' : ''}>
                Confirm &amp; Book on Calendly
              </button>
            </div>
          </div>`
              : ''
          }

          <textarea class="queue-draft-textarea" ${item.status === 'sent' ? 'readonly' : ''}>${escapeHtml(item.draftMessage)}</textarea>

          <div class="queue-card-actions">
            <div style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
              ${
                item.status === 'pending'
                  ? `<button type="button" class="btn btn-sm btn-primary btn-approve-send">Approve &amp; Send via Ulinc</button>
                     <button type="button" class="btn btn-sm btn-toggle-book-panel">${showBookByDefault ? 'Hide Booking' : 'Book on Calendly'}</button>`
                  : item.status === 'sent'
                    ? `<span class="row-status-badge badge-ready">Sent by ${escapeHtml(item.approvedByEmail || 'team')}</span>`
                    : `<span class="row-status-badge badge-idle">Dismissed</span>`
              }
              <button type="button" class="btn btn-sm btn-open-queue-tab">Open Tab &amp; Calendly</button>
            </div>
            <div style="display: flex; align-items: center; gap: 6px;">
              ${
                item.status === 'pending'
                  ? `<button type="button" class="btn btn-sm btn-ghost btn-dismiss-queue">Dismiss</button>`
                  : `<button type="button" class="btn btn-sm btn-ghost btn-restore-queue">Move to Pending</button>`
              }
            </div>
          </div>
        </article>
      `;
    })
    .join('');
}

async function pollUlincWebhooks(silent = false) {
  const user = auth.currentUser;
  if (!user || !state.isApproved) return;

  dom.btnPollWebhooks.disabled = true;
  dom.pollBtnLabel.textContent = 'Checking…';

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 50000);

  try {
    const idToken = await user.getIdToken();
    const res = await fetch('/api/automation/poll', {
      method: 'POST',
      credentials: 'same-origin',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${idToken}`
      },
      body: '{}',
      signal: controller.signal
    });
    const data = await res.json();
    if (!res.ok) {
      if (!silent) showToast(data.error || 'Could not poll Ulinc webhooks.', 'error');
      return;
    }

    if (data.polledAccounts === 0) {
      if (!silent) showToast(data.message || 'Add a Ulinc New Message webhook URL on a Roster row first.');
    } else if (data.newItems > 0) {
      const moreMsg =
        data.remainingPending > 0
          ? ` (${data.remainingPending} more queued — click Check again to load the next batch.)`
          : '';
      showToast(
        `Drafted ${data.newItems} new AI repl${data.newItems === 1 ? 'y' : 'ies'} for approval!${moreMsg}`,
        'success'
      );
    } else if (!silent) {
      showToast(`Checked ${data.polledAccounts} client webhook${data.polledAccounts === 1 ? '' : 's'} — no new messages.`);
    }

    if (Array.isArray(data.errors) && data.errors.length > 0 && !silent) {
      showToast(data.errors[0], 'error');
    }
  } catch (err) {
    if (!silent) {
      const msg =
        err.name === 'AbortError'
          ? 'Checking messages timed out after 50s. Please try again.'
          : `Webhook poll failed: ${err.message}`;
      showToast(msg, 'error');
    }
  } finally {
    clearTimeout(timeoutId);
    dom.btnPollWebhooks.disabled = false;
    dom.pollBtnLabel.textContent = 'Check New Messages';
  }
}

function bindAutomationEvents() {
  dom.btnToggleQueue.addEventListener('click', () => {
    if (state.viewMode === 'queue' && state.tabOrder.length > 0) {
      setViewMode('workspace');
    } else {
      setViewMode('queue');
    }
  });

  dom.btnPollWebhooks.addEventListener('click', () => pollUlincWebhooks(false));

  dom.chkAutoPoll5m.addEventListener('change', () => {
    clearInterval(state.autoPollInterval);
    state.autoPollInterval = null;
    if (dom.chkAutoPoll5m.checked) {
      state.autoPollInterval = setInterval(() => pollUlincWebhooks(true), 5 * 60 * 1000);
      showToast('Auto-checking webhooks every 5 minutes while this tab stays open.');
    }
  });

  dom.queueStatusFilterGroup.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-qstatus]');
    if (!btn) return;
    state.queueStatusFilter = btn.dataset.qstatus;
    dom.queueStatusFilterGroup.querySelectorAll('.scope-seg-btn').forEach((el) => {
      el.classList.toggle('is-active', el === btn);
    });
    renderApprovalQueue();
  });

  // Webhooks Modal
  const closeWebhooksModal = () => {
    dom.webhooksModal.hidden = true;
    if (dom.whBulkPasteBox) dom.whBulkPasteBox.hidden = true;
  };
  dom.btnCloseWebhooks.addEventListener('click', closeWebhooksModal);
  dom.btnCancelWebhooks.addEventListener('click', closeWebhooksModal);
  dom.webhooksModal.addEventListener('click', (e) => {
    if (e.target === dom.webhooksModal) closeWebhooksModal();
  });

  if (dom.btnToggleWhBulk && dom.whBulkPasteBox) {
    dom.btnToggleWhBulk.addEventListener('click', () => {
      const nextHidden = !dom.whBulkPasteBox.hidden;
      dom.whBulkPasteBox.hidden = nextHidden;
      if (!nextHidden && dom.whBulkPasteInput) dom.whBulkPasteInput.focus();
    });
  }

  if (dom.btnCancelWhBulk && dom.whBulkPasteBox) {
    dom.btnCancelWhBulk.addEventListener('click', () => {
      dom.whBulkPasteBox.hidden = true;
      if (dom.whBulkPasteInput) dom.whBulkPasteInput.value = '';
    });
  }

  if (dom.btnApplyWhBulk && dom.whBulkPasteInput) {
    dom.btnApplyWhBulk.addEventListener('click', () => {
      const rawText = dom.whBulkPasteInput.value.trim();
      if (!rawText) {
        showToast('Paste one or more CSV/Excel rows first.', 'error');
        return;
      }
      const parsed = RosterUtils.parseLinkedProfilesText(rawText);
      if (parsed.length === 0) {
        showToast('Could not find any valid linked profile rows.', 'error');
        return;
      }
      const current = readLinkedProfilesFromEditor();
      const merged = RosterUtils.mergeLinkedProfiles(current, parsed);
      renderLinkedProfilesEditor(merged);
      dom.whBulkPasteInput.value = '';
      if (dom.whBulkPasteBox) dom.whBulkPasteBox.hidden = true;
      showToast(`Imported ${parsed.length} linked profile${parsed.length === 1 ? '' : 's'} — click Save Webhooks to persist.`, 'success');
    });
  }

  if (dom.btnAddLinkedProfile) {
    dom.btnAddLinkedProfile.addEventListener('click', () => {
      const current = readLinkedProfilesFromEditor();
      current.push({
        id: `lp_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        name: '',
        calendar: '',
        webhookNewMessage: '',
        webhookConversation: '',
        webhookCustomMessage: ''
      });
      renderLinkedProfilesEditor(current);
      const inputs = dom.whLinkedProfilesList.querySelectorAll('.lp-name');
      if (inputs.length > 0) inputs[inputs.length - 1].focus();
    });
  }

  if (dom.whLinkedProfilesList) {
    dom.whLinkedProfilesList.addEventListener('click', (e) => {
      const removeBtn = e.target.closest('.btn-remove-linked-profile');
      if (!removeBtn) return;
      const card = removeBtn.closest('.wh-linked-profile-card');
      if (card) {
        const targetId = card.dataset.lpId;
        const remaining = readLinkedProfilesFromEditor().filter((p) => p.id !== targetId);
        renderLinkedProfilesEditor(remaining);
      }
    });
  }

  dom.webhooksForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const accountId = dom.webhooksAccountId.value;
    if (!accountId) return;
    const linkedProfiles = readLinkedProfilesFromEditor();
    const linkedProfilesJson = JSON.stringify(linkedProfiles);
    if (linkedProfilesJson.length > 24000) {
      showToast('Too many linked profiles saved on one login (max 24 KB). Split across rows if needed.', 'error');
      return;
    }
    await updateAccountFields(accountId, {
      webhookNewMessage: dom.whNewMessage.value.trim(),
      webhookConversation: dom.whConversation.value.trim(),
      webhookCustomMessage: dom.whCustomMessage.value.trim(),
      linkedProfilesJson
    });
    closeWebhooksModal();
    showToast(
      linkedProfiles.length > 0
        ? `Saved webhooks + ${linkedProfiles.length} linked profile${linkedProfiles.length === 1 ? '' : 's'}!`
        : 'Saved Ulinc webhook URLs!',
      'success'
    );
  });

  // Queue Card Actions (Approve & Send, Refresh 2 Times in Receiver TZ, Open Tab, Dismiss)
  dom.approvalQueueList.addEventListener('click', async (e) => {
    const card = e.target.closest('.queue-card[data-qitem-id]');
    if (!card) return;
    const itemId = card.dataset.qitemId;
    const item = state.queueItems.find((i) => i.id === itemId);
    if (!item) return;

    if (e.target.closest('.btn-refresh-slots')) {
      const btn = e.target.closest('.btn-refresh-slots');
      const tzSelect = card.querySelector('.queue-tz-select');
      const selectedTz = tzSelect ? tzSelect.value : item.receiverTimezone;
      btn.disabled = true;
      btn.textContent = 'Refreshing…';
      try {
        const idToken = await auth.currentUser.getIdToken();
        const res = await fetch(`/api/automation/queue/${encodeURIComponent(itemId)}/refresh`, {
          method: 'POST',
          credentials: 'same-origin',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${idToken}`
          },
          body: JSON.stringify({ receiverTimezone: selectedTz })
        });
        const data = await res.json();
        if (!res.ok) {
          showToast(data.error || 'Could not refresh slots.', 'error');
        } else if (data.calendlyError) {
          showToast(data.calendlyError, 'error');
        } else {
          showToast(`Updated 2 Calendly timeslots in ${data.receiverTimezone}!`, 'success');
        }
      } catch (err) {
        showToast(`Refresh failed: ${err.message}`, 'error');
      } finally {
        btn.disabled = false;
        btn.textContent = 'Refresh 2 Times';
      }
    } else if (e.target.closest('.btn-approve-send')) {
      const btn = e.target.closest('.btn-approve-send');
      const textarea = card.querySelector('.queue-draft-textarea');
      const finalMsg = textarea ? textarea.value.trim() : item.draftMessage;
      if (!finalMsg) {
        showToast('Reply message cannot be empty.', 'error');
        return;
      }
      btn.disabled = true;
      btn.textContent = 'Sending…';
      try {
        const idToken = await auth.currentUser.getIdToken();
        const res = await fetch(`/api/automation/queue/${encodeURIComponent(itemId)}/approve`, {
          method: 'POST',
          credentials: 'same-origin',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${idToken}`
          },
          body: JSON.stringify({ message: finalMsg })
        });
        const data = await res.json();
        if (!res.ok) {
          showToast(data.error || 'Could not send message via Ulinc webhook.', 'error');
          btn.disabled = false;
          btn.textContent = 'Approve & Send via Ulinc';
        } else {
          showToast(`Sent approved reply to ${item.prospectName}!`, 'success');
        }
      } catch (err) {
        showToast(`Send failed: ${err.message}`, 'error');
        btn.disabled = false;
        btn.textContent = 'Approve & Send via Ulinc';
      }
    } else if (e.target.closest('.btn-toggle-book-panel')) {
      const btn = e.target.closest('.btn-toggle-book-panel');
      const panel = card.querySelector('.queue-book-panel');
      if (panel) {
        const nextHidden = !panel.hidden;
        panel.hidden = nextHidden;
        btn.textContent = nextHidden ? 'Book on Calendly' : 'Hide Booking';
        if (!nextHidden) {
          const emailInput = panel.querySelector('.book-email-input');
          if (emailInput && !emailInput.value) emailInput.focus();
        }
      }
    } else if (e.target.closest('.btn-confirm-book-calendly')) {
      const btn = e.target.closest('.btn-confirm-book-calendly');
      const panel = card.querySelector('.queue-book-panel');
      const tzSelect = card.querySelector('.queue-tz-select');
      const nameInput = panel ? panel.querySelector('.book-name-input') : null;
      const emailInput = panel ? panel.querySelector('.book-email-input') : null;
      const slotSelect = panel ? panel.querySelector('.book-slot-select') : null;

      const inviteeName = String(nameInput ? nameInput.value : item.prospectName || '').trim();
      const inviteeEmail = String(emailInput ? emailInput.value : item.prospectEmail || '').trim();
      const startTime = String(slotSelect ? slotSelect.value : '').trim();
      const selectedTz = String(tzSelect ? tzSelect.value : item.receiverTimezone || 'America/New_York').trim();

      if (!inviteeEmail) {
        showToast('Enter the prospect email address first to book on Calendly.', 'error');
        if (emailInput) emailInput.focus();
        return;
      }
      if (!startTime) {
        showToast('Select a timeslot first (or click Refresh 2 Times).', 'error');
        return;
      }

      btn.disabled = true;
      btn.textContent = 'Booking…';
      try {
        const idToken = await auth.currentUser.getIdToken();
        const res = await fetch(`/api/automation/queue/${encodeURIComponent(itemId)}/book`, {
          method: 'POST',
          credentials: 'same-origin',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${idToken}`
          },
          body: JSON.stringify({
            name: inviteeName,
            email: inviteeEmail,
            startTime,
            receiverTimezone: selectedTz
          })
        });
        const data = await res.json();
        if (!res.ok) {
          showToast(data.error || 'Could not book on Calendly.', 'error');
          if (data.fallbackToPanel) {
            await launchSelectedTabs(item.accountId);
            const tab = state.tabs.get(item.accountId);
            const acct = getAccountById(item.accountId);
            if (tab && acct) {
              const linked =
                item.profileId && Array.isArray(acct.linkedProfiles)
                  ? acct.linkedProfiles.find((p) => p.id === item.profileId)
                  : null;
              const effectiveAcct = linked && linked.calendar ? { ...acct, calendar: linked.calendar } : acct;
              tab.prospect = { name: inviteeName, email: inviteeEmail };
              createCalendlySlotContent(effectiveAcct, tab);
              updateActivePaneToolbar();
            }
          }
        } else {
          showToast(`Booked ${data.bookedAtLabel} (${data.receiverTimezone}) for ${data.inviteeEmail}!`, 'success');
        }
      } catch (err) {
        showToast(`Booking failed: ${err.message}`, 'error');
      } finally {
        btn.disabled = false;
        btn.textContent = 'Confirm & Book on Calendly';
      }
    } else if (e.target.closest('.btn-open-queue-tab')) {
      await launchSelectedTabs(item.accountId);
      const tab = state.tabs.get(item.accountId);
      const acct = getAccountById(item.accountId);
      if (tab && acct) {
        const linked =
          item.profileId && Array.isArray(acct.linkedProfiles)
            ? acct.linkedProfiles.find((p) => p.id === item.profileId)
            : null;
        const effectiveAcct = linked && linked.calendar ? { ...acct, calendar: linked.calendar } : acct;
        if (item.prospectName || item.prospectEmail) {
          tab.prospect = { name: item.prospectName || '', email: item.prospectEmail || '' };
        }
        createCalendlySlotContent(effectiveAcct, tab);
        updateActivePaneToolbar();
      }
    } else if (e.target.closest('.btn-dismiss-queue')) {
      await updateDoc(doc(db, 'approvalQueue', itemId), {
        status: 'dismissed',
        updatedAt: Date.now()
      }).catch((err) => {
        if (String(err && err.message).includes('Missing or insufficient permissions')) {
          handleFirestoreError(err, OperationType.UPDATE, `approvalQueue/${itemId}`);
        }
      });
    } else if (e.target.closest('.btn-restore-queue')) {
      await updateDoc(doc(db, 'approvalQueue', itemId), {
        status: 'pending',
        updatedAt: Date.now()
      }).catch((err) => {
        if (String(err && err.message).includes('Missing or insufficient permissions')) {
          handleFirestoreError(err, OperationType.UPDATE, `approvalQueue/${itemId}`);
        }
      });
    }
  });
}

// =========================================================================
// Initialize Auth Lifecycle & UI
// =========================================================================

function syncThemeButtonIcon() {
  const isDark = document.documentElement.dataset.theme === 'dark';
  const moon = document.getElementById('theme-icon-moon');
  const sun = document.getElementById('theme-icon-sun');
  const btn = document.getElementById('btn-toggle-theme');
  if (moon) moon.hidden = isDark;
  if (sun) sun.hidden = !isDark;
  if (btn) btn.title = isDark ? 'Switch to Light Mode' : 'Switch to Dark Mode';
}

function initThemeToggle() {
  syncThemeButtonIcon();
  const btn = document.getElementById('btn-toggle-theme');
  if (!btn) return;
  btn.addEventListener('click', () => {
    const next = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
    document.documentElement.dataset.theme = next;
    try {
      localStorage.setItem('ulink-theme', next);
    } catch (_) {}
    syncThemeButtonIcon();
  });
}

applySplitSettings();
initSplitResizer();
initThemeToggle();
bindEvents();
bindAutomationEvents();
setLoginGateScreen('loading');

onAuthStateChanged(auth, async (user) => {
  await evaluateCurrentAuthUser(user);
});
