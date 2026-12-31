'use strict';

const crypto = require('crypto');
const path = require('path');
const express = require('express');
const admin = require('firebase-admin');
const { getFirestore } = require('firebase-admin/firestore');
const nodemailer = require('nodemailer');
const firebaseConfig = require('./firebase-applet-config.json');
const automation = require('./lib/automation-engine');
const ulincInboxReader = require('./lib/ulinc-inbox-reader');

const ULINC_ORIGIN = 'https://ulinc.co';
const ADMIN_EMAIL = 'serdaralkan95@gmail.com';
const APP_PUBLIC_URL = 'https://ulink-viewer-681174468990.us-east1.run.app';
const BROWSER_UA =
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36';
const PROXY_COOKIE_NAME = '__ulink_ticket';
const TICKET_TTL_MS = 12 * 60 * 60 * 1000; // 12 hours

async function sendNewDraftsNotificationEmail(createdItems) {
  if (!Array.isArray(createdItems) || createdItems.length === 0) return;
  const gmailUser = (process.env.GMAIL_USER || ADMIN_EMAIL).trim();
  const gmailAppPassword = (process.env.GMAIL_APP_PASSWORD || '').replace(/\s+/g, '');
  const notifyTo = (process.env.NOTIFY_EMAIL_TO || gmailUser).trim();

  if (!gmailUser || !gmailAppPassword || !notifyTo) {
    return;
  }

  try {
    const transporter = nodemailer.createTransport({
      service: 'gmail',
      auth: {
        user: gmailUser,
        pass: gmailAppPassword
      }
    });

    const count = createdItems.length;
    const subject =
      count === 1
        ? `Ulink AI Queue: New reply from ${createdItems[0].prospectName}`
        : `Ulink AI Queue: ${count} new replies ready to approve`;

    const textLines = [
      `${count} new AI-drafted repl${count === 1 ? 'y is' : 'ies are'} waiting for your approval in Ulink Viewer:`,
      '',
      ...createdItems.map((item, idx) => {
        const slotLine = item.slotsCount > 0 ? `${item.slotsCount} live Calendly slot(s)` : 'No Calendly slots';
        return `${idx + 1}. ${item.prospectName} (via ${item.accountName}) — [${item.intent}] ${slotLine}\n   Summary: ${item.summary || item.latestMessage.slice(0, 140)}`;
      }),
      '',
      `Open AI Queue: ${APP_PUBLIC_URL}`
    ];

    const info = await transporter.sendMail({
      from: `"Ulink Viewer" <${gmailUser}>`,
      to: notifyTo,
      subject,
      text: textLines.join('\n')
    });
    console.log(`[automation/email] Sent notification for ${count} new item(s) to ${notifyTo} (id=${info.messageId})`);
  } catch (err) {
    console.warn(`[automation/email] Failed to send notification email: ${err.message}`);
  }
}

const adminApp = admin.apps.length
  ? admin.app()
  : admin.initializeApp({ projectId: firebaseConfig.projectId });
const adminAuth = admin.auth(adminApp);
const adminDb = getFirestore(adminApp, firebaseConfig.firestoreDatabaseId);

const app = express();

// Hot caches backed by Firestore
const ticketCache = new Map(); // ticketHash -> { uid, email, expiresAt }
const memberApprovalCache = new Map(); // emailLower -> { approved, cachedAt }
const accountCache = new Map(); // accountId -> { account, cachedAt }
const sessionJarCache = new Map(); // accountId -> { jar, ownerId, authenticated, lastUrl, dirtyTimer }

function sha256Hex(input) {
  return crypto.createHash('sha256').update(String(input)).digest('hex');
}

function parseCookiesHeader(cookieHeader) {
  const out = {};
  if (!cookieHeader) return out;
  for (const part of String(cookieHeader).split(';')) {
    const eqIdx = part.indexOf('=');
    if (eqIdx <= 0) continue;
    const key = part.slice(0, eqIdx).trim();
    const val = part.slice(eqIdx + 1).trim();
    if (key) out[key] = val;
  }
  return out;
}

function mergeSetCookies(jar, setCookieHeaders) {
  let changed = false;
  if (!Array.isArray(setCookieHeaders)) return changed;

  for (const raw of setCookieHeaders) {
    if (!raw) continue;
    const segments = String(raw).split(';');
    const first = segments[0] || '';
    const eqIdx = first.indexOf('=');
    if (eqIdx <= 0) continue;

    const name = first.slice(0, eqIdx).trim();
    const value = first.slice(eqIdx + 1).trim();
    if (!name) continue;

    const attrs = segments.slice(1).join(';').toLowerCase();
    const isExpired =
      value === 'deleted' ||
      value === '' ||
      /max-age\s*=\s*0\b/.test(attrs) ||
      /max-age\s*=\s*-/.test(attrs) ||
      /expires\s*=\s*thu,\s*01[- ]jan[- ]1970/i.test(attrs);

    if (isExpired) {
      if (Object.prototype.hasOwnProperty.call(jar, name)) {
        delete jar[name];
        changed = true;
      }
    } else if (jar[name] !== value) {
      jar[name] = value;
      changed = true;
    }
  }
  return changed;
}

function serializeCookieJar(jar) {
  return Object.entries(jar || {})
    .filter(([k, v]) => k && v !== undefined && v !== null && v !== '')
    .map(([k, v]) => `${k}=${v}`)
    .join('; ');
}

function extractSetCookies(fetchRes) {
  if (fetchRes && fetchRes.headers && typeof fetchRes.headers.getSetCookie === 'function') {
    return fetchRes.headers.getSetCookie();
  }
  const single = fetchRes && fetchRes.headers ? fetchRes.headers.get('set-cookie') : null;
  return single ? [single] : [];
}

async function isEmailApprovedMember(email, emailVerified, bypassCache = false) {
  if (!email || !emailVerified) return false;
  const emailLower = String(email).trim().toLowerCase();
  if (emailLower === ADMIN_EMAIL) return true;

  const now = Date.now();
  const cached = memberApprovalCache.get(emailLower);
  if (!bypassCache && cached && now - cached.cachedAt < 15000) {
    return cached.approved;
  }

  try {
    const snap = await adminDb.collection('allowedMembers').doc(emailLower).get();
    const approved = snap.exists;
    memberApprovalCache.set(emailLower, { approved, cachedAt: now });
    return approved;
  } catch (err) {
    console.error('Error checking allowedMembers:', err.message);
    return false;
  }
}

async function verifyApprovedBearer(req) {
  const authHeader = String(req.headers.authorization || '');
  if (!authHeader.startsWith('Bearer ')) {
    return { ok: false, status: 401, error: 'Missing Authorization token' };
  }
  const idToken = authHeader.slice(7).trim();
  if (!idToken) {
    return { ok: false, status: 401, error: 'Empty Authorization token' };
  }
  try {
    const decoded = await adminAuth.verifyIdToken(idToken);
    const approved = await isEmailApprovedMember(decoded.email, decoded.email_verified, false);
    if (!approved) {
      return {
        ok: false,
        status: 403,
        error: 'Your Google account is not on the approved team allowlist.'
      };
    }
    return {
      ok: true,
      uid: decoded.uid,
      email: String(decoded.email || '').trim().toLowerCase(),
      isAdmin: String(decoded.email || '').trim().toLowerCase() === ADMIN_EMAIL
    };
  } catch (_) {
    return { ok: false, status: 401, error: 'Invalid or expired token' };
  }
}

async function resolveProxyTicketCaller(req) {
  const cookies = parseCookiesHeader(req.headers.cookie);
  const rawTicket = cookies[PROXY_COOKIE_NAME];
  if (!rawTicket || rawTicket.length < 32) return null;

  const ticketHash = sha256Hex(rawTicket);
  const now = Date.now();

  let ticket = ticketCache.get(ticketHash);
  if (!ticket || ticket.expiresAt <= now) {
    ticketCache.delete(ticketHash);
    try {
      const snap = await adminDb.collection('proxyTickets').doc(ticketHash).get();
      if (!snap.exists) return null;
      const data = snap.data();
      if (!data || !data.uid || !data.email || Number(data.expiresAt || 0) <= now) {
        return null;
      }
      ticket = { uid: data.uid, email: data.email, expiresAt: data.expiresAt };
      ticketCache.set(ticketHash, ticket);
    } catch (err) {
      console.error('Error reading proxy ticket:', err.message);
      return null;
    }
  }

  // Re-verify allowlist membership (cached 15s) so revoked members lose iframe access promptly
  const stillApproved = await isEmailApprovedMember(ticket.email, true, false);
  if (!stillApproved) {
    ticketCache.delete(ticketHash);
    return null;
  }

  return ticket;
}

async function getAuthorizedAccount(accountId, callerUid, bypassCache = false) {
  if (!accountId || !callerUid) return null;
  const now = Date.now();
  const cached = accountCache.get(accountId);
  let account = null;

  if (!bypassCache && cached && now - cached.cachedAt < 15000) {
    account = cached.account;
  } else {
    const snap = await adminDb.collection('rosterAccounts').doc(accountId).get();
    if (!snap.exists) {
      accountCache.delete(accountId);
      return null;
    }
    account = { id: snap.id, ...snap.data() };
    accountCache.set(accountId, { account, cachedAt: now });
  }

  // Authorized if caller owns this personal account OR if account is shared with the approved team
  if (account.ownerId === callerUid || account.isShared === true) {
    return account;
  }
  return null;
}

async function loadAccountSessionState(accountId, accountOwnerId) {
  let state = sessionJarCache.get(accountId);
  if (state) {
    return state;
  }

  let jar = {};
  let authenticated = false;
  let lastUrl = '/';
  let inboxUrl = '';

  try {
    const snap = await adminDb.collection('ulincSessions').doc(accountId).get();
    if (snap.exists) {
      const data = snap.data();
      if (data && data.cookiesJson) {
        jar = JSON.parse(data.cookiesJson);
        authenticated = Boolean(data.authenticated);
        lastUrl = data.lastUrl || '/';
        inboxUrl = data.inboxUrl || '';
      }
    }
  } catch (err) {
    console.warn('Could not read ulincSessions doc:', err.message);
  }

  state = {
    ownerId: accountOwnerId,
    jar,
    authenticated,
    lastUrl,
    inboxUrl,
    dirtyTimer: null
  };
  sessionJarCache.set(accountId, state);
  return state;
}

async function persistAccountSessionNow(accountId, sessionState) {
  if (!sessionState) return;
  if (sessionState.dirtyTimer) {
    clearTimeout(sessionState.dirtyTimer);
    sessionState.dirtyTimer = null;
  }
  try {
    await adminDb
      .collection('ulincSessions')
      .doc(accountId)
      .set({
        ownerId: String(sessionState.ownerId || ''),
        cookiesJson: JSON.stringify(sessionState.jar || {}),
        authenticated: Boolean(sessionState.authenticated),
        lastUrl: String(sessionState.lastUrl || '/').slice(0, 2000),
        inboxUrl: String(sessionState.inboxUrl || '').slice(0, 2000),
        updatedAt: Date.now()
      });
  } catch (err) {
    console.warn('Could not persist ulincSessions doc:', err.message);
  }
}

function schedulePersistAccountSession(accountId, sessionState) {
  if (!sessionState || sessionState.dirtyTimer) return;
  sessionState.dirtyTimer = setTimeout(() => {
    sessionState.dirtyTimer = null;
    persistAccountSessionNow(accountId, sessionState);
  }, 1500);
}

function extractCsrfTokenFromHtml(html) {
  const str = String(html || '');
  const m1 = str.match(/name=["']_token["'][^>]*value=["']([^"']+)["']/i);
  if (m1) return m1[1];
  const m2 = str.match(/value=["']([^"']+)["'][^>]*name=["']_token["']/i);
  if (m2) return m2[1];
  const meta = str.match(/name=["']csrf-token["'][^>]*content=["']([^"']+)["']/i);
  return meta ? meta[1] : '';
}

function hasUlincLoginForm(html) {
  const str = String(html || '');
  return (
    /input[^>]+name=["']password["']/i.test(str) &&
    (/input[^>]+name=["']email["']/i.test(str) || /action=["'][^"']*\/login["']/i.test(str))
  );
}

function extractLoginErrorFromHtml(html) {
  const str = String(html || '');
  const alertMatch = str.match(
    /<div[^>]*class=["'][^"']*(?:alert-danger|alert-error|alert|help-block|invalid-feedback)[^"']*["'][^>]*>([\s\S]*?)<\/div>/i
  );
  if (alertMatch && alertMatch[1]) {
    const clean = alertMatch[1]
      .replace(/<[^>]+>/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (clean) return clean.slice(0, 180);
  }
  return '';
}

function toProxyPath(accountId, upstreamUrlOrPath) {
  const prefix = `/u/${encodeURIComponent(accountId)}/p`;
  const raw = String(upstreamUrlOrPath || '/').trim();
  try {
    const parsed = new URL(raw, ULINC_ORIGIN);
    if (parsed.origin === ULINC_ORIGIN) {
      const p = parsed.pathname.startsWith('/') ? parsed.pathname : `/${parsed.pathname}`;
      return `${prefix}${p}${parsed.search}${parsed.hash}`;
    }
    return raw;
  } catch (_) {
    const p = raw.startsWith('/') ? raw : `/${raw}`;
    return `${prefix}${p}`;
  }
}

function buildInjectedProxyShim(accountId) {
  const prefix = `/u/${encodeURIComponent(accountId)}/p`;
  return `<script data-ulink-proxy-shim="1">
(function(){
  var ACCOUNT_ID = ${JSON.stringify(accountId)};
  var PREFIX = ${JSON.stringify(prefix)};
  var ULINC_ORIGIN = "https://ulinc.co";

  function rewriteUrl(u) {
    if (typeof u !== "string") return u;
    var s = u.trim();
    if (!s || s.startsWith("data:") || s.startsWith("blob:") || s.startsWith("javascript:") || s.startsWith("#") || s.startsWith("mailto:")) return u;
    if (s.startsWith(PREFIX + "/") || s === PREFIX) return u;
    if (s.startsWith("https://ulinc.co/") || s.startsWith("http://ulinc.co/")) {
      return PREFIX + s.replace(/^https?:\\/\\/ulinc\\.co/i, "");
    }
    if (s === "https://ulinc.co" || s === "http://ulinc.co") {
      return PREFIX + "/";
    }
    if (s.startsWith("/") && !s.startsWith("//") && !s.startsWith("/u/")) {
      return PREFIX + s;
    }
    return u;
  }

  var origFetch = window.fetch;
  if (typeof origFetch === "function") {
    window.fetch = function(input, init) {
      if (typeof input === "string") {
        input = rewriteUrl(input);
      } else if (input && typeof Request !== "undefined" && input instanceof Request) {
        var rw = rewriteUrl(input.url);
        if (rw !== input.url) input = new Request(rw, input);
      }
      return origFetch.call(this, input, init);
    };
  }

  var origOpen = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function(method, url) {
    var args = Array.prototype.slice.call(arguments);
    if (typeof url === "string") args[1] = rewriteUrl(url);
    return origOpen.apply(this, args);
  };

  document.addEventListener("click", function(e) {
    var a = e.target && e.target.closest ? e.target.closest("a[href]") : null;
    if (!a) return;
    var rawHref = a.getAttribute("href") || "";
    if (/^https?:\\/\\//i.test(rawHref) && !/^https?:\\/\\/([^/]+\\.)?ulinc\\.co(\\/|$)/i.test(rawHref)) {
      a.setAttribute("target", "_blank");
      a.setAttribute("rel", "noopener noreferrer");
      return;
    }
    var rw = rewriteUrl(rawHref);
    if (rw !== rawHref) a.setAttribute("href", rw);
  }, true);

  document.addEventListener("submit", function(e) {
    var form = e.target;
    if (!form || form.tagName !== "FORM") return;
    var rawAction = form.getAttribute("action") || "";
    if (!rawAction) return;
    var rw = rewriteUrl(rawAction);
    if (rw !== rawAction) form.setAttribute("action", rw);
  }, true);

  function findInboxAnchor() {
    var links = document.querySelectorAll("a[href]");
    var fallback = null;
    for (var i = 0; i < links.length; i++) {
      var a = links[i];
      var txt = (a.textContent || "").replace(/\\s+/g, " ").trim();
      var rawHref = a.getAttribute("href") || "";
      if (/^inbox(?:\\s*[\\(\\[]?\\d+\\+?[\\)\\]]?)?$/i.test(txt)) {
        return a;
      }
      if (!fallback && /\\/inbox(?:\\/|\\?|$)/i.test(rawHref)) {
        fallback = a;
      }
    }
    return fallback;
  }

  function getInboxProxyHref() {
    var a = findInboxAnchor();
    if (!a) return "";
    var rawHref = a.getAttribute("href") || "";
    if (!rawHref || rawHref === "#") return "";
    return rewriteUrl(rawHref);
  }

  function reportNav() {
    try {
      var rel = window.location.pathname;
      if (rel.startsWith(PREFIX)) rel = rel.slice(PREFIX.length) || "/";
      var upstreamUrl = ULINC_ORIGIN + rel + window.location.search;
      var hasLogin = Boolean(document.querySelector('input[name="password"]') && document.querySelector('input[name="email"]'));
      var inboxHref = hasLogin ? "" : getInboxProxyHref();
      window.parent.postMessage({
        type: "ulink:nav",
        accountId: ACCOUNT_ID,
        upstreamUrl: upstreamUrl,
        inboxHref: inboxHref,
        isLoginPage: hasLogin,
        title: document.title || ""
      }, window.location.origin);
    } catch (_) {}
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", reportNav);
  } else {
    reportNav();
  }
  window.addEventListener("load", reportNav);

  window.__ulinkSnippetsMap = window.__ulinkSnippetsMap || {};

  function insertTextIntoFocused(text) {
    var active = document.activeElement;
    var target = (active && (active.tagName === "TEXTAREA" || (active.tagName === "INPUT" && /^(text|search|email|url)$/i.test(active.type || "text")) || active.isContentEditable) && active)
      || document.querySelector("textarea:not([readonly]):not([disabled])")
      || document.querySelector('[contenteditable="true"]');
    if (!target) return false;
    target.focus();
    if (target.isContentEditable) {
      if (document.execCommand) document.execCommand("insertText", false, text);
      else target.textContent = (target.textContent || "") + text;
      return true;
    }
    var start = typeof target.selectionStart === "number" ? target.selectionStart : target.value.length;
    var end = typeof target.selectionEnd === "number" ? target.selectionEnd : target.value.length;
    target.value = target.value.slice(0, start) + text + target.value.slice(end);
    var pos = start + text.length;
    if (target.setSelectionRange) target.setSelectionRange(pos, pos);
    target.dispatchEvent(new Event("input", { bubbles: true }));
    target.dispatchEvent(new Event("change", { bubbles: true }));
    return true;
  }

  window.addEventListener("message", function(e) {
    if (e.origin !== window.location.origin || !e.data) return;
    if (e.data.type === "ulink:set-snippets" && e.data.snippetsMap) {
      window.__ulinkSnippetsMap = e.data.snippetsMap;
    } else if (e.data.type === "ulink:insert-text" && typeof e.data.text === "string") {
      var ok = insertTextIntoFocused(e.data.text);
      window.parent.postMessage({ type: "ulink:insert-ack", accountId: ACCOUNT_ID, inserted: ok }, window.location.origin);
    } else if (e.data.type === "ulink:go-inbox") {
      var inboxHref = getInboxProxyHref();
      if (inboxHref) {
        window.location.href = inboxHref;
      } else {
        var anchor = findInboxAnchor();
        if (anchor) anchor.click();
      }
    }
  });

  document.addEventListener("keydown", function(e) {
    if (e.key !== " " && e.key !== "Tab") return;
    var el = document.activeElement;
    if (!el || (el.tagName !== "TEXTAREA" && !(el.tagName === "INPUT" && el.type === "text"))) return;
    var pos = el.selectionStart;
    if (typeof pos !== "number") return;
    var before = el.value.slice(0, pos);
    var m = before.match(/(?:^|\\s)(\\/[a-zA-Z0-9_-]{2,20})$/);
    if (!m) return;
    var repl = (window.__ulinkSnippetsMap || {})[m[1].toLowerCase()];
    if (!repl) return;
    e.preventDefault();
    var start = pos - m[1].length;
    el.value = el.value.slice(0, start) + repl + (e.key === " " ? " " : "") + el.value.slice(pos);
    var nextPos = start + repl.length + (e.key === " " ? 1 : 0);
    el.setSelectionRange(nextPos, nextPos);
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }, true);
})();
</script>`;
}

function rewriteHtmlForAccount(html, accountId) {
  const prefix = `/u/${encodeURIComponent(accountId)}/p`;
  let out = String(html || '');

  out = out.replace(/https?:\/\/ulinc\.co(?=\/)/gi, prefix);
  out = out.replace(/(["'])https?:\/\/ulinc\.co\1/gi, `$1${prefix}/$1`);
  out = out.replace(
    /\b(href|src|action|data-url|data-src|poster)=(["'])\/(?!\/|u\/)/gi,
    `$1=$2${prefix}/`
  );

  const shim = buildInjectedProxyShim(accountId);
  if (/<head[^>]*>/i.test(out)) {
    out = out.replace(/<head[^>]*>/i, (match) => `${match}${shim}`);
  } else if (/<html[^>]*>/i.test(out) || /<body[^>]*>/i.test(out)) {
    out = shim + out;
  }

  return out;
}

function rewriteCssForAccount(css, accountId) {
  const prefix = `/u/${encodeURIComponent(accountId)}/p`;
  return String(css || '')
    .replace(/https?:\/\/ulinc\.co(?=\/)/gi, prefix)
    .replace(/url\(\s*(["']?)\/(?!\/|u\/)/gi, `url($1${prefix}/`);
}

// =========================================================================
// API Routes
// =========================================================================

app.get('/api/health', (_req, res) => {
  res.json({ ok: true });
});

app.post('/api/proxy-session', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) {
    return res.status(caller.status).json({ error: caller.error });
  }

  const rawTicket = crypto.randomBytes(32).toString('hex');
  const ticketHash = sha256Hex(rawTicket);
  const now = Date.now();
  const expiresAt = now + TICKET_TTL_MS;

  ticketCache.set(ticketHash, { uid: caller.uid, email: caller.email, expiresAt });
  await adminDb.collection('proxyTickets').doc(ticketHash).set({
    uid: caller.uid,
    email: caller.email,
    createdAt: now,
    expiresAt
  });

  const isHttps = req.secure || req.headers['x-forwarded-proto'] === 'https';
  const cookieParts = [
    `${PROXY_COOKIE_NAME}=${rawTicket}`,
    'Path=/',
    'HttpOnly',
    'SameSite=Lax',
    `Max-Age=${Math.floor(TICKET_TTL_MS / 1000)}`
  ];
  if (isHttps) cookieParts.push('Secure');

  res.setHeader('Set-Cookie', cookieParts.join('; '));
  return res.json({ ok: true, isAdmin: caller.isAdmin });
});

app.post('/api/proxy-logout', async (req, res) => {
  const cookies = parseCookiesHeader(req.headers.cookie);
  const rawTicket = cookies[PROXY_COOKIE_NAME];
  if (rawTicket) {
    const ticketHash = sha256Hex(rawTicket);
    ticketCache.delete(ticketHash);
    await adminDb.collection('proxyTickets').doc(ticketHash).delete().catch(() => {});
  }
  res.setHeader(
    'Set-Cookie',
    `${PROXY_COOKIE_NAME}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`
  );
  return res.json({ ok: true });
});

app.post('/api/ulinc/:accountId/clear-session', express.json({ limit: '32kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { accountId } = req.params;
  const account = await getAuthorizedAccount(accountId, caller.uid, true);
  if (!account) return res.status(404).json({ error: 'Account not found' });

  sessionJarCache.delete(accountId);
  await adminDb.collection('ulincSessions').doc(accountId).delete().catch(() => {});
  return res.json({ ok: true });
});

app.get('/api/ulinc/:accountId/linked-profiles', async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { accountId } = req.params;
  const account = await getAuthorizedAccount(accountId, caller.uid, true);
  if (!account) return res.status(404).json({ error: 'Account not found' });

  try {
    const sessSnap = await adminDb.collection('ulincSessions').doc(accountId).get();
    if (!sessSnap.exists) {
      return res.json({ ok: false, profiles: [], error: 'Not signed into Ulinc yet' });
    }
    const sessData = sessSnap.data() || {};
    if (!sessData.authenticated || !sessData.cookiesJson) {
      return res.json({ ok: false, profiles: [], error: 'Session not authenticated' });
    }
    const rawCookies = JSON.parse(sessData.cookiesJson);
    const cookieHeader = Object.entries(rawCookies)
      .map(([k, v]) => `${k}=${typeof v === 'string' ? v : v && v.value ? v.value : ''}`)
      .filter((p) => !p.endsWith('='))
      .join('; ');

    const accRes = await fetch(`${ULINC_ORIGIN}/accounts/`, {
      headers: {
        Cookie: cookieHeader,
        'User-Agent': BROWSER_UA,
        Accept: 'text/html'
      },
      redirect: 'manual',
      signal: AbortSignal.timeout(10000)
    });

    if (accRes.status >= 300 && accRes.status < 400) {
      return res.json({ ok: false, expired: true, profiles: [] });
    }
    if (!accRes.ok) {
      return res.json({ ok: false, profiles: [], error: `Ulinc /accounts/ returned HTTP ${accRes.status}` });
    }

    const html = await accRes.text();
    const parsed = ulincInboxReader.parseLinkedAccountsFromHtml(html);
    const profiles = parsed.map((p) => ({
      accountId: p.accountId,
      name: p.name,
      entryUrl: `/u/${encodeURIComponent(accountId)}/p/${encodeURIComponent(p.accountId)}/all/`
    }));

    return res.json({ ok: true, profiles });
  } catch (err) {
    return res.status(502).json({ ok: false, profiles: [], error: err.message });
  }
});

function isSafeUlincEntryPath(urlPath) {
  const p = String(urlPath || '').trim();
  if (!p || !p.startsWith('/')) return false;
  // Never restore query-string action/AJAX URLs (e.g. ?do=campaigns&act=change_status or ?act=contact_info)
  if (p.includes('?')) return false;
  if (
    /^\/(login|logout|support|help|faq|chat|widget|livewire|api|forgot-password|reset-password|register|terms|privacy|assets|storage)\b/i.test(
      p
    )
  ) {
    return false;
  }
  return true;
}

function extractInboxPathFromHtml(html) {
  const str = String(html || '');
  if (!str) return '';

  // Match anchor tags whose visible text is "Inbox" (e.g. Ulinc top nav bar)
  const anchorRegex = /<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let match;
  while ((match = anchorRegex.exec(str)) !== null) {
    const rawHref = String(match[1] || '').trim();
    const innerText = String(match[2] || '')
      .replace(/<[^>]+>/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    if (/^inbox(?:\s*\(\d+\)|\s+\d+)?$/i.test(innerText)) {
      try {
        const parsed = new URL(rawHref, ULINC_ORIGIN);
        if (parsed.origin === ULINC_ORIGIN && isSafeUlincEntryPath(parsed.pathname)) {
          return parsed.pathname;
        }
      } catch (_) {}
    }
  }

  // Fallback: look for any Ulinc link path ending in /inbox or /inbox/
  const pathFallback = str.match(/href=["']((?:https?:\/\/ulinc\.co)?\/[0-9]+\/inbox\/?)["']/i);
  if (pathFallback && pathFallback[1]) {
    try {
      const parsed = new URL(pathFallback[1], ULINC_ORIGIN);
      if (parsed.origin === ULINC_ORIGIN && isSafeUlincEntryPath(parsed.pathname)) {
        return parsed.pathname;
      }
    } catch (_) {}
  }

  return '';
}

async function discoverInboxPath(sessionState, fallbackPath, prefetchedHtml) {
  if (sessionState.inboxUrl && isSafeUlincEntryPath(sessionState.inboxUrl)) {
    return sessionState.inboxUrl;
  }

  if (prefetchedHtml) {
    const found = extractInboxPathFromHtml(prefetchedHtml);
    if (found) {
      sessionState.inboxUrl = found;
      return found;
    }
  }

  const probePath = isSafeUlincEntryPath(fallbackPath) ? fallbackPath : '/';
  try {
    const probeRes = await fetch(`${ULINC_ORIGIN}${probePath}`, {
      method: 'GET',
      redirect: 'follow',
      headers: {
        'User-Agent': BROWSER_UA,
        Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        Cookie: serializeCookieJar(sessionState.jar)
      }
    });
    mergeSetCookies(sessionState.jar, extractSetCookies(probeRes));
    if (probeRes.status === 200) {
      const html = await probeRes.text();
      const found = extractInboxPathFromHtml(html);
      if (found) {
        sessionState.inboxUrl = found;
        return found;
      }
    }
  } catch (_) {
    // non-fatal; fall back to dashboard path
  }

  return probePath;
}

app.post('/api/ulinc/:accountId/autologin', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { accountId } = req.params;
  const forceReset = Boolean(req.body && req.body.forceReset);

  const account = await getAuthorizedAccount(accountId, caller.uid, true);
  if (!account) {
    return res.status(404).json({ state: 'error', error: 'Roster account not found.' });
  }

  if (!account.email || !account.code) {
    return res.json({
      state: 'missing_credentials',
      error: !account.email ? 'Missing Ulinc email address.' : 'Missing Ulinc login code (password).'
    });
  }

  if (forceReset) {
    sessionJarCache.delete(accountId);
    await adminDb.collection('ulincSessions').doc(accountId).delete().catch(() => {});
  }

  const sessionState = await loadAccountSessionState(accountId, account.ownerId);

  try {
    if (!forceReset && Object.keys(sessionState.jar).length > 0) {
      const safeCachedPath =
        sessionState.inboxUrl && isSafeUlincEntryPath(sessionState.inboxUrl)
          ? sessionState.inboxUrl
          : isSafeUlincEntryPath(sessionState.lastUrl)
            ? sessionState.lastUrl
            : '/';
      if (safeCachedPath !== sessionState.lastUrl) {
        sessionState.lastUrl = safeCachedPath;
      }
      const checkUrl = `${ULINC_ORIGIN}${safeCachedPath}`;
      const checkRes = await fetch(checkUrl, {
        method: 'GET',
        redirect: 'manual',
        headers: {
          'User-Agent': BROWSER_UA,
          Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
          Cookie: serializeCookieJar(sessionState.jar)
        }
      });

      if (checkRes.status === 429) {
        const retrySec = Number(checkRes.headers.get('retry-after')) || 18;
        return res.json({ state: 'rate_limited', retryAfterSec: retrySec });
      }

      mergeSetCookies(sessionState.jar, extractSetCookies(checkRes));

      if (checkRes.status === 200) {
        const checkHtml = await checkRes.text();
        if (!hasUlincLoginForm(checkHtml)) {
          sessionState.authenticated = true;
          const inboxPath = await discoverInboxPath(sessionState, safeCachedPath, checkHtml);
          sessionState.lastUrl = inboxPath;
          await persistAccountSessionNow(accountId, sessionState);
          return res.json({
            state: 'authenticated',
            cached: true,
            upstreamUrl: `${ULINC_ORIGIN}${inboxPath}`,
            entryUrl: toProxyPath(accountId, inboxPath),
            inboxEntryUrl: toProxyPath(accountId, inboxPath)
          });
        }
      } else if (checkRes.status >= 300 && checkRes.status < 400) {
        const loc = checkRes.headers.get('location') || '';
        const parsedLoc = new URL(loc, ULINC_ORIGIN);
        if (!parsedLoc.pathname.startsWith('/login')) {
          sessionState.authenticated = true;
          const inboxPath = await discoverInboxPath(sessionState, parsedLoc.pathname, '');
          sessionState.lastUrl = inboxPath;
          await persistAccountSessionNow(accountId, sessionState);
          return res.json({
            state: 'authenticated',
            cached: true,
            upstreamUrl: `${ULINC_ORIGIN}${inboxPath}`,
            entryUrl: toProxyPath(accountId, inboxPath),
            inboxEntryUrl: toProxyPath(accountId, inboxPath)
          });
        }
      }
    }

    const loginGetRes = await fetch(`${ULINC_ORIGIN}/login`, {
      method: 'GET',
      redirect: 'manual',
      headers: {
        'User-Agent': BROWSER_UA,
        Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        Cookie: serializeCookieJar(sessionState.jar)
      }
    });

    if (loginGetRes.status === 429) {
      const retrySec = Number(loginGetRes.headers.get('retry-after')) || 18;
      return res.json({ state: 'rate_limited', retryAfterSec: retrySec });
    }

    mergeSetCookies(sessionState.jar, extractSetCookies(loginGetRes));

    if (loginGetRes.status >= 300 && loginGetRes.status < 400) {
      const loc = loginGetRes.headers.get('location') || '/';
      const parsedLoc = new URL(loc, ULINC_ORIGIN);
      if (!parsedLoc.pathname.startsWith('/login')) {
        sessionState.authenticated = true;
        const inboxPath = await discoverInboxPath(sessionState, parsedLoc.pathname, '');
        sessionState.lastUrl = inboxPath;
        await persistAccountSessionNow(accountId, sessionState);
        return res.json({
          state: 'authenticated',
          cached: true,
          upstreamUrl: `${ULINC_ORIGIN}${inboxPath}`,
          entryUrl: toProxyPath(accountId, inboxPath),
          inboxEntryUrl: toProxyPath(accountId, inboxPath)
        });
      }
    }

    const loginHtml = await loginGetRes.text();
    const csrfToken = extractCsrfTokenFromHtml(loginHtml);

    const formParams = new URLSearchParams();
    if (csrfToken) formParams.set('_token', csrfToken);
    formParams.set('email', String(account.email).trim());
    formParams.set('password', String(account.code));
    formParams.set('sign', '1');
    formParams.set('remember', '1');

    const postHeaders = {
      'User-Agent': BROWSER_UA,
      Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
      'Content-Type': 'application/x-www-form-urlencoded',
      Origin: ULINC_ORIGIN,
      Referer: `${ULINC_ORIGIN}/login`,
      Cookie: serializeCookieJar(sessionState.jar)
    };
    if (sessionState.jar['XSRF-TOKEN']) {
      try {
        postHeaders['X-XSRF-TOKEN'] = decodeURIComponent(sessionState.jar['XSRF-TOKEN']);
      } catch (_) {}
    }

    const postRes = await fetch(`${ULINC_ORIGIN}/login`, {
      method: 'POST',
      redirect: 'manual',
      headers: postHeaders,
      body: formParams.toString()
    });

    mergeSetCookies(sessionState.jar, extractSetCookies(postRes));

    if (postRes.status === 429) {
      await persistAccountSessionNow(accountId, sessionState);
      const retrySec = Number(postRes.headers.get('retry-after')) || 18;
      return res.json({ state: 'rate_limited', retryAfterSec: retrySec });
    }

    if (postRes.status >= 300 && postRes.status < 400) {
      const loc = postRes.headers.get('location') || '/';
      const parsedLoc = new URL(loc, ULINC_ORIGIN);

      if (parsedLoc.pathname === '/login' || parsedLoc.pathname.startsWith('/login/')) {
        let errBanner = '';
        const errRes = await fetch(parsedLoc.toString(), {
          method: 'GET',
          redirect: 'manual',
          headers: {
            'User-Agent': BROWSER_UA,
            Cookie: serializeCookieJar(sessionState.jar)
          }
        });
        mergeSetCookies(sessionState.jar, extractSetCookies(errRes));
        if (errRes.status === 200) {
          errBanner = extractLoginErrorFromHtml(await errRes.text());
        }

        sessionState.authenticated = false;
        await persistAccountSessionNow(accountId, sessionState);
        return res.json({
          state: 'invalid_credentials',
          error: errBanner || 'Ulinc rejected this Email / Code combination.',
          upstreamUrl: `${ULINC_ORIGIN}/login`,
          entryUrl: toProxyPath(accountId, '/login')
        });
      }

      sessionState.authenticated = true;
      const inboxPath = await discoverInboxPath(sessionState, parsedLoc.pathname, '');
      sessionState.lastUrl = inboxPath;
      await persistAccountSessionNow(accountId, sessionState);
      return res.json({
        state: 'authenticated',
        cached: false,
        upstreamUrl: `${ULINC_ORIGIN}${inboxPath}`,
        entryUrl: toProxyPath(accountId, inboxPath),
        inboxEntryUrl: toProxyPath(accountId, inboxPath)
      });
    }

    const postBody = await postRes.text();
    if (!hasUlincLoginForm(postBody) && postRes.status === 200) {
      sessionState.authenticated = true;
      const inboxPath = await discoverInboxPath(sessionState, '/', postBody);
      sessionState.lastUrl = inboxPath;
      await persistAccountSessionNow(accountId, sessionState);
      return res.json({
        state: 'authenticated',
        cached: false,
        upstreamUrl: `${ULINC_ORIGIN}${inboxPath}`,
        entryUrl: toProxyPath(accountId, inboxPath),
        inboxEntryUrl: toProxyPath(accountId, inboxPath)
      });
    }

    sessionState.authenticated = false;
    await persistAccountSessionNow(accountId, sessionState);
    return res.json({
      state: 'invalid_credentials',
      error: extractLoginErrorFromHtml(postBody) || 'Could not sign into Ulinc — please check Email & Code.',
      upstreamUrl: `${ULINC_ORIGIN}/login`,
      entryUrl: toProxyPath(accountId, '/login')
    });
  } catch (err) {
    console.error(`Auto-login error for ${accountId}:`, err);
    return res.status(502).json({
      state: 'error',
      error: `Failed reaching ulinc.co: ${err.message}`
    });
  }
});

// =========================================================================
// AI Automation: Ulinc Webhooks + Live Calendly (Receiver TZ) + OpenRouter
// =========================================================================

async function listAuthorizedAccountsForCaller(uid) {
  const [ownedSnap, sharedSnap] = await Promise.all([
    adminDb.collection('rosterAccounts').where('ownerId', '==', uid).get(),
    adminDb.collection('rosterAccounts').where('isShared', '==', true).get()
  ]);
  const map = new Map();
  sharedSnap.forEach((d) => map.set(d.id, { id: d.id, ...d.data() }));
  ownedSnap.forEach((d) => map.set(d.id, { id: d.id, ...d.data() }));
  return Array.from(map.values());
}

const WEBHOOK_TIMEOUT_MS = 10000;
const MAX_NEW_ITEMS_PER_POLL = 5;

async function fetchCompleteConversation(webhookConversationUrl, contactId) {
  if (!webhookConversationUrl || !contactId) return '';
  try {
    const res = await fetch(webhookConversationUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify({ contact_id: contactId }),
      signal: AbortSignal.timeout(WEBHOOK_TIMEOUT_MS)
    });
    if (!res.ok) return '';
    const text = await res.text();
    try {
      return automation.formatConversationPayload(JSON.parse(text), '');
    } catch (_) {
      return text.trim();
    }
  } catch (err) {
    console.warn(`[automation/poll] Complete conversation fetch failed for contact ${contactId}: ${err.message}`);
    return '';
  }
}

function parseLinkedProfiles(rawJson) {
  if (!rawJson || typeof rawJson !== 'string') return [];
  try {
    const parsed = JSON.parse(rawJson);
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter((p) => p && typeof p === 'object')
      .map((p, idx) => ({
        id: String(p.id || `lp_${idx}`).slice(0, 80),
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

function getWebhookTargetsForAccount(acct) {
  const targets = [];
  if (acct.webhookNewMessage && /^https?:\/\//i.test(acct.webhookNewMessage)) {
    targets.push({
      profileId: '',
      displayName: String(acct.name || '').slice(0, 160),
      calendar: acct.calendar || '',
      webhookNewMessage: acct.webhookNewMessage,
      webhookConversation: acct.webhookConversation || '',
      webhookCustomMessage: acct.webhookCustomMessage || ''
    });
  }
  const linked = parseLinkedProfiles(acct.linkedProfilesJson);
  for (const p of linked) {
    if (p.webhookNewMessage && /^https?:\/\//i.test(p.webhookNewMessage)) {
      const label = p.name ? `${p.name} (${acct.name || 'Linked'})` : String(acct.name || 'Linked');
      targets.push({
        profileId: p.id,
        displayName: label.slice(0, 160),
        calendar: p.calendar || acct.calendar || '',
        webhookNewMessage: p.webhookNewMessage,
        webhookConversation: p.webhookConversation || '',
        webhookCustomMessage: p.webhookCustomMessage || ''
      });
    }
  }
  return targets;
}

function resolveProfileForQueueItem(account, profileId) {
  if (!profileId) {
    return {
      displayName: String(account.name || '').slice(0, 160),
      calendar: account.calendar || '',
      webhookCustomMessage: account.webhookCustomMessage || ''
    };
  }
  const linked = parseLinkedProfiles(account.linkedProfilesJson).find((p) => p.id === profileId);
  if (!linked) {
    return {
      displayName: String(account.name || '').slice(0, 160),
      calendar: account.calendar || '',
      webhookCustomMessage: ''
    };
  }
  return {
    displayName: linked.name ? `${linked.name} (${account.name || 'Linked'})`.slice(0, 160) : String(account.name || '').slice(0, 160),
    calendar: linked.calendar || account.calendar || '',
    webhookCustomMessage: linked.webhookCustomMessage || ''
  };
}

async function listAllRosterAccounts() {
  const snap = await adminDb.collection('rosterAccounts').get();
  const list = [];
  snap.forEach((d) => list.push({ id: d.id, ...d.data() }));
  return list;
}

function verifyCronSecretHeader(req) {
  const expected = process.env.AUTOMATION_CRON_SECRET || '';
  const provided = String(req.get('X-Cron-Secret') || '');
  if (!expected || !provided) return false;
  const a = Buffer.from(expected, 'utf8');
  const b = Buffer.from(provided, 'utf8');
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

async function runAutomationPoll({ accounts, requestedAccountId = '', callerLabel = 'user' }) {
  const startedAt = Date.now();
  const openRouterKey = process.env.OPENROUTER_API_KEY || '';
  const pollTargets = [];
  for (const acct of accounts) {
    if (requestedAccountId && acct.id !== requestedAccountId) continue;
    for (const target of getWebhookTargetsForAccount(acct)) {
      pollTargets.push({ acct, target });
    }
  }

  if (pollTargets.length === 0) {
    return {
      ok: true,
      polledAccounts: 0,
      newItems: 0,
      remainingPending: 0,
      errors: [],
      message: 'No accounts or linked profiles have a Ulinc "New message" webhook URL configured yet.'
    };
  }

  console.log(`[automation/poll] Starting poll for ${pollTargets.length} profile target(s) (caller=${callerLabel})`);

  let newItems = 0;
  let remainingPending = 0;
  const createdItems = [];
  const errors = [];
  const calendlyCache = new Map();

  // Load up to 4 recent approved/sent replies per profile (Style Memory) so AI mirrors your real voice
  let sentDocs = [];
  try {
    const sentSnap = await adminDb.collection('approvalQueue').where('status', '==', 'sent').limit(40).get();
    sentSnap.forEach((d) => {
      const data = d.data() || {};
      const text = String(data.draftMessage || '').trim();
      if (!text || /thanks for getting back to me!.*grab another time/i.test(text)) return;
      sentDocs.push({
        accountId: String(data.accountId || ''),
        profileId: String(data.profileId || ''),
        text: text.slice(0, 500),
        updatedAt: Number(data.updatedAt || 0)
      });
    });
    sentDocs.sort((a, b) => b.updatedAt - a.updatedAt);
  } catch (err) {
    console.warn('[automation/poll] Could not load style examples:', err.message);
  }
  const getStyleExamples = (accountId, profileId = '') => {
    const exact = sentDocs.filter((s) => s.accountId === accountId && s.profileId === profileId);
    const sameAcct = sentDocs.filter((s) => s.accountId === accountId && s.profileId !== profileId);
    const others = sentDocs.filter((s) => s.accountId !== accountId);
    return [...exact, ...sameAcct, ...others].slice(0, 4).map((s) => s.text);
  };

  for (const { acct, target } of pollTargets) {
    try {
      const pollRes = await fetch(target.webhookNewMessage, {
        method: 'GET',
        headers: { Accept: 'application/json', 'User-Agent': BROWSER_UA },
        signal: AbortSignal.timeout(WEBHOOK_TIMEOUT_MS)
      });

      if (!pollRes.ok) {
        errors.push(`${target.displayName}: webhook returned HTTP ${pollRes.status}`);
        console.warn(`[automation/poll] ${target.displayName}: HTTP ${pollRes.status}`);
        continue;
      }

      const rawText = await pollRes.text();
      let parsedJson = null;
      try {
        parsedJson = JSON.parse(rawText);
      } catch (_) {
        errors.push(`${target.displayName}: webhook did not return valid JSON`);
        console.warn(`[automation/poll] ${target.displayName}: non-JSON webhook response (len=${rawText.length})`);
        continue;
      }

      const messages = automation.normalizeUlincPollPayload(parsedJson);
      console.log(`[automation/poll] ${target.displayName}: normalized ${messages.length} message(s)`);

      for (const msg of messages) {
        const itemKey = target.profileId
          ? `${acct.id}::${target.profileId}::${msg.contactId}::${msg.message.slice(0, 120)}`
          : `${acct.id}::${msg.contactId}::${msg.message.slice(0, 120)}`;
        const itemId = sha256Hex(itemKey).slice(0, 28);
        const docRef = adminDb.collection('approvalQueue').doc(itemId);
        const existing = await docRef.get();
        if (existing.exists) continue;

        if (newItems >= MAX_NEW_ITEMS_PER_POLL) {
          remainingPending++;
          continue;
        }

        const conversationText =
          (await fetchCompleteConversation(target.webhookConversation, msg.contactId)) || msg.message;

        let receiverTimezone = automation.inferReceiverTimezone({
          explicitTimezone: msg.explicitTz,
          location: msg.location,
          messageText: conversationText
        });

        const preferredWeekday = automation.inferRequestedWeekday(msg.message);
        let calResult = await automation.fetchCalendlyTwoSlots(
          target.calendar,
          receiverTimezone,
          calendlyCache,
          preferredWeekday
        );
        receiverTimezone = calResult.timezone || receiverTimezone;

        let ai = await automation.classifyAndDraftWithOpenRouter({
          apiKey: openRouterKey,
          clientName: target.displayName,
          prospectName: msg.prospectName,
          prospectLocation: msg.location,
          styleExamples: getStyleExamples(acct.id, target.profileId),
          receiverTimezone,
          calendlyUrl: target.calendar || '',
          slots: calResult.slots,
          latestMessage: msg.message,
          conversationText
        });

        // If AI inferred a more specific receiver timezone from the conversation, re-format the 2 slots & draft in that timezone
        if (
          ai.detectedTimezone &&
          ai.detectedTimezone !== receiverTimezone &&
          automation.isValidIanaTimezone(ai.detectedTimezone)
        ) {
          receiverTimezone = ai.detectedTimezone;
          calResult = await automation.fetchCalendlyTwoSlots(
            target.calendar,
            receiverTimezone,
            calendlyCache,
            preferredWeekday
          );
          ai = await automation.classifyAndDraftWithOpenRouter({
            apiKey: openRouterKey,
            clientName: target.displayName,
            prospectName: msg.prospectName,
            prospectLocation: msg.location,
            styleExamples: getStyleExamples(acct.id, target.profileId),
            receiverTimezone,
            calendlyUrl: target.calendar || '',
            slots: calResult.slots,
            latestMessage: msg.message,
            conversationText
          });
        }

        const now = Date.now();
        await docRef.set({
          ownerId: acct.ownerId,
          isShared: Boolean(acct.isShared),
          accountId: acct.id,
          profileId: target.profileId.slice(0, 80),
          accountName: target.displayName.slice(0, 160),
          contactId: msg.contactId.slice(0, 128),
          prospectName: msg.prospectName.slice(0, 160),
          prospectEmail: msg.prospectEmail.slice(0, 320),
          prospectLocation: msg.location.slice(0, 200),
          receiverTimezone: receiverTimezone.slice(0, 80),
          latestMessage: msg.message.slice(0, 4000),
          conversationText: conversationText.slice(0, 12000),
          intent: ai.intent,
          summary: ai.summary.slice(0, 320),
          slotsJson: JSON.stringify(calResult.slots || []).slice(0, 2000),
          draftMessage: ai.draftMessage.slice(0, 2500),
          status: 'pending',
          approvedByEmail: '',
          createdAt: now,
          updatedAt: now
        });
        newItems++;
        createdItems.push({
          accountName: target.displayName.slice(0, 160),
          prospectName: msg.prospectName.slice(0, 160),
          intent: ai.intent,
          summary: ai.summary.slice(0, 320),
          latestMessage: msg.message.slice(0, 400),
          slotsCount: Array.isArray(calResult.slots) ? calResult.slots.length : 0
        });
      }
    } catch (err) {
      errors.push(`${target.displayName}: ${err.message}`);
      console.warn(`[automation/poll] ${target.displayName} error: ${err.message}`);
    }
  }

  // Fallback / DM pass: Ulinc's "New message" webhook skips organic/imported LinkedIn DMs.
  // For each account that has automation configured AND an authenticated ulincSessions jar,
  // read unread threads directly from Union Inbox & per-profile /all/ pages.
  const uniqueAccountsForInbox = Array.from(new Map(pollTargets.map((pt) => [pt.acct.id, pt.acct])).values());
  for (const acct of uniqueAccountsForInbox) {
    if (newItems >= MAX_NEW_ITEMS_PER_POLL) break;
    try {
      const sessSnap = await adminDb.collection('ulincSessions').doc(acct.id).get();
      if (!sessSnap.exists) continue;
      const sessData = sessSnap.data() || {};
      if (!sessData.authenticated || !sessData.cookiesJson) continue;

      let rawCookies = {};
      try {
        rawCookies = JSON.parse(sessData.cookiesJson);
      } catch (_) {
        continue;
      }

      const lastUrlIdMatch = String(sessData.lastUrl || '').match(/\/(\d{5,10})\//);
      const profileAccountIds = lastUrlIdMatch ? [lastUrlIdMatch[1]] : [];

      const linkedProfiles = parseLinkedProfiles(acct.linkedProfilesJson);
      const hasPrimaryWebhook = Boolean(acct.webhookNewMessage && /^https?:\/\//i.test(acct.webhookNewMessage));
      const acctEmailLower = String(acct.email || '').toLowerCase();

      // Helper to match a Ulinc profile name against the configured linked profiles on this roster row
      const matchLinkedProfile = (rawProfileName) => {
        const pNameLower = String(rawProfileName || '').trim().toLowerCase();
        if (!pNameLower || linkedProfiles.length === 0) return null;
        return (
          linkedProfiles.find((lp) => lp.name && pNameLower.includes(lp.name.toLowerCase())) ||
          linkedProfiles.find((lp) => {
            if (!lp.name) return false;
            const localPart = pNameLower.split('@')[0];
            const firstToken = lp.name.toLowerCase().split(/\s+/)[0];
            return (
              (localPart && lp.name.toLowerCase().includes(localPart)) ||
              (firstToken && firstToken.length >= 3 && localPart.includes(firstToken))
            );
          }) ||
          (linkedProfiles.length === 1 && pNameLower === acctEmailLower ? linkedProfiles[0] : null)
        );
      };

      const inboxResult = await ulincInboxReader.fetchUnreadInboxMessages({
        rawCookies,
        maxThreads: Math.max(1, MAX_NEW_ITEMS_PER_POLL - newItems),
        profileAccountIds,
        rowFilter: (row) => {
          // If linked profiles are configured on this roster row, ONLY scan those profiles
          // (unless the primary row also has its own webhook configured).
          if (linkedProfiles.length > 0 && !hasPrimaryWebhook) {
            return Boolean(matchLinkedProfile(row.profileName));
          }
          return true;
        }
      });

      if (!inboxResult.ok) {
        if (inboxResult.expired) {
          console.log(`[automation/inbox] ${acct.name}: session expired, skipping DM scan`);
        } else {
          console.warn(`[automation/inbox] ${acct.name}: ${inboxResult.error}`);
        }
        continue;
      }

      console.log(
        `[automation/inbox] ${acct.name}: unreadRows=${inboxResult.unreadCount || 0}, matchedDms=${inboxResult.messages.length}`
      );

      for (const msg of inboxResult.messages) {
        const matched = matchLinkedProfile(msg.profileName);
        if (linkedProfiles.length > 0 && !hasPrimaryWebhook && !matched) {
          continue;
        }

        const profileId = matched ? matched.id : '';
        const displayName = matched
          ? `${matched.name} (${acct.name || 'Linked'})`.slice(0, 160)
          : msg.profileName && msg.profileName.toLowerCase() !== String(acct.name || '').toLowerCase()
            ? `${msg.profileName} (${acct.name || 'Linked'})`.slice(0, 160)
            : String(acct.name || '').slice(0, 160);
        const calendarUrl = (matched && matched.calendar) || acct.calendar || '';

        const itemKey = `${acct.id}::dm::${msg.ulincAccountId}::${msg.contactId}::${msg.message.slice(0, 120)}`;
        const itemId = sha256Hex(itemKey).slice(0, 28);
        const docRef = adminDb.collection('approvalQueue').doc(itemId);
        const existing = await docRef.get();
        if (existing.exists) continue;

        if (newItems >= MAX_NEW_ITEMS_PER_POLL) {
          remainingPending++;
          continue;
        }

        const conversationText = msg.conversationText || msg.message;
        let receiverTimezone = automation.inferReceiverTimezone({
          location: msg.location,
          messageText: conversationText
        });

        const preferredWeekday = automation.inferRequestedWeekday(msg.message);
        let calResult = await automation.fetchCalendlyTwoSlots(
          calendarUrl,
          receiverTimezone,
          calendlyCache,
          preferredWeekday
        );
        receiverTimezone = calResult.timezone || receiverTimezone;

        let ai = await automation.classifyAndDraftWithOpenRouter({
          apiKey: openRouterKey,
          clientName: displayName,
          prospectName: msg.prospectName,
          prospectLocation: msg.location,
          prospectProfile: msg.prospectProfile || msg.location || '',
          styleExamples: getStyleExamples(acct.id, profileId),
          receiverTimezone,
          calendlyUrl: calendarUrl,
          slots: calResult.slots,
          latestMessage: msg.message,
          conversationText
        });

        if (
          ai.detectedTimezone &&
          ai.detectedTimezone !== receiverTimezone &&
          automation.isValidIanaTimezone(ai.detectedTimezone)
        ) {
          receiverTimezone = ai.detectedTimezone;
          calResult = await automation.fetchCalendlyTwoSlots(
            calendarUrl,
            receiverTimezone,
            calendlyCache,
            preferredWeekday
          );
          ai = await automation.classifyAndDraftWithOpenRouter({
            apiKey: openRouterKey,
            clientName: displayName,
            prospectName: msg.prospectName,
            prospectLocation: msg.location,
            prospectProfile: msg.prospectProfile || msg.location || '',
            styleExamples: getStyleExamples(acct.id, profileId),
            receiverTimezone,
            calendlyUrl: calendarUrl,
            slots: calResult.slots,
            latestMessage: msg.message,
            conversationText
          });
        }

        const now = Date.now();
        await docRef.set({
          ownerId: acct.ownerId,
          isShared: Boolean(acct.isShared),
          accountId: acct.id,
          profileId: profileId.slice(0, 80),
          accountName: displayName.slice(0, 160),
          contactId: msg.contactId.slice(0, 128),
          prospectName: msg.prospectName.slice(0, 160),
          prospectEmail: '',
          prospectLocation: msg.location.slice(0, 200),
          receiverTimezone: receiverTimezone.slice(0, 80),
          latestMessage: msg.message.slice(0, 4000),
          conversationText: conversationText.slice(0, 12000),
          intent: ai.intent,
          summary: ai.summary.slice(0, 320),
          slotsJson: JSON.stringify(calResult.slots || []).slice(0, 2000),
          draftMessage: ai.draftMessage.slice(0, 2500),
          status: 'pending',
          approvedByEmail: '',
          createdAt: now,
          updatedAt: now
        });
        newItems++;
        createdItems.push({
          accountName: displayName,
          prospectName: msg.prospectName.slice(0, 160),
          intent: ai.intent,
          summary: ai.summary.slice(0, 320),
          latestMessage: msg.message.slice(0, 400),
          slotsCount: Array.isArray(calResult.slots) ? calResult.slots.length : 0
        });
      }
    } catch (err) {
      errors.push(`${acct.name} (DM inbox): ${err.message}`);
      console.warn(`[automation/inbox] ${acct.name} error: ${err.message}`);
    }
  }

  if (createdItems.length > 0) {
    await sendNewDraftsNotificationEmail(createdItems);
  }

  const durationMs = Date.now() - startedAt;
  console.log(
    `[automation/poll] Done in ${durationMs}ms: polled=${pollTargets.length}, new=${newItems}, remaining=${remainingPending}, errors=${errors.length}`
  );

  return {
    ok: true,
    polledAccounts: pollTargets.length,
    newItems,
    remainingPending,
    errors
  };
}

app.post('/api/automation/poll', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const requestedAccountId = req.body && req.body.accountId ? String(req.body.accountId) : '';
  try {
    const allAccounts = await listAuthorizedAccountsForCaller(caller.uid);
    const result = await runAutomationPoll({
      accounts: allAccounts,
      requestedAccountId,
      callerLabel: caller.email || caller.uid
    });
    return res.json(result);
  } catch (err) {
    console.error('[automation/poll] Fatal error:', err);
    return res.status(500).json({ error: err.message });
  }
});

app.post('/api/automation/poll-scheduled', express.json({ limit: '16kb' }), async (req, res) => {
  if (!verifyCronSecretHeader(req)) {
    return res.status(401).json({ error: 'Unauthorized scheduler request' });
  }
  try {
    const allAccounts = await listAllRosterAccounts();
    const result = await runAutomationPoll({
      accounts: allAccounts,
      callerLabel: 'cloud-scheduler'
    });
    return res.json(result);
  } catch (err) {
    console.error('[automation/poll-scheduled] Fatal error:', err);
    return res.status(500).json({ error: err.message });
  }
});

app.post('/api/automation/queue/:itemId/refresh', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { itemId } = req.params;
  const requestedTz = req.body && req.body.receiverTimezone ? String(req.body.receiverTimezone).trim() : '';

  const docRef = adminDb.collection('approvalQueue').doc(itemId);
  const snap = await docRef.get();
  if (!snap.exists) return res.status(404).json({ error: 'Queue item not found' });

  const item = snap.data();
  if (item.ownerId !== caller.uid && item.isShared !== true) {
    return res.status(403).json({ error: 'Forbidden' });
  }

  const account = await getAuthorizedAccount(item.accountId, caller.uid, true);
  if (!account) return res.status(404).json({ error: 'Associated roster account not found' });

  const resolvedProfile = resolveProfileForQueueItem(account, item.profileId || '');
  const receiverTimezone = automation.isValidIanaTimezone(requestedTz)
    ? requestedTz
    : item.receiverTimezone || 'America/New_York';

  const preferredWeekday = automation.inferRequestedWeekday(item.latestMessage);
  const calResult = await automation.fetchCalendlyTwoSlots(
    resolvedProfile.calendar,
    receiverTimezone,
    null,
    preferredWeekday
  );
  const ai = await automation.classifyAndDraftWithOpenRouter({
    apiKey: process.env.OPENROUTER_API_KEY || '',
    clientName: resolvedProfile.displayName,
    prospectName: item.prospectName,
    prospectLocation: item.prospectLocation,
    receiverTimezone: calResult.timezone || receiverTimezone,
    calendlyUrl: resolvedProfile.calendar || '',
    slots: calResult.slots,
    latestMessage: item.latestMessage,
    conversationText: item.conversationText
  });

  await docRef.update({
    receiverTimezone: (calResult.timezone || receiverTimezone).slice(0, 80),
    slotsJson: JSON.stringify(calResult.slots || []).slice(0, 2000),
    draftMessage: ai.draftMessage.slice(0, 2500),
    summary: ai.summary.slice(0, 320),
    updatedAt: Date.now()
  });

  return res.json({
    ok: true,
    receiverTimezone: calResult.timezone || receiverTimezone,
    slots: calResult.slots,
    draftMessage: ai.draftMessage,
    calendlyError: calResult.error || ''
  });
});

app.post('/api/automation/queue/:itemId/book', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { itemId } = req.params;
  const body = req.body || {};
  const inviteeName = String(body.name || '').trim();
  const inviteeEmail = String(body.email || '').trim();
  const startTime = String(body.startTime || '').trim();
  const requestedTz = String(body.receiverTimezone || '').trim();

  const docRef = adminDb.collection('approvalQueue').doc(itemId);
  const snap = await docRef.get();
  if (!snap.exists) return res.status(404).json({ error: 'Queue item not found' });

  const item = snap.data();
  if (item.ownerId !== caller.uid && item.isShared !== true) {
    return res.status(403).json({ error: 'Forbidden' });
  }

  const account = await getAuthorizedAccount(item.accountId, caller.uid, true);
  if (!account) return res.status(404).json({ error: 'Associated roster account not found' });

  const resolvedProfile = resolveProfileForQueueItem(account, item.profileId || '');
  const receiverTimezone = automation.isValidIanaTimezone(requestedTz)
    ? requestedTz
    : item.receiverTimezone || 'America/New_York';

  const result = await automation.bookCalendlySlot({
    calendlyUrl: resolvedProfile.calendar || account.calendar || '',
    startTime,
    name: inviteeName || item.prospectName,
    email: inviteeEmail || item.prospectEmail || automation.extractEmailFromText(item.conversationText),
    receiverTimezone
  });

  if (!result.ok) {
    return res.status(result.fallbackToPanel ? 422 : 400).json({
      ok: false,
      error: result.error,
      fallbackToPanel: Boolean(result.fallbackToPanel)
    });
  }

  const firstName = String(result.inviteeName || item.prospectName || '').trim().split(/\s+/)[0] || 'there';
  const confirmationDraft = `All set, ${firstName} — just booked ${result.bookedAtLabel} and sent the calendar invite to ${result.inviteeEmail}. Looking forward to chatting then!`;
  const bookingSummary = `Booked on Calendly: ${result.bookedAtLabel} (${result.inviteeEmail})`.slice(0, 320);

  await docRef.update({
    receiverTimezone: result.receiverTimezone.slice(0, 80),
    summary: bookingSummary,
    draftMessage: confirmationDraft.slice(0, 2500),
    updatedAt: Date.now()
  });

  console.log(
    `[automation/book] Booked ${itemId} for ${result.bookedAtLabel} (${result.receiverTimezone}) via ${resolvedProfile.displayName}`
  );

  return res.json({
    ok: true,
    bookedAtLabel: result.bookedAtLabel,
    receiverTimezone: result.receiverTimezone,
    inviteeEmail: result.inviteeEmail,
    draftMessage: confirmationDraft,
    summary: bookingSummary,
    cancelUrl: result.cancelUrl || '',
    rescheduleUrl: result.rescheduleUrl || ''
  });
});

app.post('/api/automation/queue/:itemId/approve', express.json({ limit: '64kb' }), async (req, res) => {
  const caller = await verifyApprovedBearer(req);
  if (!caller.ok) return res.status(caller.status).json({ error: caller.error });

  const { itemId } = req.params;
  const finalMessage = String((req.body && req.body.message) || '').trim();
  if (!finalMessage) {
    return res.status(400).json({ error: 'Message text cannot be empty.' });
  }

  const docRef = adminDb.collection('approvalQueue').doc(itemId);
  const snap = await docRef.get();
  if (!snap.exists) return res.status(404).json({ error: 'Queue item not found' });

  const item = snap.data();
  if (item.ownerId !== caller.uid && item.isShared !== true) {
    return res.status(403).json({ error: 'Forbidden' });
  }

  const account = await getAuthorizedAccount(item.accountId, caller.uid, true);
  if (!account) return res.status(404).json({ error: 'Associated roster account not found' });

  const resolvedProfile = resolveProfileForQueueItem(account, item.profileId || '');

  // 1. Primary send path: direct authenticated Ulinc Livewire sendMessage (identical to clicking Send
  // in Direct chat UI — works for both campaign replies AND regular/imported LinkedIn DMs, and shows
  // up immediately in the chat thread).
  try {
    const sessSnap = await adminDb.collection('ulincSessions').doc(item.accountId).get();
    if (sessSnap.exists) {
      const sessData = sessSnap.data() || {};
      if (sessData.authenticated && sessData.cookiesJson) {
        const rawCookies = JSON.parse(sessData.cookiesJson);
        let ulincAccountId = '';
        const lastUrlMatch = String(sessData.lastUrl || '').match(/\/(\d{5,10})\//);
        if (lastUrlMatch) ulincAccountId = lastUrlMatch[1];

        // Resolve exact numeric Ulinc profile ID for multi-account logins when available
        try {
          const cookieHeader = Object.entries(rawCookies)
            .map(([k, v]) => `${k}=${typeof v === 'string' ? v : v && v.value ? v.value : ''}`)
            .filter((p) => !p.endsWith('='))
            .join('; ');
          const accRes = await fetch(`${ULINC_ORIGIN}/accounts/`, {
            headers: { Cookie: cookieHeader, 'User-Agent': BROWSER_UA, Accept: 'text/html' },
            signal: AbortSignal.timeout(WEBHOOK_TIMEOUT_MS)
          });
          if (accRes.ok) {
            const accHtml = await accRes.text();
            const linked = ulincInboxReader.parseLinkedAccountsFromHtml(accHtml);
            const targetLabel = String(item.accountName || resolvedProfile.displayName || '').toLowerCase();
            const firstToken = targetLabel.split(/[\s(]+/)[0] || '';
            const match =
              linked.find((a) => a.name && targetLabel.includes(a.name.toLowerCase())) ||
              linked.find((a) => a.name && firstToken.length >= 3 && a.name.toLowerCase().includes(firstToken));
            if (match) ulincAccountId = match.accountId;
          }
        } catch (_) {}

        if (ulincAccountId && item.contactId) {
          const dmSend = await ulincInboxReader.sendDirectMessageViaUlinc({
            rawCookies,
            ulincAccountId,
            contactId: item.contactId,
            message: finalMessage
          });
          if (dmSend.ok) {
            await docRef.update({
              draftMessage: finalMessage.slice(0, 2500),
              status: 'sent',
              approvedByEmail: caller.email.slice(0, 320),
              updatedAt: Date.now()
            });
            console.log(
              `[automation/approve] Sent directly via Ulinc Livewire (account=${ulincAccountId}, contact=${item.contactId})`
            );
            return res.json({ ok: true, method: 'direct_chat' });
          }
          console.warn(`[automation/approve] Direct send failed (${dmSend.error}), falling back to webhook`);
        }
      }
    }
  } catch (err) {
    console.warn(`[automation/approve] Direct send error (${err.message}), falling back to webhook`);
  }

  // 2. Fallback send path: Ulinc "Custom message" webhook POST
  if (!resolvedProfile.webhookCustomMessage || !/^https?:\/\//i.test(resolvedProfile.webhookCustomMessage)) {
    return res.status(400).json({
      error: `Direct Ulinc send unavailable and no "Custom message" webhook URL is configured for ${resolvedProfile.displayName}.`
    });
  }

  try {
    const sendRes = await fetch(resolvedProfile.webhookCustomMessage, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify({
        contact_id: item.contactId,
        message: finalMessage
      }),
      signal: AbortSignal.timeout(WEBHOOK_TIMEOUT_MS)
    });

    if (!sendRes.ok) {
      const errTxt = await sendRes.text().catch(() => '');
      return res.status(502).json({
        error: `Ulinc Custom message webhook returned HTTP ${sendRes.status}: ${errTxt.slice(0, 140)}`
      });
    }

    await docRef.update({
      draftMessage: finalMessage.slice(0, 2500),
      status: 'sent',
      approvedByEmail: caller.email.slice(0, 320),
      updatedAt: Date.now()
    });

    return res.json({ ok: true, method: 'webhook' });
  } catch (err) {
    return res.status(502).json({ error: `Failed calling Ulinc webhook: ${err.message}` });
  }
});

// =========================================================================
// Scoped Per-Account Ulinc Reverse Proxy (/u/:accountId/p/*)
// =========================================================================

function readRawRequestBody(req) {
  return new Promise((resolve, reject) => {
    if (req.method === 'GET' || req.method === 'HEAD') {
      return resolve(undefined);
    }
    const chunks = [];
    let size = 0;
    const MAX_BYTES = 15 * 1024 * 1024;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > MAX_BYTES) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(chunks.length > 0 ? Buffer.concat(chunks) : undefined));
    req.on('error', reject);
  });
}

async function handleUlincProxyRequest(req, res, accountId, upstreamPathWithQuery) {
  const caller = await resolveProxyTicketCaller(req);
  if (!caller) {
    return res
      .status(401)
      .send('Session expired or unauthorized. Please sign in with Google in Ulink Viewer and reload.');
  }

  const account = await getAuthorizedAccount(accountId, caller.uid, false);
  if (!account) {
    return res.status(403).send('Forbidden: you do not have access to this Ulinc account.');
  }

  const sessionState = await loadAccountSessionState(accountId, account.ownerId);
  const cleanRel = upstreamPathWithQuery.startsWith('/')
    ? upstreamPathWithQuery
    : `/${upstreamPathWithQuery}`;
  const targetUrl = `${ULINC_ORIGIN}${cleanRel}`;

  try {
    const rawBody = await readRawRequestBody(req);

    // Rewrite browser Referer (/u/:accountId/p/...) back to the real upstream Ulinc page URL
    let upstreamReferer = `${ULINC_ORIGIN}${sessionState.lastUrl || '/'}`;
    if (req.headers.referer) {
      try {
        const refUrl = new URL(req.headers.referer);
        const mountPrefix = `/u/${encodeURIComponent(accountId)}/p`;
        if (refUrl.pathname.startsWith(mountPrefix)) {
          const refRel = refUrl.pathname.slice(mountPrefix.length) || '/';
          upstreamReferer = `${ULINC_ORIGIN}${refRel}${refUrl.search}`;
        }
      } catch (_) {}
    }

    const upstreamHeaders = {
      'User-Agent': BROWSER_UA,
      Accept: req.headers.accept || '*/*',
      'Accept-Language': req.headers['accept-language'] || 'en-US,en;q=0.9',
      Origin: ULINC_ORIGIN,
      Referer: upstreamReferer
    };

    // Forward custom X-* headers (critical for Laravel Livewire's X-Livewire, X-CSRF-TOKEN, X-Requested-With, etc.)
    for (const [hKey, hVal] of Object.entries(req.headers)) {
      const lower = hKey.toLowerCase();
      if (
        lower.startsWith('x-') &&
        !lower.startsWith('x-forwarded-') &&
        !lower.startsWith('x-cloud-') &&
        !lower.startsWith('x-goog-') &&
        hVal !== undefined
      ) {
        upstreamHeaders[hKey] = Array.isArray(hVal) ? hVal.join(', ') : String(hVal);
      }
    }

    const cookieStr = serializeCookieJar(sessionState.jar);
    if (cookieStr) upstreamHeaders.Cookie = cookieStr;
    if (req.headers['content-type']) upstreamHeaders['Content-Type'] = req.headers['content-type'];
    if (sessionState.jar['XSRF-TOKEN'] && !upstreamHeaders['x-xsrf-token'] && !upstreamHeaders['X-XSRF-TOKEN']) {
      try {
        upstreamHeaders['X-XSRF-TOKEN'] = decodeURIComponent(sessionState.jar['XSRF-TOKEN']);
      } catch (_) {}
    }

    const upstreamRes = await fetch(targetUrl, {
      method: req.method,
      redirect: 'manual',
      headers: upstreamHeaders,
      body: rawBody
    });

    const cookiesChanged = mergeSetCookies(sessionState.jar, extractSetCookies(upstreamRes));

    const contentType = String(upstreamRes.headers.get('content-type') || '');
    const isAjaxOrSubresource =
      Boolean(req.headers['x-requested-with']) || req.headers['sec-fetch-dest'] === 'empty';
    if (
      req.method === 'GET' &&
      upstreamRes.status === 200 &&
      contentType.includes('text/html') &&
      !isAjaxOrSubresource &&
      isSafeUlincEntryPath(cleanRel)
    ) {
      sessionState.lastUrl = cleanRel;
      schedulePersistAccountSession(accountId, sessionState);
    } else if (cookiesChanged) {
      schedulePersistAccountSession(accountId, sessionState);
    }

    if (upstreamRes.status >= 300 && upstreamRes.status < 400) {
      const loc = upstreamRes.headers.get('location');
      if (loc) {
        res.status(upstreamRes.status);
        res.setHeader('Location', toProxyPath(accountId, loc));
        res.setHeader('Cache-Control', 'no-store');
        return res.end();
      }
    }

    const blockedHeaders = new Set([
      'content-encoding',
      'content-length',
      'transfer-encoding',
      'connection',
      'keep-alive',
      'set-cookie',
      'x-frame-options',
      'content-security-policy',
      'content-security-policy-report-only',
      'strict-transport-security'
    ]);

    upstreamRes.headers.forEach((val, key) => {
      if (!blockedHeaders.has(key.toLowerCase())) {
        res.setHeader(key, val);
      }
    });
    res.setHeader('Cache-Control', contentType.includes('text/html') ? 'no-store' : 'private, max-age=120');
    res.status(upstreamRes.status);

    if (contentType.includes('text/html')) {
      const html = await upstreamRes.text();
      return res.send(rewriteHtmlForAccount(html, accountId));
    }

    if (contentType.includes('text/css')) {
      const css = await upstreamRes.text();
      return res.send(rewriteCssForAccount(css, accountId));
    }

    const buf = Buffer.from(await upstreamRes.arrayBuffer());
    return res.send(buf);
  } catch (err) {
    console.error(`Proxy error on ${targetUrl}:`, err.message);
    return res.status(502).send(`Upstream error contacting ulinc.co: ${err.message}`);
  }
}

app.all('/u/:accountId/p*', (req, res) => {
  const { accountId } = req.params;
  const mountPrefix = `/u/${req.params.accountId}/p`;
  const rawOriginal = req.originalUrl || req.url || '/';
  const idx = rawOriginal.indexOf('/p');
  const tail = idx !== -1 ? rawOriginal.slice(mountPrefix.length) || '/' : '/';
  handleUlincProxyRequest(req, res, accountId, tail);
});

const publicDir = path.join(__dirname, 'public');
app.use(express.static(publicDir, { index: 'index.html' }));

app.use((req, res, next) => {
  const referer = String(req.headers.referer || '');
  const match = referer.match(/\/u\/([^/?#]+)\/p(?:\/|$)/);
  if (match && !req.path.startsWith('/api/') && !req.path.startsWith('/u/')) {
    const accountId = decodeURIComponent(match[1]);
    return handleUlincProxyRequest(req, res, accountId, req.originalUrl || req.url);
  }
  next();
});

app.get('*', (_req, res) => {
  res.sendFile(path.join(publicDir, 'index.html'));
});

const PORT = Number(process.env.PORT) || 8080;
const HOST = process.env.K_SERVICE ? '0.0.0.0' : '127.0.0.1';

app.listen(PORT, HOST, () => {
  console.log(`Ulink Viewer web server running at http://localhost:${PORT}`);
});
