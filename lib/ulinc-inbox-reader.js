'use strict';

const ULINC_ORIGIN = 'https://ulinc.co';
const BROWSER_UA =
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36';
const INBOX_TIMEOUT_MS = 10000;

function decodeHtmlEntities(str) {
  return String(str || '')
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&')
    .replace(/&#039;/g, "'")
    .replace(/&#x27;/gi, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&nbsp;/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function stripTags(html) {
  return decodeHtmlEntities(String(html || '').replace(/<!--[\s\S]*?-->/g, '').replace(/<[^>]+>/g, ' '));
}

function normalizeCookiesMap(rawCookies) {
  const map = {};
  if (!rawCookies || typeof rawCookies !== 'object') return map;
  for (const [k, v] of Object.entries(rawCookies)) {
    if (!k) continue;
    const val = typeof v === 'string' ? v : v && typeof v.value === 'string' ? v.value : '';
    if (val) map[k] = val;
  }
  return map;
}

function applySetCookies(res, cookiesMap) {
  const list = typeof res.headers.getSetCookie === 'function' ? res.headers.getSetCookie() : [];
  for (const sc of list) {
    const pair = sc.split(';')[0];
    const eq = pair.indexOf('=');
    if (eq > 0) {
      const k = pair.slice(0, eq).trim();
      const v = pair.slice(eq + 1).trim();
      if (k) cookiesMap[k] = v;
    }
  }
}

function buildCookieHeader(cookiesMap) {
  return Object.entries(cookiesMap)
    .map(([k, v]) => `${k}=${v}`)
    .join('; ');
}

/**
 * Extracts linked Ulinc profile numeric IDs & names from /accounts/ HTML.
 */
function parseLinkedAccountsFromHtml(html) {
  const seen = new Map();
  const re = /href="[^"]*\/(\d{5,10})\/[^"]*"[^>]*>([^<]+)<\/a>/gi;
  let m;
  while ((m = re.exec(String(html || ''))) !== null) {
    const accountId = m[1];
    const name = decodeHtmlEntities(m[2]);
    if (!name || name.length > 80 || /settings|tasks|campaigns|billing/i.test(name)) continue;
    if (!seen.has(accountId)) {
      seen.set(accountId, name);
    }
  }
  return Array.from(seen.entries()).map(([accountId, name]) => ({ accountId, name }));
}

/**
 * Parses unread contact rows from https://ulinc.co/inbox (Union Inbox).
 */
function parseUnionInboxUnreadRows(html) {
  const rows = String(html || '').match(/<tr\s+id="ctct_(\d+):(\d+)"[\s\S]*?<\/tr>/gi) || [];
  const unread = [];
  for (const row of rows) {
    const openTag = (row.match(/<tr[^>]*>/i) || [''])[0];
    if (!/\bclass="[^"]*\bunread\b[^"]*"/i.test(openTag)) continue;

    const idMatch = openTag.match(/id="ctct_(\d+):(\d+)"/i);
    if (!idMatch) continue;
    const ulincAccountId = idMatch[1];
    const contactId = idMatch[2];

    const ariaMatch = openTag.match(/aria-label="Open\s+(.+?)\s+from\s+([^"]+)"/i);
    const prospectName = ariaMatch ? decodeHtmlEntities(ariaMatch[1]) : `Contact ${contactId}`;
    const profileName = ariaMatch ? decodeHtmlEntities(ariaMatch[2]) : '';

    const copyMatch = openTag.match(/data-for-copy="([^"]*)"/i);
    const cleanedProfile = copyMatch
      ? decodeHtmlEntities(copyMatch[1]).replace(/\bACo[A-Za-z0-9_-]{20,}\b/g, '').replace(/\s+/g, ' ').trim()
      : '';

    const dateMatch = row.match(/(\d{2}\/\d{2}\/\d{4}\s*@\s*\d{2}:\d{2})/);
    const timestamp = dateMatch ? dateMatch[1] : '';

    unread.push({
      rowKey: `${ulincAccountId}:${contactId}`,
      ulincAccountId,
      contactId,
      prospectName,
      profileName,
      location: cleanedProfile.slice(0, 200),
      prospectProfile: cleanedProfile.slice(0, 400),
      timestamp
    });
  }
  return unread;
}

/**
 * Parses unread contact rows from a per-profile Ulinc page (e.g. https://ulinc.co/6595306/all/).
 */
function parseProfileUnreadRows(html, ulincAccountId, profileName = '') {
  const rows = String(html || '').match(/<tr\s+id="ctct_(\d+)"[\s\S]*?<\/tr>/gi) || [];
  const unread = [];
  for (const row of rows) {
    const openTag = (row.match(/<tr[^>]*>/i) || [''])[0];
    if (!/\bclass="[^"]*\bunread\b[^"]*"/i.test(openTag)) continue;

    const idMatch = openTag.match(/id="ctct_(\d+)"/i);
    if (!idMatch) continue;
    const contactId = idMatch[1];

    const firstMatch = row.match(/data-original-first="([^"]*)"/i);
    const lastMatch = row.match(/data-original-last="([^"]*)"/i);
    const fullName = decodeHtmlEntities(
      [firstMatch ? firstMatch[1] : '', lastMatch ? lastMatch[1] : ''].filter(Boolean).join(' ')
    );

    const copyMatch = openTag.match(/data-for-copy="([^"]*)"/i);
    const cleanedProfile = copyMatch
      ? decodeHtmlEntities(copyMatch[1]).replace(/\bACo[A-Za-z0-9_-]{20,}\b/g, '').replace(/\s+/g, ' ').trim()
      : '';

    const dateMatch = row.match(/(\d{2}\/\d{2}\/\d{4}\s*@\s*\d{2}:\d{2})/);
    const timestamp = dateMatch ? dateMatch[1] : '';

    unread.push({
      rowKey: `${ulincAccountId}:${contactId}`,
      ulincAccountId: String(ulincAccountId),
      contactId,
      prospectName: fullName || `Contact ${contactId}`,
      profileName,
      location: cleanedProfile.slice(0, 200),
      prospectProfile: cleanedProfile.slice(0, 400),
      timestamp
    });
  }
  return unread;
}

/**
 * Extracts chat messages from Livewire union-contact islandFragment HTML.
 * Ulinc renders newest messages first; `class="direct-chat-msg right"` indicates Prospect.
 */
function parseChatMessagesFromFragment(htmlFragment) {
  const src = String(htmlFragment || '');
  const parts = src.split(/<div\s+class="(direct-chat-msg(?:\s+right)?)"[^>]*>/i);
  const messages = [];
  // parts[1] = class, parts[2] = body, parts[3] = class, parts[4] = body ...
  for (let i = 1; i + 1 < parts.length; i += 2) {
    const cls = parts[i] || '';
    const body = parts[i + 1] || '';
    const isProspect = /\bright\b/i.test(cls);

    const nameMatch = body.match(/class="direct-chat-name[^"]*"[^>]*>([\s\S]*?)<\/span>/i);
    const timeMatch = body.match(/class="direct-chat-timestamp[^"]*"[^>]*>([\s\S]*?)<\/span>/i);
    const textMatch = body.match(/class="direct-chat-text[^"]*"[^>]*>([\s\S]*?)<\/div>/i);

    const text = textMatch ? stripTags(textMatch[1]) : '';
    if (!text) continue;

    messages.push({
      sender: isProspect ? 'Prospect' : 'Client',
      name: nameMatch ? stripTags(nameMatch[1]) : isProspect ? 'Prospect' : 'You',
      timestamp: timeMatch ? stripTags(timeMatch[1]) : '',
      text
    });
  }
  return messages;
}

/**
 * Fetches unread messages (both campaign replies AND regular LinkedIn DMs) from an authenticated
 * Ulinc session using Union Inbox + per-profile /all/ pages + Livewire openRow.
 */
async function fetchUnreadInboxMessages({
  rawCookies,
  maxThreads = 5,
  profileAccountIds = [],
  existingKeyCheck = null,
  rowFilter = null
}) {
  const cookiesMap = normalizeCookiesMap(rawCookies);
  if (Object.keys(cookiesMap).length === 0) {
    return { ok: false, expired: true, messages: [], error: 'No Ulinc session cookies stored' };
  }

  try {
    // 1. Load /inbox (Union Inbox) for CSRF, Livewire snapshot, and unread rows across all linked profiles
    const inboxRes = await fetch(`${ULINC_ORIGIN}/inbox`, {
      headers: {
        Cookie: buildCookieHeader(cookiesMap),
        'User-Agent': BROWSER_UA,
        Accept: 'text/html,application/xhtml+xml'
      },
      redirect: 'manual',
      signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
    });
    applySetCookies(inboxRes, cookiesMap);

    if (inboxRes.status >= 300 && inboxRes.status < 400) {
      return { ok: false, expired: true, messages: [], error: 'Ulinc session expired (redirected to login)' };
    }
    if (!inboxRes.ok) {
      return { ok: false, expired: false, messages: [], error: `Ulinc /inbox returned HTTP ${inboxRes.status}` };
    }

    const inboxHtml = await inboxRes.text();
    const lwUri = (inboxHtml.match(/data-update-uri="([^"]+)"/) || [])[1] || '';
    const csrf =
      (inboxHtml.match(/data-csrf="([^"]+)"/) || inboxHtml.match(/name="csrf-token"\s+content="([^"]+)"/) || [])[1] ||
      '';

    const snaps = Array.from(inboxHtml.matchAll(/wire:snapshot="([^"]+)"/g)).map((m) => {
      const raw = decodeHtmlEntities(m[1]);
      try {
        return { raw, obj: JSON.parse(raw) };
      } catch (_) {
        return null;
      }
    }).filter(Boolean);

    const unionSnap = snaps.find((s) => s.obj && s.obj.memo && s.obj.memo.name === 'user.contacts.union-inbox');
    if (!unionSnap || !lwUri || !csrf) {
      return { ok: false, expired: false, messages: [], error: 'Could not find Union Inbox Livewire snapshot' };
    }

    // Collect unread rows from Union Inbox first
    const rowMap = new Map();
    for (const r of parseUnionInboxUnreadRows(inboxHtml)) {
      rowMap.set(r.rowKey, r);
    }

    // Also discover all linked Ulinc accounts from /accounts/ and check their /all/ pages for unread DMs
    // (Ulinc's Union Inbox sometimes omits imported/organic DMs until they appear on /{accountId}/all/)
    const accountsRes = await fetch(`${ULINC_ORIGIN}/accounts/`, {
      headers: {
        Cookie: buildCookieHeader(cookiesMap),
        'User-Agent': BROWSER_UA,
        Accept: 'text/html'
      },
      signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
    });
    applySetCookies(accountsRes, cookiesMap);

    let linkedAccounts = [];
    if (accountsRes.ok) {
      const accHtml = await accountsRes.text();
      linkedAccounts = parseLinkedAccountsFromHtml(accHtml);
    }

    const accountNameById = new Map(linkedAccounts.map((a) => [a.accountId, a.name]));
    const idsToCheck = Array.from(
      new Set([
        ...profileAccountIds.map(String).filter(Boolean),
        ...linkedAccounts.map((a) => a.accountId)
      ])
    ).slice(0, 10);

    for (const ulincAcctId of idsToCheck) {
      const profileName = accountNameById.get(ulincAcctId) || '';
      if (typeof rowFilter === 'function' && profileName && !rowFilter({ ulincAccountId: ulincAcctId, profileName })) {
        continue;
      }
      try {
        const allRes = await fetch(`${ULINC_ORIGIN}/${encodeURIComponent(ulincAcctId)}/all/`, {
          headers: {
            Cookie: buildCookieHeader(cookiesMap),
            'User-Agent': BROWSER_UA,
            Accept: 'text/html'
          },
          signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
        });
        applySetCookies(allRes, cookiesMap);
        if (!allRes.ok) continue;
        const allHtml = await allRes.text();
        const profRows = parseProfileUnreadRows(allHtml, ulincAcctId, profileName);
        for (const r of profRows) {
          if (!rowMap.has(r.rowKey)) {
            rowMap.set(r.rowKey, r);
          }
        }
      } catch (_) {
        // Skip individual profile page failures cleanly
      }
    }

    const unreadRows = Array.from(rowMap.values());
    const results = [];
    const updateUrl = lwUri.startsWith('http') ? lwUri : `${ULINC_ORIGIN}${lwUri}`;
    let currentSnapshotRaw = unionSnap.raw;

    for (const row of unreadRows) {
      if (results.length >= maxThreads) break;

      if (typeof rowFilter === 'function' && !rowFilter(row)) {
        continue;
      }

      if (typeof existingKeyCheck === 'function') {
        const shouldSkip = await existingKeyCheck(row);
        if (shouldSkip) continue;
      }

      try {
        const updRes = await fetch(updateUrl, {
          method: 'POST',
          headers: {
            Cookie: buildCookieHeader(cookiesMap),
            'Content-Type': 'application/json',
            Accept: 'application/json',
            'X-Livewire': 'true',
            Referer: `${ULINC_ORIGIN}/inbox`,
            'User-Agent': BROWSER_UA
          },
          body: JSON.stringify({
            _token: csrf,
            components: [
              {
                snapshot: currentSnapshotRaw,
                updates: {},
                calls: [{ path: '', method: 'openRow', params: [row.rowKey] }]
              }
            ]
          }),
          signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
        });
        applySetCookies(updRes, cookiesMap);

        if (!updRes.ok) continue;
        const updJson = await updRes.json();
        const comp = updJson && updJson.components && updJson.components[0];
        if (!comp) continue;

        if (comp.snapshot) {
          currentSnapshotRaw = comp.snapshot;
        }

        const frag0 = (comp.effects && comp.effects.islandFragments && comp.effects.islandFragments[0]) || '';
        const chatMsgs = parseChatMessagesFromFragment(frag0);
        if (chatMsgs.length === 0) continue;

        // Ulinc lists newest message first; only draft if the latest message is from the Prospect
        const latest = chatMsgs[0];
        if (latest.sender !== 'Prospect') continue;

        const chronological = chatMsgs.slice(0, 12).reverse();
        const conversationText = chronological
          .map((m) => `${m.sender}: ${m.text}`)
          .join('\n');

        results.push({
          contactId: row.contactId,
          rowKey: row.rowKey,
          ulincAccountId: row.ulincAccountId,
          profileName: row.profileName || accountNameById.get(row.ulincAccountId) || '',
          prospectName: row.prospectName,
          location: row.location,
          prospectProfile: row.prospectProfile || row.location || '',
          message: latest.text,
          conversationText,
          timestamp: latest.timestamp || row.timestamp || new Date().toISOString()
        });
      } catch (_) {
        // Continue to next unread row
      }
    }

    return {
      ok: true,
      expired: false,
      unreadCount: unreadRows.length,
      messages: results,
      updatedCookies: cookiesMap
    };
  } catch (err) {
    return { ok: false, expired: false, messages: [], error: err.message };
  }
}

/**
 * Sends a LinkedIn message directly through Ulinc's authenticated Union Inbox contact-panel
 * Livewire component (`sendMessage(text, 'linkedin', null, null)`), matching clicking Send
 * in Ulinc's Direct chat UI so it appears immediately in the chat thread.
 */
async function sendDirectMessageViaUlinc({ rawCookies, ulincAccountId, contactId, message }) {
  const cookiesMap = normalizeCookiesMap(rawCookies);
  if (Object.keys(cookiesMap).length === 0) {
    return { ok: false, expired: true, error: 'No Ulinc session cookies stored' };
  }
  const cleanMsg = String(message || '').trim();
  if (!cleanMsg || !ulincAccountId || !contactId) {
    return { ok: false, expired: false, error: 'Missing ulincAccountId, contactId, or message' };
  }

  try {
    // 1. Load /inbox for CSRF, Livewire update URI, and union-inbox snapshot
    const inboxRes = await fetch(`${ULINC_ORIGIN}/inbox`, {
      headers: {
        Cookie: buildCookieHeader(cookiesMap),
        'User-Agent': BROWSER_UA,
        Accept: 'text/html,application/xhtml+xml'
      },
      redirect: 'manual',
      signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
    });
    applySetCookies(inboxRes, cookiesMap);

    if (inboxRes.status >= 300 && inboxRes.status < 400) {
      return { ok: false, expired: true, error: 'Ulinc session expired (redirected to login)' };
    }
    if (!inboxRes.ok) {
      return { ok: false, expired: false, error: `Ulinc /inbox returned HTTP ${inboxRes.status}` };
    }

    const inboxHtml = await inboxRes.text();
    const lwUri = (inboxHtml.match(/data-update-uri="([^"]+)"/) || [])[1] || '';
    const csrf =
      (inboxHtml.match(/data-csrf="([^"]+)"/) || inboxHtml.match(/name="csrf-token"\s+content="([^"]+)"/) || [])[1] ||
      '';
    const snaps = Array.from(inboxHtml.matchAll(/wire:snapshot="([^"]+)"/g))
      .map((m) => {
        const raw = decodeHtmlEntities(m[1]);
        try {
          return { raw, obj: JSON.parse(raw) };
        } catch (_) {
          return null;
        }
      })
      .filter(Boolean);

    const unionSnap = snaps.find((s) => s.obj && s.obj.memo && s.obj.memo.name === 'user.contacts.union-inbox');
    if (!unionSnap || !lwUri || !csrf) {
      return { ok: false, expired: false, error: 'Could not find Union Inbox Livewire snapshot' };
    }

    const updateUrl = lwUri.startsWith('http') ? lwUri : `${ULINC_ORIGIN}${lwUri}`;
    const rowKey = `${ulincAccountId}:${contactId}`;

    // 2. Call openRow(rowKey) to obtain the contact-panel Livewire snapshot
    const openRes = await fetch(updateUrl, {
      method: 'POST',
      headers: {
        Cookie: buildCookieHeader(cookiesMap),
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'X-Livewire': 'true',
        Referer: `${ULINC_ORIGIN}/inbox`,
        'User-Agent': BROWSER_UA
      },
      body: JSON.stringify({
        _token: csrf,
        components: [
          {
            snapshot: unionSnap.raw,
            updates: {},
            calls: [{ path: '', method: 'openRow', params: [rowKey] }]
          }
        ]
      }),
      signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
    });
    applySetCookies(openRes, cookiesMap);

    if (!openRes.ok) {
      return { ok: false, expired: false, error: `Ulinc openRow returned HTTP ${openRes.status}` };
    }
    const openJson = await openRes.json();
    const frag0 =
      (openJson &&
        openJson.components &&
        openJson.components[0] &&
        openJson.components[0].effects &&
        openJson.components[0].effects.islandFragments &&
        openJson.components[0].effects.islandFragments[0]) ||
      '';

    const panelMatch = frag0.match(/wire:snapshot="([^"]*contact-panel[^"]*)"/i);
    if (!panelMatch) {
      return { ok: false, expired: false, error: 'Could not locate contact-panel Livewire snapshot' };
    }
    const panelSnapshotRaw = decodeHtmlEntities(panelMatch[1]);

    // 3. Call sendMessage(message, 'linkedin', null, null) on contact-panel
    const sendRes = await fetch(updateUrl, {
      method: 'POST',
      headers: {
        Cookie: buildCookieHeader(cookiesMap),
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'X-Livewire': 'true',
        Referer: `${ULINC_ORIGIN}/inbox`,
        'User-Agent': BROWSER_UA
      },
      body: JSON.stringify({
        _token: csrf,
        components: [
          {
            snapshot: panelSnapshotRaw,
            updates: {},
            calls: [{ path: '', method: 'sendMessage', params: [cleanMsg, 'linkedin', null, null] }]
          }
        ]
      }),
      signal: AbortSignal.timeout(INBOX_TIMEOUT_MS)
    });
    applySetCookies(sendRes, cookiesMap);

    if (!sendRes.ok) {
      const errTxt = await sendRes.text().catch(() => '');
      return {
        ok: false,
        expired: false,
        error: `Ulinc sendMessage returned HTTP ${sendRes.status}: ${errTxt.slice(0, 140)}`
      };
    }

    const sendJson = await sendRes.json().catch(() => null);
    const sendComp = sendJson && sendJson.components && sendJson.components[0];
    const retVal = sendComp && sendComp.effects && Array.isArray(sendComp.effects.returns)
      ? sendComp.effects.returns[0]
      : undefined;

    if (retVal === false) {
      return { ok: false, expired: false, error: 'Ulinc rejected sendMessage (returned false)' };
    }

    return { ok: true, expired: false, updatedCookies: cookiesMap };
  } catch (err) {
    return { ok: false, expired: false, error: err.message };
  }
}

module.exports = {
  parseLinkedAccountsFromHtml,
  parseUnionInboxUnreadRows,
  parseProfileUnreadRows,
  parseChatMessagesFromFragment,
  fetchUnreadInboxMessages,
  sendDirectMessageViaUlinc
};
