(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.RosterUtils = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const HEADER_ALIASES = {
    name: [
      'name',
      'full name',
      'fullname',
      'client',
      'client name',
      'user',
      'username',
      'user name',
      'account',
      'account name',
      'owner',
      'rep',
      'member'
    ],
    firstName: ['first name', 'firstname', 'first', 'given name'],
    lastName: ['last name', 'lastname', 'last', 'surname'],
    email: [
      'email',
      'e-mail',
      'email address',
      'login',
      'ulinc email',
      'ulink email',
      'user email',
      'account email',
      'mail',
      'ulinc login'
    ],
    code: [
      'code',
      'password',
      'pass',
      'pwd',
      'passcode',
      'login code',
      'ulinc code',
      'ulink code',
      'ulinc password',
      'ulink password',
      'secret',
      'pin'
    ],
    calendar: [
      'calendar',
      'calendly',
      'calendly link',
      'calendly url',
      'calendar link',
      'calendar url',
      'booking',
      'booking link',
      'booking url',
      'schedule',
      'scheduling link',
      'meeting link',
      'meeting url',
      'cal'
    ],
    tag: ['tag', 'group', 'pod', 'team', 'category', 'label', 'batch'],
    profile: [
      'profile',
      'profile name',
      'linked profile',
      'linkedin profile',
      'linkedin name',
      'sub account',
      'subaccount',
      'sub account name',
      'rep name'
    ],
    webhookNewMessage: [
      'webhook new message',
      'new message webhook',
      'new message url',
      'webhook new',
      'wh new',
      'wh new message',
      'new message'
    ],
    webhookConversation: [
      'webhook conversation',
      'conversation webhook',
      'complete conversation webhook',
      'complete conversation url',
      'conversation url',
      'wh conversation',
      'wh conv',
      'complete conversation'
    ],
    webhookCustomMessage: [
      'webhook custom message',
      'custom message webhook',
      'custom message url',
      'webhook custom',
      'wh custom',
      'wh custom message',
      'custom message'
    ]
  };

  function generateId() {
    if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
      return crypto.randomUUID();
    }
    return 'acct_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 10);
  }

  function simpleHash(str) {
    const input = String(str || '').trim().toLowerCase();
    let h1 = 0xdeadbeef ^ input.length;
    let h2 = 0x41c6ce57 ^ input.length;
    for (let i = 0; i < input.length; i++) {
      const ch = input.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761);
      h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (h2 >>> 0).toString(16).padStart(8, '0') + (h1 >>> 0).toString(16).padStart(8, '0');
  }

  function getPartitionName(account) {
    const keySource = (account && account.email ? account.email : account && account.id ? account.id : 'default')
      .trim()
      .toLowerCase();
    return 'persist:ulinc-' + simpleHash(keySource);
  }

  function looksLikeEmail(val) {
    const s = String(val || '').trim();
    return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(s);
  }

  function looksLikeUrl(val) {
    const s = String(val || '').trim().toLowerCase();
    if (!s || s.includes(' ') || s.includes('@')) return false;
    return (
      s.startsWith('http://') ||
      s.startsWith('https://') ||
      s.includes('calendly.com/') ||
      s.includes('cal.com/') ||
      s.includes('hubspot.com/meetings/') ||
      s.includes('meetings.hubspot.com/') ||
      s.includes('savvycal.com/') ||
      s.includes('chilipiper.com/') ||
      /^[a-z0-9.-]+\.[a-z]{2,}\/\S+/i.test(s)
    );
  }

  function normalizeCalendarUrl(raw) {
    const trimmed = String(raw || '').trim();
    if (!trimmed) return '';
    if (/^https?:\/\//i.test(trimmed)) {
      return trimmed;
    }
    if (/^[a-z0-9.-]+\.[a-z]{2,}(\/.*)?$/i.test(trimmed)) {
      return 'https://' + trimmed;
    }
    return trimmed;
  }

  function buildPrefilledCalendarUrl(rawUrl, options = {}) {
    const normalized = normalizeCalendarUrl(rawUrl);
    if (!normalized) return '';
    try {
      const url = new URL(normalized);
      const host = url.hostname.toLowerCase();
      const name = String(options.prospectName || '').trim();
      const email = String(options.prospectEmail || '').trim();

      if (host.includes('calendly.com')) {
        if (options.cleanBanner !== false && !url.searchParams.has('hide_gdpr_banner')) {
          url.searchParams.set('hide_gdpr_banner', '1');
        }
      }

      if (name) {
        url.searchParams.set('name', name);
        if (host.includes('hubspot.com')) {
          const parts = name.split(/\s+/);
          url.searchParams.set('firstName', parts[0] || '');
          if (parts.length > 1) {
            url.searchParams.set('lastName', parts.slice(1).join(' '));
          }
        }
      }

      if (email) {
        url.searchParams.set('email', email);
      }

      return url.toString();
    } catch (_) {
      return normalized;
    }
  }

  function parseSmartProspectInput(raw) {
    const text = String(raw || '').trim();
    if (!text) return { name: '', email: '' };

    // Handle "Sarah Jenkins <sarah@acme.com>"
    const angleMatch = text.match(/^([^<]+)<([^\s@>]+@[^\s@>]+\.[^\s@>]+)>$/);
    if (angleMatch) {
      return {
        name: angleMatch[1].trim().replace(/^["']|["']$/g, ''),
        email: angleMatch[2].trim()
      };
    }

    // Handle tab/comma/space containing an email token
    const emailMatch = text.match(/([^\s@,<>"']+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
    if (emailMatch) {
      const email = emailMatch[1].trim();
      const remainder = text
        .replace(emailMatch[0], ' ')
        .replace(/[<>,|\t]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
      return {
        name: remainder,
        email
      };
    }

    return { name: text, email: '' };
  }

  function detectDelimiter(text) {
    const lines = String(text || '')
      .split(/\r?\n/)
      .filter((l) => l.trim().length > 0)
      .slice(0, 5);
    if (lines.length === 0) return ',';

    const candidates = ['\t', ',', ';', '|'];
    let bestDelim = ',';
    let bestScore = -1;

    for (const delim of candidates) {
      const counts = lines.map((line) => {
        let count = 0;
        let inQuotes = false;
        for (let i = 0; i < line.length; i++) {
          const ch = line[i];
          if (ch === '"') {
            inQuotes = !inQuotes;
          } else if (!inQuotes && ch === delim) {
            count++;
          }
        }
        return count;
      });
      const minCount = Math.min(...counts);
      const total = counts.reduce((a, b) => a + b, 0);
      // Prefer consistent non-zero column splits, favoring Tab for spreadsheet paste
      if (total > 0) {
        const consistencyBonus = minCount > 0 ? 100 : 0;
        const tabBonus = delim === '\t' && minCount > 0 ? 15 : 0;
        const score = consistencyBonus + total + tabBonus;
        if (score > bestScore) {
          bestScore = score;
          bestDelim = delim;
        }
      }
    }

    return bestDelim;
  }

  function parseDelimitedText(text, explicitDelimiter) {
    const cleaned = String(text || '').replace(/^\uFEFF/, '');
    if (!cleaned.trim()) return [];
    const delimiter = explicitDelimiter || detectDelimiter(cleaned);

    const rows = [];
    let currentRow = [];
    let currentField = '';
    let inQuotes = false;

    for (let i = 0; i < cleaned.length; i++) {
      const ch = cleaned[i];
      const next = cleaned[i + 1];

      if (inQuotes) {
        if (ch === '"' && next === '"') {
          currentField += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          currentField += ch;
        }
      } else {
        if (ch === '"' && currentField.length === 0) {
          inQuotes = true;
        } else if (ch === delimiter) {
          currentRow.push(currentField);
          currentField = '';
        } else if (ch === '\r' && next === '\n') {
          currentRow.push(currentField);
          rows.push(currentRow);
          currentRow = [];
          currentField = '';
          i++;
        } else if (ch === '\n' || ch === '\r') {
          currentRow.push(currentField);
          rows.push(currentRow);
          currentRow = [];
          currentField = '';
        } else {
          currentField += ch;
        }
      }
    }

    if (currentField.length > 0 || currentRow.length > 0) {
      currentRow.push(currentField);
      rows.push(currentRow);
    }

    return rows.filter((row) => row.some((cell) => String(cell || '').trim().length > 0));
  }

  function normalizeHeaderToken(cell) {
    return String(cell || '')
      .trim()
      .toLowerCase()
      .replace(/[_-]+/g, ' ')
      .replace(/[^\w\s]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function matchHeaderRole(cell) {
    const token = normalizeHeaderToken(cell);
    if (!token) return null;
    for (const [role, aliases] of Object.entries(HEADER_ALIASES)) {
      if (aliases.includes(token)) {
        return role;
      }
    }
    if (token.includes('new message') || (token.includes('webhook') && token.includes('new'))) {
      return 'webhookNewMessage';
    }
    if (token.includes('complete conversation') || (token.includes('webhook') && token.includes('conv'))) {
      return 'webhookConversation';
    }
    if (token.includes('custom message') || (token.includes('webhook') && token.includes('custom'))) {
      return 'webhookCustomMessage';
    }
    if (token.includes('profile') || token.includes('sub account') || token.includes('subaccount')) {
      return 'profile';
    }
    if (token.includes('calendly') || token.includes('calendar') || token.includes('booking')) {
      return 'calendar';
    }
    if (token.includes('email') || token.includes('e mail')) {
      return 'email';
    }
    if (token.includes('password') || token.includes('passcode') || token === 'code') {
      return 'code';
    }
    if (token.includes('name')) {
      return 'name';
    }
    return null;
  }

  function inferColumnsFromMatrix(rows) {
    if (!Array.isArray(rows) || rows.length === 0) {
      return { hasHeader: false, mapping: { name: 0, email: 1, code: 2, calendar: 3, tag: -1 } };
    }

    const firstRow = rows[0].map((c) => String(c ?? '').trim());
    const firstRowHasDataSignals = firstRow.some((cell) => looksLikeEmail(cell) || looksLikeUrl(cell));

    const headerMatches = firstRow.map(matchHeaderRole);
    const matchedCount = headerMatches.filter(Boolean).length;
    const hasHeader = !firstRowHasDataSignals && matchedCount >= 2;

    const mapping = {
      name: -1,
      firstName: -1,
      lastName: -1,
      email: -1,
      code: -1,
      calendar: -1,
      tag: -1,
      profile: -1,
      webhookNewMessage: -1,
      webhookConversation: -1,
      webhookCustomMessage: -1
    };

    if (hasHeader) {
      headerMatches.forEach((role, idx) => {
        if (role && mapping[role] === -1) {
          mapping[role] = idx;
        }
      });
    }

    // Inspect sample data rows to fill any unmapped columns
    const sampleRows = rows.slice(hasHeader ? 1 : 0, (hasHeader ? 1 : 0) + 15);
    const colCount = Math.max(...rows.slice(0, 15).map((r) => r.length), 0);
    const usedCols = new Set(Object.values(mapping).filter((idx) => idx >= 0));

    if (sampleRows.length > 0) {
      // Detect email column by @ pattern if still missing
      if (mapping.email === -1) {
        let bestCol = -1;
        let bestHits = 0;
        for (let c = 0; c < colCount; c++) {
          if (usedCols.has(c)) continue;
          const hits = sampleRows.filter((r) => looksLikeEmail(r[c])).length;
          if (hits > bestHits) {
            bestHits = hits;
            bestCol = c;
          }
        }
        if (bestCol !== -1) {
          mapping.email = bestCol;
          usedCols.add(bestCol);
        }
      }

      // Detect calendar column by URL pattern if still missing
      if (mapping.calendar === -1) {
        let bestCol = -1;
        let bestHits = 0;
        for (let c = 0; c < colCount; c++) {
          if (usedCols.has(c)) continue;
          const hits = sampleRows.filter((r) => looksLikeUrl(r[c])).length;
          if (hits > bestHits) {
            bestHits = hits;
            bestCol = c;
          }
        }
        if (bestCol !== -1) {
          mapping.calendar = bestCol;
          usedCols.add(bestCol);
        }
      }
    }

    // Fallback positional assignment for standard [Name, Email, Code, Calendar, Tag]
    const remainingCols = [];
    for (let c = 0; c < colCount; c++) {
      if (!usedCols.has(c)) remainingCols.push(c);
    }

    if (mapping.name === -1 && mapping.firstName === -1 && remainingCols.length > 0) {
      mapping.name = remainingCols.shift();
      usedCols.add(mapping.name);
    }
    if (mapping.email === -1 && remainingCols.length > 0) {
      mapping.email = remainingCols.shift();
      usedCols.add(mapping.email);
    }
    if (mapping.code === -1 && remainingCols.length > 0) {
      mapping.code = remainingCols.shift();
      usedCols.add(mapping.code);
    }
    if (mapping.calendar === -1 && remainingCols.length > 0) {
      mapping.calendar = remainingCols.shift();
      usedCols.add(mapping.calendar);
    }
    if (mapping.tag === -1 && hasHeader) {
      // Only auto-assign tag when explicitly matched in header
      mapping.tag = -1;
    }

    return { hasHeader, mapping };
  }

  function rowsToAccounts(rows) {
    if (!Array.isArray(rows) || rows.length === 0) {
      return { accounts: [], skipped: 0, hasHeader: false, mapping: {} };
    }

    const { hasHeader, mapping } = inferColumnsFromMatrix(rows);
    const dataRows = hasHeader ? rows.slice(1) : rows;
    const accounts = [];
    let skipped = 0;

    for (const row of dataRows) {
      const getCell = (idx) => (idx >= 0 && idx < row.length ? String(row[idx] ?? '').trim() : '');

      let name = getCell(mapping.name);
      if (!name && (mapping.firstName >= 0 || mapping.lastName >= 0)) {
        name = [getCell(mapping.firstName), getCell(mapping.lastName)].filter(Boolean).join(' ').trim();
      }
      const email = getCell(mapping.email);
      const code = getCell(mapping.code);
      const calendar = normalizeCalendarUrl(getCell(mapping.calendar));
      const tag = getCell(mapping.tag);
      const profile = getCell(mapping.profile);
      const webhookNewMessage = getCell(mapping.webhookNewMessage);
      const webhookConversation = getCell(mapping.webhookConversation);
      const webhookCustomMessage = getCell(mapping.webhookCustomMessage);

      if (!name && !email && !code && !calendar && !profile && !webhookNewMessage) {
        continue;
      }

      // Derive display name from email local-part if Name cell was left blank
      if (!name && email) {
        const local = email.split('@')[0] || 'Account';
        name = local
          .replace(/[._-]+/g, ' ')
          .replace(/\b\w/g, (ch) => ch.toUpperCase())
          .trim();
      }

      if (!email && !name) {
        skipped++;
        continue;
      }

      accounts.push({
        id: generateId(),
        name: name || 'Unnamed Account',
        email,
        code,
        calendar,
        tag,
        profile,
        webhookNewMessage,
        webhookConversation,
        webhookCustomMessage,
        active: true
      });
    }

    const grouped = groupAccountsByEmail(accounts);
    return { accounts: grouped, skipped, hasHeader, mapping };
  }

  function mergeLinkedProfiles(existingList, incomingList) {
    const result = Array.isArray(existingList) ? existingList.map((p) => ({ ...p })) : [];
    const indexByName = new Map();
    result.forEach((p, idx) => {
      const k = String(p.name || '').trim().toLowerCase();
      if (k) indexByName.set(k, idx);
    });

    for (const raw of incomingList || []) {
      const name = String(raw.name || '').trim();
      if (!name && !raw.webhookNewMessage && !raw.calendar) continue;
      const key = name.toLowerCase();
      const cal = normalizeCalendarUrl(raw.calendar || '');
      if (key && indexByName.has(key)) {
        const idx = indexByName.get(key);
        const cur = result[idx];
        result[idx] = {
          ...cur,
          name: name || cur.name,
          calendar: cal || cur.calendar || '',
          webhookNewMessage: raw.webhookNewMessage || cur.webhookNewMessage || '',
          webhookConversation: raw.webhookConversation || cur.webhookConversation || '',
          webhookCustomMessage: raw.webhookCustomMessage || cur.webhookCustomMessage || ''
        };
      } else {
        const fresh = {
          id: raw.id || 'lp_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 6),
          name: name || `Profile ${result.length + 1}`,
          calendar: cal,
          webhookNewMessage: String(raw.webhookNewMessage || '').trim(),
          webhookConversation: String(raw.webhookConversation || '').trim(),
          webhookCustomMessage: String(raw.webhookCustomMessage || '').trim()
        };
        if (key) indexByName.set(key, result.length);
        result.push(fresh);
      }
    }

    return result;
  }

  /**
   * Groups parsed rows sharing the same Ulinc login email into a single Roster account
   * with linkedProfiles attached (so multi-profile spreadsheets don't overwrite each other).
   * Single-row accounts without a `profile` column remain normal single-profile entries.
   */
  function groupAccountsByEmail(rows) {
    const byEmail = new Map();
    const order = [];

    for (const row of rows || []) {
      const emailKey = String(row.email || '').trim().toLowerCase();
      if (!emailKey) {
        order.push({ key: null, rows: [row] });
        continue;
      }
      if (!byEmail.has(emailKey)) {
        const entry = { key: emailKey, rows: [] };
        byEmail.set(emailKey, entry);
        order.push(entry);
      }
      byEmail.get(emailKey).rows.push(row);
    }

    const grouped = [];
    for (const entry of order) {
      const list = entry.rows;
      const first = list[0];
      const hasExplicitProfile = list.some((r) => Boolean(r.profile));

      if (list.length === 1 && !hasExplicitProfile) {
        grouped.push({
          id: first.id || generateId(),
          name: first.name,
          email: first.email,
          code: first.code,
          calendar: first.calendar,
          tag: first.tag,
          webhookNewMessage: first.webhookNewMessage || '',
          webhookConversation: first.webhookConversation || '',
          webhookCustomMessage: first.webhookCustomMessage || '',
          linkedProfiles: [],
          active: true
        });
        continue;
      }

      const parentName = first.name || (first.email ? first.email.split('@')[0] : 'Account');
      const code = list.find((r) => r.code)?.code || '';
      const tag = list.find((r) => r.tag)?.tag || '';
      const linked = mergeLinkedProfiles(
        [],
        list.map((r) => ({
          name: r.profile || r.name,
          calendar: r.calendar || '',
          webhookNewMessage: r.webhookNewMessage || '',
          webhookConversation: r.webhookConversation || '',
          webhookCustomMessage: r.webhookCustomMessage || ''
        }))
      );

      grouped.push({
        id: first.id || generateId(),
        name: parentName,
        email: first.email,
        code,
        calendar: first.calendar || (linked[0] && linked[0].calendar) || '',
        tag,
        webhookNewMessage: '',
        webhookConversation: '',
        webhookCustomMessage: '',
        linkedProfiles: linked,
        active: true
      });
    }

    return grouped;
  }

  /**
   * Parses CSV/TSV text pasted into the Webhooks modal's Bulk Paste Linked Profiles box.
   * Supports optional header row and columns: Name, Calendly, New Message Webhook, Conversation Webhook, Custom Message Webhook.
   */
  function parseLinkedProfilesText(text) {
    const rows = parseDelimitedText(text);
    if (rows.length === 0) return [];

    const firstRow = rows[0].map((c) => String(c ?? '').trim());
    const hasDataSignals = firstRow.some((cell) => looksLikeUrl(cell));
    const roles = firstRow.map(matchHeaderRole);
    const hasHeader = !hasDataSignals && roles.filter(Boolean).length >= 2;

    const map = {
      name: -1,
      calendar: -1,
      webhookNewMessage: -1,
      webhookConversation: -1,
      webhookCustomMessage: -1
    };

    if (hasHeader) {
      roles.forEach((role, idx) => {
        if (role === 'profile' || (role === 'name' && map.name === -1)) map.name = idx;
        else if (role === 'calendar' && map.calendar === -1) map.calendar = idx;
        else if (role === 'webhookNewMessage' && map.webhookNewMessage === -1) map.webhookNewMessage = idx;
        else if (role === 'webhookConversation' && map.webhookConversation === -1) map.webhookConversation = idx;
        else if (role === 'webhookCustomMessage' && map.webhookCustomMessage === -1) map.webhookCustomMessage = idx;
      });
    } else {
      // Positional fallback: Name, Calendly, New Message WH, Conversation WH, Custom Message WH
      map.name = 0;
      map.calendar = 1;
      map.webhookNewMessage = 2;
      map.webhookConversation = 3;
      map.webhookCustomMessage = 4;
    }

    const dataRows = hasHeader ? rows.slice(1) : rows;
    const rawProfiles = [];
    for (const row of dataRows) {
      const getCell = (idx) => (idx >= 0 && idx < row.length ? String(row[idx] ?? '').trim() : '');
      const name = getCell(map.name);
      const calendar = normalizeCalendarUrl(getCell(map.calendar));
      const webhookNewMessage = getCell(map.webhookNewMessage);
      const webhookConversation = getCell(map.webhookConversation);
      const webhookCustomMessage = getCell(map.webhookCustomMessage);
      if (!name && !calendar && !webhookNewMessage && !webhookConversation && !webhookCustomMessage) continue;
      rawProfiles.push({
        name: name || `Profile ${rawProfiles.length + 1}`,
        calendar,
        webhookNewMessage,
        webhookConversation,
        webhookCustomMessage
      });
    }

    return mergeLinkedProfiles([], rawProfiles);
  }

  function parseTextToAccounts(text) {
    const rows = parseDelimitedText(text);
    return rowsToAccounts(rows);
  }

  function mergeRoster(existingAccounts, incomingAccounts) {
    const result = Array.isArray(existingAccounts) ? existingAccounts.map((a) => ({ ...a })) : [];
    const indexByEmail = new Map();

    result.forEach((acct, idx) => {
      const key = String(acct.email || '').trim().toLowerCase();
      if (key) indexByEmail.set(key, idx);
    });

    let added = 0;
    let updated = 0;

    for (const incoming of incomingAccounts || []) {
      const emailKey = String(incoming.email || '').trim().toLowerCase();
      if (emailKey && indexByEmail.has(emailKey)) {
        const idx = indexByEmail.get(emailKey);
        const current = result[idx];
        result[idx] = {
          ...current,
          name: incoming.name || current.name,
          email: incoming.email || current.email,
          code: incoming.code !== '' ? incoming.code : current.code,
          calendar: incoming.calendar !== '' ? incoming.calendar : current.calendar,
          tag: incoming.tag || current.tag || '',
          active: true
        };
        updated++;
      } else {
        const fresh = {
          id: incoming.id || generateId(),
          name: incoming.name || 'Unnamed Account',
          email: incoming.email || '',
          code: incoming.code || '',
          calendar: normalizeCalendarUrl(incoming.calendar || ''),
          tag: incoming.tag || '',
          active: incoming.active !== false
        };
        if (emailKey) {
          indexByEmail.set(emailKey, result.length);
        }
        result.push(fresh);
        added++;
      }
    }

    return { roster: result, added, updated };
  }

  function accountsToCsv(accounts) {
    const escapeCell = (val) => {
      const str = String(val ?? '');
      if (/[",\r\n]/.test(str)) {
        return '"' + str.replace(/"/g, '""') + '"';
      }
      return str;
    };
    const header = ['Name', 'Email', 'Code', 'Calendar', 'Tag'];
    const lines = [header.join(',')];
    for (const acct of accounts || []) {
      lines.push(
        [
          escapeCell(acct.name),
          escapeCell(acct.email),
          escapeCell(acct.code),
          escapeCell(acct.calendar),
          escapeCell(acct.tag || '')
        ].join(',')
      );
    }
    return lines.join('\n');
  }

  function expandSnippet(template, context = {}) {
    const clientName = String(context.name || '').trim();
    const clientFirst = clientName.split(/\s+/)[0] || '';
    const prospectName = String(context.prospectName || '').trim();
    const prospectFirst = prospectName.split(/\s+/)[0] || 'there';
    const calendly = String(context.calendar || '').trim();

    const vars = {
      name: clientName,
      client_name: clientName,
      first_name: clientFirst,
      client_first_name: clientFirst,
      email: String(context.email || '').trim(),
      calendly,
      calendar: calendly,
      prospect_name: prospectName || 'there',
      prospect_first_name: prospectFirst,
      prospect_email: String(context.prospectEmail || '').trim()
    };

    return String(template || '').replace(/\{([a-zA-Z0-9_]+)\}/g, (full, key) => {
      const normalized = key.toLowerCase();
      return Object.prototype.hasOwnProperty.call(vars, normalized) ? vars[normalized] : full;
    });
  }

  return {
    HEADER_ALIASES,
    generateId,
    simpleHash,
    getPartitionName,
    looksLikeEmail,
    looksLikeUrl,
    normalizeCalendarUrl,
    buildPrefilledCalendarUrl,
    parseSmartProspectInput,
    detectDelimiter,
    parseDelimitedText,
    inferColumnsFromMatrix,
    rowsToAccounts,
    groupAccountsByEmail,
    mergeLinkedProfiles,
    parseLinkedProfilesText,
    parseTextToAccounts,
    mergeRoster,
    accountsToCsv,
    expandSnippet
  };
});
