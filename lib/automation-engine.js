'use strict';

const BROWSER_UA =
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36';

const LOCATION_TIMEZONE_RULES = [
  // US & Canada Eastern
  {
    tz: 'America/New_York',
    re: /\b(new york|ny|nyc|boston|massachusetts|ma|philadelphia|pennsylvania|pa|miami|orlando|tampa|florida|fl|atlanta|georgia|ga|charlotte|raleigh|north carolina|nc|virginia|va|washington,?\s*d\.?c\.?|maryland|md|new jersey|nj|connecticut|ct|ohio|oh|michigan|mi|detroit|indiana|in|south carolina|sc|maine|vermont|new hampshire|rhode island|delaware|west virginia|kentucky)\b/i
  },
  {
    tz: 'America/Toronto',
    re: /\b(toronto|ottawa|montreal|quebec|ontario|on|qc|halifax|nova scotia)\b/i
  },
  // US & Canada Central
  {
    tz: 'America/Chicago',
    re: /\b(chicago|illinois|il|dallas|houston|austin|san antonio|texas|tx|minneapolis|minnesota|mn|nashville|memphis|tennessee|tn|st\.?\s*louis|kansas city|missouri|mo|wisconsin|wi|milwaukee|iowa|ia|louisiana|new orleans|la|oklahoma|ok|nebraska|ne|kansas|ks|arkansas|ar|alabama|al|mississippi|ms|winnipeg|manitoba)\b/i
  },
  // Arizona (no DST)
  {
    tz: 'America/Phoenix',
    re: /\b(phoenix|scottsdale|tucson|mesa|tempe|arizona|az)\b/i
  },
  // US & Canada Mountain
  {
    tz: 'America/Denver',
    re: /\b(denver|boulder|colorado|co|salt lake|utah|ut|albuquerque|new mexico|nm|boise|idaho|id|montana|mt|wyoming|wy|calgary|edmonton|alberta|ab)\b/i
  },
  // US & Canada Pacific
  {
    tz: 'America/Los_Angeles',
    re: /\b(los angeles|san francisco|san diego|san jose|silicon valley|bay area|sacramento|california|ca|seattle|bellevue|washington|wa|portland|oregon|or|las vegas|reno|nevada|nv)\b/i
  },
  {
    tz: 'America/Vancouver',
    re: /\b(vancouver|victoria|british columbia|bc)\b/i
  },
  // UK & Europe & Australia
  { tz: 'Europe/London', re: /\b(london|manchester|birmingham|edinburgh|united kingdom|uk|england|scotland|wales)\b/i },
  { tz: 'Europe/Dublin', re: /\b(dublin|ireland)\b/i },
  { tz: 'Europe/Berlin', re: /\b(berlin|munich|frankfurt|hamburg|germany|amsterdam|netherlands|paris|france|madrid|barcelona|spain|rome|milan|italy|zurich|switzerland|vienna|austria|brussels|belgium|stockholm|sweden)\b/i },
  { tz: 'Australia/Sydney', re: /\b(sydney|melbourne|brisbane|australia)\b/i }
];

function isValidIanaTimezone(tz) {
  if (!tz || typeof tz !== 'string') return false;
  try {
    Intl.DateTimeFormat('en-US', { timeZone: tz.trim() });
    return true;
  } catch (_) {
    return false;
  }
}

function inferReceiverTimezone(hints = {}) {
  if (hints.explicitTimezone && isValidIanaTimezone(hints.explicitTimezone)) {
    return hints.explicitTimezone.trim();
  }

  const combinedText = [
    hints.location,
    hints.city,
    hints.state,
    hints.country,
    hints.messageText
  ]
    .filter(Boolean)
    .join(' ');

  if (combinedText) {
    // Direct timezone abbreviations mentioned in message text
    if (/\b(est|edt|eastern)\b/i.test(combinedText)) return 'America/New_York';
    if (/\b(cst|cdt|central)\b/i.test(combinedText)) return 'America/Chicago';
    if (/\b(mst|mdt|mountain)\b/i.test(combinedText)) return 'America/Denver';
    if (/\b(pst|pdt|pacific)\b/i.test(combinedText)) return 'America/Los_Angeles';
    if (/\b(gmt|bst)\b/i.test(combinedText)) return 'Europe/London';
    if (/\b(cet|cest)\b/i.test(combinedText)) return 'Europe/Berlin';

    for (const rule of LOCATION_TIMEZONE_RULES) {
      if (rule.re.test(combinedText)) {
        return rule.tz;
      }
    }
  }

  if (hints.fallbackTimezone && isValidIanaTimezone(hints.fallbackTimezone)) {
    return hints.fallbackTimezone.trim();
  }

  return 'America/New_York';
}

function formatSlotForTimezone(isoString, timeZone) {
  const tz = isValidIanaTimezone(timeZone) ? timeZone : 'America/New_York';
  const date = new Date(isoString);
  if (Number.isNaN(date.getTime())) return String(isoString || '');

  const dayPart = new Intl.DateTimeFormat('en-US', {
    timeZone: tz,
    weekday: 'long',
    month: 'short',
    day: 'numeric'
  }).format(date);

  const timePart = new Intl.DateTimeFormat('en-US', {
    timeZone: tz,
    hour: 'numeric',
    minute: '2-digit',
    hour12: true,
    timeZoneName: 'short'
  }).format(date);

  return `${dayPart} at ${timePart}`;
}

function getLocalHourInTimezone(isoString, timeZone) {
  try {
    const parts = new Intl.DateTimeFormat('en-US', {
      timeZone,
      hour: 'numeric',
      hour12: false
    }).formatToParts(new Date(isoString));
    const hourPart = parts.find((p) => p.type === 'hour');
    return hourPart ? Number(hourPart.value) : 12;
  } catch (_) {
    return 12;
  }
}

function formatDateYmd(date) {
  return date.toISOString().slice(0, 10);
}

const CALENDLY_TIMEOUT_MS = 10000;
const OPENROUTER_TIMEOUT_MS = 15000;

const WEEKDAY_NAMES = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];

function getWeekdayNameInTimezone(isoString, timeZone) {
  try {
    return new Intl.DateTimeFormat('en-US', {
      timeZone,
      weekday: 'long'
    })
      .format(new Date(isoString))
      .toLowerCase();
  } catch (_) {
    return '';
  }
}

/**
 * Extracts a requested weekday (e.g. "thursday") from a prospect's message while ignoring
 * days they explicitly say they cannot do (e.g. "can't do wednesday, how about thursday?").
 */
function inferRequestedWeekday(text) {
  const s = String(text || '').toLowerCase();
  if (!s) return '';

  // Remove negated weekday phrases like "can't do wednesday", "not available monday", "skip tuesday"
  const cleaned = s.replace(
    /\b(?:can'?t|cannot|won'?t|don'?t|unable|unavailable|not\s+available|not\s+free|busy|skip|except|no)\s+(?:do|make|on|for|this|next)?\s*(sunday|monday|tuesday|wednesday|thursday|friday|saturday)\b/gi,
    ' '
  );

  // Prefer explicit request phrases first ("do thursday", "how about friday", "on thursday")
  const explicitMatch = cleaned.match(
    /\b(?:do|try|make|on|for|about|prefer|reschedule\s+(?:to|for)|move\s+(?:to|for))\s+(?:this\s+|next\s+)?(sunday|monday|tuesday|wednesday|thursday|friday|saturday)\b/i
  );
  if (explicitMatch) return explicitMatch[1].toLowerCase();

  // Otherwise return the last remaining weekday mentioned in the cleaned message
  const allMatches = Array.from(
    cleaned.matchAll(/\b(sunday|monday|tuesday|wednesday|thursday|friday|saturday)\b/gi)
  ).map((m) => m[1].toLowerCase());
  return allMatches.length > 0 ? allMatches[allMatches.length - 1] : '';
}

function pickTwoSlotsFromDays(availableDays, effectiveTz, preferredWeekday = '') {
  const chosenSlots = [];
  const wantDay = String(preferredWeekday || '').trim().toLowerCase();

  // Helper to pick a friendly daytime slot (9am-5pm in receiver's timezone) from a day's spots
  const pickFriendlySpot = (spots, preferAfternoon, excludeStart = '') => {
    const filtered = excludeStart ? spots.filter((s) => s.start_time !== excludeStart) : spots;
    const daytime = filtered.filter((s) => {
      const hr = getLocalHourInTimezone(s.start_time, effectiveTz);
      return hr >= 9 && hr <= 17;
    });
    const pool = daytime.length > 0 ? daytime : filtered;
    if (pool.length === 0) return null;
    if (preferAfternoon) {
      const afternoon = pool.find((s) => getLocalHourInTimezone(s.start_time, effectiveTz) >= 13);
      if (afternoon) return afternoon;
    }
    return pool[0];
  };

  // If the prospect asked for a specific day (e.g. "thursday"), prioritize 2 slots ON THAT DAY
  let targetDays = availableDays;
  if (wantDay && WEEKDAY_NAMES.includes(wantDay)) {
    const matchingDays = availableDays.filter((d) => {
      const firstSpot = d && Array.isArray(d.spots) && d.spots[0];
      return firstSpot && getWeekdayNameInTimezone(firstSpot.start_time, effectiveTz) === wantDay;
    });
    if (matchingDays.length > 0) {
      targetDays = matchingDays;
    }
  }

  if (targetDays.length >= 2 && (!wantDay || targetDays === availableDays)) {
    const spot1 = pickFriendlySpot(targetDays[0].spots, false);
    const spot2 = pickFriendlySpot(targetDays[1].spots, true);
    if (spot1) {
      chosenSlots.push({
        startTime: spot1.start_time,
        label: formatSlotForTimezone(spot1.start_time, effectiveTz)
      });
    }
    if (spot2) {
      chosenSlots.push({
        startTime: spot2.start_time,
        label: formatSlotForTimezone(spot2.start_time, effectiveTz)
      });
    }
  } else if (targetDays.length >= 1) {
    const spots = targetDays[0].spots;
    const first = pickFriendlySpot(spots, false);
    if (first) {
      chosenSlots.push({
        startTime: first.start_time,
        label: formatSlotForTimezone(first.start_time, effectiveTz)
      });
    }
    const second = pickFriendlySpot(spots, true, first ? first.start_time : '');
    if (second) {
      chosenSlots.push({
        startTime: second.start_time,
        label: formatSlotForTimezone(second.start_time, effectiveTz)
      });
    }
  }

  return chosenSlots;
}

/**
 * Resolves a public Calendly URL (e.g. https://calendly.com/user/30min or https://calendly.com/user)
 * to its public event type UUID and fetches 2 real open timeslots formatted in the receiver's timezone.
 */
async function fetchCalendlyTwoSlots(calendlyUrl, receiverTimezone, cache = null, preferredWeekday = '') {
  const rawUrl = String(calendlyUrl || '').trim();
  if (!rawUrl) {
    return { ok: false, slots: [], timezone: receiverTimezone || 'America/New_York', error: 'No Calendly URL configured' };
  }

  const normalized = /^https?:\/\//i.test(rawUrl) ? rawUrl : `https://${rawUrl}`;
  let parsed;
  try {
    parsed = new URL(normalized);
  } catch (_) {
    return { ok: false, slots: [], timezone: receiverTimezone || 'America/New_York', error: 'Invalid Calendly URL' };
  }

  if (!parsed.hostname.toLowerCase().includes('calendly.com')) {
    return {
      ok: false,
      slots: [],
      timezone: receiverTimezone || 'America/New_York',
      error: 'Live slot fetching currently supports calendly.com links'
    };
  }

  const segments = parsed.pathname.split('/').filter(Boolean);
  if (segments.length === 0) {
    return { ok: false, slots: [], timezone: receiverTimezone || 'America/New_York', error: 'Incomplete Calendly URL' };
  }

  const profileSlug = segments[0];
  const eventSlug = segments[1] || '';

  // Fast path: reuse cached event metadata & raw UTC spots within a poll batch
  const cached = cache && typeof cache.get === 'function' ? cache.get(normalized) : null;
  if (cached) {
    const effectiveTz = isValidIanaTimezone(receiverTimezone)
      ? receiverTimezone
      : isValidIanaTimezone(cached.calendlyDefaultTz)
        ? cached.calendlyDefaultTz
        : 'America/New_York';
    if (!cached.ok) {
      return { ok: false, slots: [], timezone: effectiveTz, error: cached.error || 'Calendly lookup failed' };
    }
    const chosenSlots = pickTwoSlotsFromDays(cached.availableDays, effectiveTz, preferredWeekday);
    return {
      ok: chosenSlots.length > 0,
      slots: chosenSlots,
      timezone: effectiveTz,
      error: chosenSlots.length > 0 ? '' : 'No open slots found in the next 8 days'
    };
  }

  try {
    let eventTypeUuid = '';
    let calendlyDefaultTz = '';

    // Step 1: Resolve event type UUID via Calendly's public booking lookup API
    if (eventSlug) {
      const lookupUrl = `https://calendly.com/api/booking/event_types/lookup?event_type_slug=${encodeURIComponent(
        eventSlug
      )}&profile_slug=${encodeURIComponent(profileSlug)}`;
      const lookupRes = await fetch(lookupUrl, {
        headers: { 'User-Agent': BROWSER_UA, Accept: 'application/json' },
        signal: AbortSignal.timeout(CALENDLY_TIMEOUT_MS)
      });
      if (lookupRes.ok) {
        const data = await lookupRes.json();
        eventTypeUuid = data.uuid || (data.event_type && data.event_type.uuid) || '';
        calendlyDefaultTz = data.timezone || (data.profile && data.profile.timezone) || '';
      }
    }

    // Fallback: fetch profile page HTML and extract first active event_type UUID
    if (!eventTypeUuid) {
      const pageRes = await fetch(normalized, {
        headers: { 'User-Agent': BROWSER_UA, Accept: 'text/html' },
        signal: AbortSignal.timeout(CALENDLY_TIMEOUT_MS)
      });
      if (pageRes.ok) {
        const html = await pageRes.text();
        const uuidMatch =
          html.match(/"event_type_uuid"\s*:\s*"([0-9a-f-]{36})"/i) ||
          html.match(/"uuid"\s*:\s*"([0-9a-f-]{36})"/i);
        if (uuidMatch) eventTypeUuid = uuidMatch[1];

        const tzMatch = html.match(/"timezone"\s*:\s*"([^"]+)"/i);
        if (tzMatch && isValidIanaTimezone(tzMatch[1])) {
          calendlyDefaultTz = tzMatch[1];
        }
      }
    }

    const effectiveTz = isValidIanaTimezone(receiverTimezone)
      ? receiverTimezone
      : isValidIanaTimezone(calendlyDefaultTz)
        ? calendlyDefaultTz
        : 'America/New_York';

    if (!eventTypeUuid) {
      const errMsg =
        'Could not resolve Calendly event type (link may be a multi-event profile page — try pasting a direct event link like calendly.com/user/30min).';
      if (cache && typeof cache.set === 'function') {
        cache.set(normalized, { ok: false, calendlyDefaultTz, availableDays: [], error: errMsg });
      }
      return {
        ok: false,
        slots: [],
        timezone: effectiveTz,
        error: errMsg
      };
    }

    // Step 2: Fetch open slots for the next 8 days in the receiver's timezone
    const startDate = new Date();
    startDate.setDate(startDate.getDate() + 1); // Start tomorrow so prospect has reasonable notice
    const endDate = new Date();
    endDate.setDate(endDate.getDate() + 9);

    const rangeUrl =
      `https://calendly.com/api/booking/event_types/${encodeURIComponent(eventTypeUuid)}/calendar/range` +
      `?timezone=${encodeURIComponent(effectiveTz)}&diagnostics=false` +
      `&range_start=${formatDateYmd(startDate)}&range_end=${formatDateYmd(endDate)}`;

    const rangeRes = await fetch(rangeUrl, {
      headers: { 'User-Agent': BROWSER_UA, Accept: 'application/json' },
      signal: AbortSignal.timeout(CALENDLY_TIMEOUT_MS)
    });

    if (!rangeRes.ok) {
      const errMsg = `Calendly availability returned HTTP ${rangeRes.status}`;
      if (cache && typeof cache.set === 'function') {
        cache.set(normalized, { ok: false, calendlyDefaultTz, availableDays: [], error: errMsg });
      }
      return {
        ok: false,
        slots: [],
        timezone: effectiveTz,
        error: errMsg
      };
    }

    const rangeData = await rangeRes.json();
    const days = Array.isArray(rangeData.days) ? rangeData.days : [];
    const availableDays = days.filter(
      (d) => d && d.status === 'available' && Array.isArray(d.spots) && d.spots.length > 0
    );

    if (cache && typeof cache.set === 'function') {
      cache.set(normalized, { ok: true, calendlyDefaultTz, availableDays, error: '' });
    }

    const chosenSlots = pickTwoSlotsFromDays(availableDays, effectiveTz, preferredWeekday);

    return {
      ok: chosenSlots.length > 0,
      slots: chosenSlots,
      timezone: effectiveTz,
      error: chosenSlots.length > 0 ? '' : 'No open slots found in the next 8 days'
    };
  } catch (err) {
    return {
      ok: false,
      slots: [],
      timezone: receiverTimezone || 'America/New_York',
      error: `Calendly fetch error: ${err.message}`
    };
  }
}

/**
 * Normalizes Ulinc's "New message" Retrieve Poll webhook response (array or object)
 * into a consistent list of incoming prospect messages.
 */
function normalizeUlincPollPayload(payload) {
  const rawList = Array.isArray(payload)
    ? payload
    : payload && Array.isArray(payload.data)
      ? payload.data
      : payload && Array.isArray(payload.messages)
        ? payload.messages
        : payload && typeof payload === 'object' && (payload.contact_id || payload.message)
          ? [payload]
          : [];

  const normalized = [];
  for (const item of rawList) {
    if (!item || typeof item !== 'object') continue;
    const contactId = String(
      item.contact_id || item.contactId || item.id || item.prospect_id || ''
    ).trim();
    const message = String(
      item.message || item.text || item.body || item.last_message || ''
    ).trim();
    if (!contactId || !message) continue;

    const firstName = String(item.first_name || item.firstName || '').trim();
    const lastName = String(item.last_name || item.lastName || '').trim();
    const prospectName =
      String(item.name || item.full_name || item.contact_name || '').trim() ||
      [firstName, lastName].filter(Boolean).join(' ') ||
      `Contact ${contactId}`;

    const prospectEmail = String(item.email || item.contact_email || '').trim();
    const location = String(
      item.location || item.city || item.region || item.country || item.address || ''
    ).trim();
    const explicitTz = String(item.timezone || item.time_zone || '').trim();

    normalized.push({
      contactId,
      prospectName,
      prospectEmail,
      message,
      location,
      explicitTz,
      timestamp: item.created_at || item.date || item.timestamp || new Date().toISOString()
    });
  }

  return normalized;
}

function formatConversationPayload(payload, fallbackMessage) {
  if (!payload) return fallbackMessage || '';
  if (typeof payload === 'string') return payload.trim() || fallbackMessage || '';

  const list = Array.isArray(payload)
    ? payload
    : Array.isArray(payload.messages)
      ? payload.messages
      : Array.isArray(payload.conversation)
        ? payload.conversation
        : Array.isArray(payload.data)
          ? payload.data
          : [];

  if (list.length === 0) {
    return payload.message || fallbackMessage || '';
  }

  return list
    .slice(-12)
    .map((m) => {
      const sender =
        m.direction === 'out' || m.is_me || m.from === 'me' || m.type === 'sent'
          ? 'Client'
          : 'Prospect';
      const body = String(m.message || m.text || m.body || '').trim();
      return body ? `${sender}: ${body}` : '';
    })
    .filter(Boolean)
    .join('\n');
}

function buildFallbackDraft({ prospectName, slots, calendlyUrl }) {
  const firstName = String(prospectName || '').trim().split(/\s+/)[0] || 'there';
  if (Array.isArray(slots) && slots.length >= 2) {
    return `Hi ${firstName}, thanks for getting back to me! Would ${slots[0].label} or ${slots[1].label} work for a quick chat? You can also grab another time that works best here: ${calendlyUrl || ''}`.trim();
  }
  if (Array.isArray(slots) && slots.length === 1) {
    return `Hi ${firstName}, thanks for getting back to me! Would ${slots[0].label} work for a quick chat? Feel free to pick another time here if easier: ${calendlyUrl || ''}`.trim();
  }
  return `Hi ${firstName}, thanks for getting back to me! Feel free to grab a time that works best on my calendar here: ${calendlyUrl || ''}`.trim();
}

/**
 * Calls OpenRouter using free models by default (google/gemma-4-31b-it:free, with automatic
 * fallback to openrouter/free) to:
 * 1. Classify prospect intent (interested / ready_to_book / not_interested / question / other)
 * 2. Infer receiver timezone if mentioned in conversation/location
 * 3. Draft a concise, human reply offering the 2 live Calendly timeslots in the receiver's timezone
 */
async function classifyAndDraftWithOpenRouter({
  apiKey,
  model = process.env.OPENROUTER_MODEL || 'particle-ai/particle-1:free',
  clientName,
  prospectName,
  prospectLocation,
  prospectProfile = '',
  styleExamples = [],
  receiverTimezone,
  calendlyUrl,
  slots,
  latestMessage,
  conversationText
}) {
  const fallbackDraft = buildFallbackDraft({ prospectName, slots, calendlyUrl });

  if (!apiKey) {
    return {
      intent: 'interested',
      summary: 'OpenRouter API key not configured — generated template draft.',
      detectedTimezone: receiverTimezone,
      draftMessage: fallbackDraft
    };
  }

  const slotsText =
    Array.isArray(slots) && slots.length > 0
      ? slots.map((s, i) => `Option ${i + 1}: ${s.label}`).join('\n')
      : 'No live slots available (include the Calendly link instead).';

  const cleanExamples = Array.isArray(styleExamples)
    ? styleExamples.map((e) => String(e || '').trim()).filter(Boolean).slice(0, 4)
    : [];

  const styleBlock =
    cleanExamples.length > 0
      ? `Match the natural voice, rhythm, and brevity of these real replies previously sent by this team:\n${cleanExamples
          .map((ex, i) => `Example ${i + 1}: "${ex}"`)
          .join('\n')}`
      : 'Voice: sharp, relaxed, peer-to-peer LinkedIn DM — sounds like a real founder or senior operator, never a sales bot.';

  const systemPrompt = [
    'You are writing LinkedIn DM replies on behalf of a real human operator.',
    'Analyze the prospect conversation and respond ONLY with a valid JSON object (no markdown fences, no commentary) with keys:',
    '- "intent": one of "interested", "ready_to_book", "not_interested", "question", "other"',
    '- "summary": a 1-sentence summary of what the prospect said',
    '- "detectedTimezone": best IANA timezone for the prospect if clearly indicated by their profile/location/message (e.g. "America/Chicago"), otherwise ""',
    '- "draftMessage": a natural, clever, human LinkedIn reply (1-3 short sentences max, no subject line, no exclamation overload).',
    '',
    'Writing rules for draftMessage:',
    '- BANNED phrases (never use): "Thanks for getting back to me", "hope this finds you well", "I\'d love to hop on a quick call", "reach out", "touch base", "circle back", "just following up", "excited to connect", "grab whichever", "grab a time" (unless you actually paste the booking link right next to it).',
    '- Mirror their energy & length: if they send 1-3 words (like "Sure", "Hello", "Sounds good"), keep your reply short, confident, and effortless — do NOT write a mini-pitch.',
    '- Personalize subtly: if their LinkedIn profile/company/role is provided, weave in a natural nod only if it genuinely fits (never copy-paste their full headline or credentials like a robot).',
    '- If intent is "interested" or "question", smoothly offer the 2 exact Calendly timeslots provided (keep their exact timezone abbreviation!) and ask which works best (e.g. "Does 11 AM or 1 PM EST work?"). If no email is visible in the conversation, briefly ask for their best email for the invite so we can book it for them. Only mention "booking a link / grabbing a time" if you actually include the Calendly URL.',
    '- If intent is "ready_to_book" (they already picked a specific time), confirm clearly and ask for their best email if you do not already have it to send the calendar invite.',
    '- If intent is "not_interested", write a crisp, classy, zero-pressure close (1 sentence).',
    '- Never invent facts, pricing, or past conversations not present in the context.',
    '',
    styleBlock
  ].join('\n');

  const profileLine = prospectProfile
    ? `Prospect LinkedIn Profile / Role / Headline: ${prospectProfile}`
    : '';

  const userPrompt = [
    `Client / Sender Name: ${clientName || 'Team'}`,
    `Prospect Name: ${prospectName || 'Prospect'}`,
    profileLine,
    `Prospect Location / Context: ${prospectLocation || 'Unknown'}`,
    `Target Receiver Timezone: ${receiverTimezone}`,
    `Client Calendly Link: ${calendlyUrl || 'None'}`,
    `Available Calendly Timeslots (already formatted in receiver timezone):\n${slotsText}`,
    `Latest Prospect Message:\n${latestMessage}`,
    `Full Conversation Context:\n${conversationText || latestMessage}`
  ]
    .filter(Boolean)
    .join('\n\n');

  const candidateModels = Array.from(
    new Set(
      [
        model,
        'particle-ai/particle-1:free',
        'google/gemma-4-26b-a4b-it:free',
        'nvidia/nemotron-3.5-lightning:free',
        'openrouter/free'
      ].filter(Boolean)
    )
  );
  let lastError = null;

  for (const candidateModel of candidateModels) {
    for (const useJsonMode of [true, false]) {
      try {
        const body = {
          model: candidateModel,
          temperature: 0.65,
          messages: [
            { role: 'system', content: systemPrompt },
            { role: 'user', content: userPrompt }
          ]
        };
        if (useJsonMode) {
          body.response_format = { type: 'json_object' };
        }

        const res = await fetch('https://openrouter.ai/api/v1/chat/completions', {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${apiKey}`,
            'Content-Type': 'application/json',
            'HTTP-Referer': 'https://ulink-viewer-681174468990.us-east1.run.app',
            'X-Title': 'Ulink Viewer'
          },
          body: JSON.stringify(body),
          signal: AbortSignal.timeout(12000)
        });

        if (!res.ok) {
          const errBody = await res.text().catch(() => '');
          lastError = new Error(`OpenRouter (${candidateModel}) HTTP ${res.status}: ${errBody.slice(0, 140)}`);
          // If the model rejects response_format, retry same model without it
          if (useJsonMode && res.status === 400) continue;
          // Otherwise move on to fallback free model
          break;
        }

        const data = await res.json();
        const rawContent =
          data &&
          data.choices &&
          data.choices[0] &&
          data.choices[0].message &&
          data.choices[0].message.content;

        let cleaned = String(rawContent || '')
          .trim()
          .replace(/^```(?:json)?\s*/i, '')
          .replace(/```$/i, '')
          .trim();

        const firstBrace = cleaned.indexOf('{');
        const lastBrace = cleaned.lastIndexOf('}');
        if (firstBrace !== -1 && lastBrace > firstBrace) {
          cleaned = cleaned.slice(firstBrace, lastBrace + 1);
        }

        const parsed = JSON.parse(cleaned);
        const validIntents = new Set(['interested', 'ready_to_book', 'not_interested', 'question', 'other']);
        return {
          intent: validIntents.has(parsed.intent) ? parsed.intent : 'other',
          summary: String(parsed.summary || '').slice(0, 280),
          detectedTimezone: isValidIanaTimezone(parsed.detectedTimezone) ? parsed.detectedTimezone : '',
          draftMessage: String(parsed.draftMessage || fallbackDraft).trim().slice(0, 2000)
        };
      } catch (err) {
        lastError = err;
        break;
      }
    }
  }

  console.warn('OpenRouter draft fallback:', lastError ? lastError.message : 'unknown error');
  return {
    intent: 'interested',
    summary: `AI fallback (${(lastError ? lastError.message : 'error').slice(0, 80)})`,
    detectedTimezone: '',
    draftMessage: fallbackDraft
  };
}

function extractEmailFromText(text) {
  const m = String(text || '').match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
  return m ? m[0].trim() : '';
}

/**
 * Books a real Calendly slot via Calendly's public booking endpoint in the EXACT receiverTimezone.
 * Checks required custom_fields and falls back gracefully with `fallbackToPanel: true` if Calendly
 * requires custom answers, captcha, or returns an error.
 */
async function bookCalendlySlot({
  calendlyUrl,
  startTime,
  name,
  email,
  receiverTimezone
}) {
  const rawUrl = String(calendlyUrl || '').trim();
  const cleanName = String(name || '').trim();
  const cleanEmail = String(email || '').trim();
  const cleanStart = String(startTime || '').trim();

  if (!rawUrl) {
    return { ok: false, fallbackToPanel: true, error: 'No Calendly URL configured for this profile.' };
  }
  if (!cleanName) {
    return { ok: false, fallbackToPanel: false, error: 'Prospect name is required.' };
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
    return { ok: false, fallbackToPanel: false, error: 'Enter a valid prospect email address to book on Calendly.' };
  }
  const startDate = new Date(cleanStart);
  if (!cleanStart || Number.isNaN(startDate.getTime())) {
    return { ok: false, fallbackToPanel: false, error: 'Select a valid Calendly timeslot first.' };
  }
  if (startDate.getTime() < Date.now() - 60000) {
    return { ok: false, fallbackToPanel: false, error: 'That timeslot is in the past — click Refresh 2 Times first.' };
  }

  const effectiveTz = isValidIanaTimezone(receiverTimezone) ? receiverTimezone.trim() : 'America/New_York';
  const normalized = /^https?:\/\//i.test(rawUrl) ? rawUrl : `https://${rawUrl}`;

  let parsedUrl;
  try {
    parsedUrl = new URL(normalized);
  } catch (_) {
    return { ok: false, fallbackToPanel: true, error: 'Invalid Calendly URL.' };
  }

  if (!parsedUrl.hostname.toLowerCase().includes('calendly.com')) {
    return { ok: false, fallbackToPanel: true, error: 'Direct auto-booking currently supports calendly.com links.' };
  }

  const segments = parsedUrl.pathname.split('/').filter(Boolean);
  const profileSlug = segments[0] || '';
  const eventSlug = segments[1] || '';
  if (!profileSlug || !eventSlug) {
    return {
      ok: false,
      fallbackToPanel: true,
      error: 'Use a direct Calendly event link (like calendly.com/user/30min) for 1-click booking.'
    };
  }

  try {
    // 1. Lookup event metadata (UUID, location_configurations, custom_fields, invitee_name_format)
    const lookupUrl = `https://calendly.com/api/booking/event_types/lookup?event_type_slug=${encodeURIComponent(
      eventSlug
    )}&profile_slug=${encodeURIComponent(profileSlug)}`;
    const lookupRes = await fetch(lookupUrl, {
      headers: { 'User-Agent': BROWSER_UA, Accept: 'application/json' },
      signal: AbortSignal.timeout(CALENDLY_TIMEOUT_MS)
    });
    if (!lookupRes.ok) {
      return {
        ok: false,
        fallbackToPanel: true,
        error: `Calendly event lookup returned HTTP ${lookupRes.status}.`
      };
    }

    const meta = await lookupRes.json();
    const eventTypeUuid = meta.uuid || '';
    if (!eventTypeUuid) {
      return { ok: false, fallbackToPanel: true, error: 'Could not resolve Calendly event UUID.' };
    }

    // Check required custom questions so we never submit incomplete data
    const customFields = Array.isArray(meta.custom_fields) ? meta.custom_fields : [];
    const requiredCustom = customFields.filter((f) => f && f.required && f.enabled !== false);
    if (requiredCustom.length > 0) {
      const labels = requiredCustom.map((f) => f.name || 'required question').slice(0, 2).join(', ');
      return {
        ok: false,
        fallbackToPanel: true,
        error: `This Calendly event has required question(s) (${labels}). Opening the pre-filled Calendly panel instead.`
      };
    }

    // Build location configuration from the event's primary configured location (e.g. google_conference, zoom)
    const locList = Array.isArray(meta.location_configurations) ? meta.location_configurations : [];
    const primaryLoc = locList.length > 0 ? locList[0] : null;
    const locationConfig = primaryLoc
      ? {
          kind: primaryLoc.kind,
          location: primaryLoc.location || null,
          position: typeof primaryLoc.position === 'number' ? primaryLoc.position : 0,
          additional_info: null
        }
      : null;

    const nameParts = cleanName.split(/\s+/).filter(Boolean);
    const invitee = {
      email: cleanEmail,
      timezone: effectiveTz,
      text_reminder_number: null
    };
    if (meta.invitee_name_format === 'first_last' || meta.invitee_name_format === 'first_and_last') {
      invitee.first_name = nameParts[0] || cleanName;
      invitee.last_name = nameParts.slice(1).join(' ') || '';
    } else {
      invitee.full_name = cleanName;
    }

    // Format start_time ISO in the receiver's exact timezone offset when possible
    const payload = {
      analytics: { invitee_landed_at: new Date().toISOString() },
      embed: {},
      event: {
        event_type_uuid: eventTypeUuid,
        start_time: cleanStart,
        location_configuration: locationConfig
      },
      event_fields: [],
      invitee,
      payment_token: null,
      recaptcha_token: null,
      scheduling_link_uuid: meta.scheduling_link ? meta.scheduling_link.uuid : null,
      single_use_link_uuid: null
    };

    const bookRes = await fetch('https://calendly.com/api/booking/invitees', {
      method: 'POST',
      headers: {
        'User-Agent': BROWSER_UA,
        Accept: 'application/json',
        'Content-Type': 'application/json',
        Origin: 'https://calendly.com',
        Referer: normalized
      },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(CALENDLY_TIMEOUT_MS)
    });

    const resText = await bookRes.text().catch(() => '');
    let resJson = null;
    try {
      resJson = JSON.parse(resText);
    } catch (_) {}

    if (!bookRes.ok) {
      const msg =
        (resJson && (resJson.message || resJson.error || resJson.title)) ||
        resText.slice(0, 180) ||
        `HTTP ${bookRes.status}`;
      return {
        ok: false,
        fallbackToPanel: true,
        error: `Calendly booking rejected (${bookRes.status}): ${msg}`
      };
    }

    const bookedAtLabel = formatSlotForTimezone(cleanStart, effectiveTz);
    return {
      ok: true,
      bookedAtLabel,
      receiverTimezone: effectiveTz,
      inviteeEmail: cleanEmail,
      inviteeName: cleanName,
      eventUuid: (resJson && (resJson.event_uuid || resJson.uuid)) || '',
      cancelUrl: (resJson && resJson.cancel_url) || '',
      rescheduleUrl: (resJson && resJson.reschedule_url) || ''
    };
  } catch (err) {
    return {
      ok: false,
      fallbackToPanel: true,
      error: `Calendly booking error: ${err.message}`
    };
  }
}

module.exports = {
  isValidIanaTimezone,
  inferReceiverTimezone,
  inferRequestedWeekday,
  formatSlotForTimezone,
  fetchCalendlyTwoSlots,
  extractEmailFromText,
  bookCalendlySlot,
  normalizeUlincPollPayload,
  formatConversationPayload,
  buildFallbackDraft,
  classifyAndDraftWithOpenRouter
};
