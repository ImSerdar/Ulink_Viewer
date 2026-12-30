'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const XLSX = require('xlsx');
const RosterUtils = require('../src/shared/roster-utils');
const UlincAutoLogin = require('../src/shared/ulinc-autologin');

test('parses standard CSV with Name, Email, Code, Calendar columns', () => {
  const csv = [
    'Name,Email,Code,Calendar',
    'Sarah Jenkins,sarah@agency.io,Secret123!,https://calendly.com/sarah/30min',
    '"Vance, Marcus",marcus@vance.co,"Pass,With,Comma",calendly.com/marcus/intro'
  ].join('\n');

  const res = RosterUtils.parseTextToAccounts(csv);
  assert.equal(res.hasHeader, true);
  assert.equal(res.accounts.length, 2);

  assert.equal(res.accounts[0].name, 'Sarah Jenkins');
  assert.equal(res.accounts[0].email, 'sarah@agency.io');
  assert.equal(res.accounts[0].code, 'Secret123!');
  assert.equal(res.accounts[0].calendar, 'https://calendly.com/sarah/30min');

  assert.equal(res.accounts[1].name, 'Vance, Marcus');
  assert.equal(res.accounts[1].code, 'Pass,With,Comma');
  assert.equal(res.accounts[1].calendar, 'https://calendly.com/marcus/intro');
});

test('parses headerless tab-separated rows pasted directly from Excel / Google Sheets', () => {
  const tsv = [
    'Elena Rostova\telena@nordic.co\tNordicCode99\thttps://calendly.com/elena/call',
    'Devon Miles\tdevon@miles.io\tDevonPass42\tcalendly.com/devon/15min'
  ].join('\n');

  const res = RosterUtils.parseTextToAccounts(tsv);
  assert.equal(res.hasHeader, false);
  assert.equal(res.accounts.length, 2);
  assert.equal(res.accounts[0].name, 'Elena Rostova');
  assert.equal(res.accounts[0].email, 'elena@nordic.co');
  assert.equal(res.accounts[0].code, 'NordicCode99');
  assert.equal(res.accounts[1].calendar, 'https://calendly.com/devon/15min');
});

test('parses real .xlsx Excel workbook buffer with shuffled column order', () => {
  const rows = [
    ['Calendly Link', 'Login', 'Client Name', 'Password', 'Pod'],
    ['calendly.com/alex/demo', 'alex@acme.com', 'Alex Rivera', 'Code#Alex1', 'Pod B'],
    ['https://calendly.com/priya/chat', 'priya@acme.com', 'Priya Patel', 'Code#Priya2', 'Pod A']
  ];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Clients');

  const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const parsedWb = XLSX.read(buffer, { type: 'buffer' });
  const matrix = XLSX.utils.sheet_to_json(parsedWb.Sheets[parsedWb.SheetNames[0]], {
    header: 1,
    defval: ''
  });

  const res = RosterUtils.rowsToAccounts(matrix);
  assert.equal(res.hasHeader, true);
  assert.equal(res.accounts.length, 2);
  assert.equal(res.accounts[0].name, 'Alex Rivera');
  assert.equal(res.accounts[0].email, 'alex@acme.com');
  assert.equal(res.accounts[0].code, 'Code#Alex1');
  assert.equal(res.accounts[0].calendar, 'https://calendly.com/alex/demo');
  assert.equal(res.accounts[0].tag, 'Pod B');
});

test('merges rosters by email without duplicating existing accounts', () => {
  const existing = [
    {
      id: 'id_1',
      name: 'Sarah J',
      email: 'Sarah@Agency.io',
      code: 'OldCode',
      calendar: 'https://calendly.com/sarah/old',
      active: false
    }
  ];
  const incoming = [
    {
      name: 'Sarah Jenkins',
      email: 'sarah@agency.io',
      code: 'NewCode!',
      calendar: 'https://calendly.com/sarah/30min'
    },
    {
      name: 'New Rep',
      email: 'rep@agency.io',
      code: 'RepCode!',
      calendar: 'https://calendly.com/rep/30min'
    }
  ];

  const merged = RosterUtils.mergeRoster(existing, incoming);
  assert.equal(merged.added, 1);
  assert.equal(merged.updated, 1);
  assert.equal(merged.roster.length, 2);
  assert.equal(merged.roster[0].id, 'id_1');
  assert.equal(merged.roster[0].code, 'NewCode!');
  assert.equal(merged.roster[0].active, true);
});

test('generates isolated partition names per account email and builds pre-filled Calendly URLs', () => {
  const p1 = RosterUtils.getPartitionName({ email: 'user1@company.com' });
  const p2 = RosterUtils.getPartitionName({ email: 'user2@company.com' });
  const p1Same = RosterUtils.getPartitionName({ email: 'USER1@company.com ' });

  assert.notEqual(p1, p2);
  assert.equal(p1, p1Same);
  assert.ok(p1.startsWith('persist:ulinc-'));

  const prospect = RosterUtils.parseSmartProspectInput('Jordan Lee <jordan@prospect.io>');
  assert.equal(prospect.name, 'Jordan Lee');
  assert.equal(prospect.email, 'jordan@prospect.io');

  const prefilled = RosterUtils.buildPrefilledCalendarUrl('calendly.com/sarah/30min', {
    prospectName: prospect.name,
    prospectEmail: prospect.email
  });
  const parsedUrl = new URL(prefilled);
  assert.equal(parsedUrl.origin, 'https://calendly.com');
  assert.equal(parsedUrl.searchParams.get('name'), 'Jordan Lee');
  assert.equal(parsedUrl.searchParams.get('email'), 'jordan@prospect.io');
  assert.equal(parsedUrl.searchParams.get('hide_gdpr_banner'), '1');
});

test('Ulinc auto-login fills email + password, preserves CSRF _token, clicks submit, and avoids infinite retry loops', () => {
  const emailInput = { name: 'email', type: 'email', value: '', dispatchEvent() {} };
  const passwordInput = { name: 'password', type: 'password', value: '', dispatchEvent() {} };
  const csrfInput = { name: '_token', type: 'hidden', value: 'gx3rVbOmRDqu6Ix4vNMfYmJkMUSohai6U5e954zp' };
  let submitClicked = false;
  const submitBtn = {
    type: 'submit',
    click() {
      submitClicked = true;
    }
  };

  const form = {
    querySelector(sel) {
      if (sel === 'input[name="_token"]') return csrfInput;
      if (sel.includes('button.login')) return submitBtn;
      return null;
    }
  };
  emailInput.closest = () => form;

  const mockLoginDoc = {
    title: 'Login — Ulinc',
    querySelector(sel) {
      if (sel.includes('input[name="email"]')) return emailInput;
      if (sel.includes('input[name="password"]')) return passwordInput;
      if (sel.includes('form')) return form;
      return null;
    }
  };

  // First visit on /login -> fills and clicks submit
  const firstAttempt = UlincAutoLogin.inspectAndLoginInDom(
    mockLoginDoc,
    { pathname: '/login', href: 'https://ulinc.co/login' },
    { email: 'sarah@agency.io', code: 'Secret123!', shouldSubmit: true }
  );

  assert.equal(firstAttempt.state, 'submitted');
  assert.equal(firstAttempt.hasCsrfToken, true);
  assert.equal(emailInput.value, 'sarah@agency.io');
  assert.equal(passwordInput.value, 'Secret123!');
  assert.equal(submitClicked, true);

  // If credentials were invalid and page reloads /login -> shouldSubmit=false prevents infinite loop!
  submitClicked = false;
  const secondLoadOnLogin = UlincAutoLogin.inspectAndLoginInDom(
    mockLoginDoc,
    { pathname: '/login', href: 'https://ulinc.co/login' },
    { email: 'sarah@agency.io', code: 'WrongPass', shouldSubmit: false }
  );
  assert.equal(secondLoadOnLogin.state, 'login_page');
  assert.equal(submitClicked, false);

  // Post-login redirect to /dashboard -> reports authenticated
  const dashboardDoc = {
    title: 'Dashboard — Ulinc',
    querySelector() {
      return null;
    }
  };
  const authed = UlincAutoLogin.inspectAndLoginInDom(
    dashboardDoc,
    { pathname: '/dashboard', href: 'https://ulinc.co/dashboard' },
    { email: 'sarah@agency.io', code: 'Secret123!', shouldSubmit: false }
  );
  assert.equal(authed.state, 'authenticated');

  // Laravel 429 | Too Many Requests rate-limit screen -> reports rate_limited for auto-cooldown retry
  const rateLimitedDoc = {
    title: 'Too Many Requests',
    body: { textContent: '429 | Too Many Requests' },
    querySelector() {
      return null;
    }
  };
  const throttled = UlincAutoLogin.inspectAndLoginInDom(
    rateLimitedDoc,
    { pathname: '/login', href: 'https://ulinc.co/login' },
    { email: 'sarah@agency.io', code: 'Secret123!', shouldSubmit: false }
  );
  assert.equal(throttled.state, 'rate_limited');
});

test('groups multiple CSV rows sharing the same Ulinc login email into linkedProfiles', () => {
  const csv = [
    'Name,Email,Code,Profile,Calendar,New Message Webhook,Conversation Webhook,Custom Message Webhook',
    'ScaleAdvisor,andrew@scale.co,Pass123,Andersan Luong,https://calendly.com/andersan/30min,https://ulinc.co/qt/1,https://ulinc.co/qt/2,https://ulinc.co/qt/3',
    'ScaleAdvisor,andrew@scale.co,Pass123,Martin Mahdavian,calendly.com/martin/30min,https://ulinc.co/qt/4,,https://ulinc.co/qt/6',
    'Solo Client,solo@agency.io,SoloPass, ,https://calendly.com/solo/30min,https://ulinc.co/qt/7,,'
  ].join('\n');

  const res = RosterUtils.parseTextToAccounts(csv);
  assert.equal(res.accounts.length, 2);

  const shared = res.accounts[0];
  assert.equal(shared.name, 'ScaleAdvisor');
  assert.equal(shared.email, 'andrew@scale.co');
  assert.equal(shared.linkedProfiles.length, 2);
  assert.equal(shared.linkedProfiles[0].name, 'Andersan Luong');
  assert.equal(shared.linkedProfiles[0].webhookNewMessage, 'https://ulinc.co/qt/1');
  assert.equal(shared.linkedProfiles[1].name, 'Martin Mahdavian');
  assert.equal(shared.linkedProfiles[1].calendar, 'https://calendly.com/martin/30min');

  const solo = res.accounts[1];
  assert.equal(solo.name, 'Solo Client');
  assert.equal(solo.linkedProfiles.length, 0);
  assert.equal(solo.webhookNewMessage, 'https://ulinc.co/qt/7');
});

test('parses and merges bulk-pasted linked profiles from CSV or Excel TSV', () => {
  const tsv = [
    'Andersan Luong\thttps://calendly.com/andersan/30min\thttps://ulinc.co/qt/1\thttps://ulinc.co/qt/2\thttps://ulinc.co/qt/3',
    'Martin Mahdavian\tcalendly.com/martin/30min\thttps://ulinc.co/qt/4\t\thttps://ulinc.co/qt/6'
  ].join('\n');

  const parsed = RosterUtils.parseLinkedProfilesText(tsv);
  assert.equal(parsed.length, 2);
  assert.equal(parsed[0].name, 'Andersan Luong');
  assert.equal(parsed[1].calendar, 'https://calendly.com/martin/30min');

  const merged = RosterUtils.mergeLinkedProfiles(parsed, [
    { name: 'andersan luong', calendar: 'https://calendly.com/andersan/new' },
    { name: 'Jamie Licupa', calendar: 'https://calendly.com/jamie/30min', webhookNewMessage: 'https://ulinc.co/qt/9' }
  ]);
  assert.equal(merged.length, 3);
  assert.equal(merged[0].calendar, 'https://calendly.com/andersan/new');
  assert.equal(merged[0].webhookNewMessage, 'https://ulinc.co/qt/1');
  assert.equal(merged[2].name, 'Jamie Licupa');
});

