'use strict';

const {
  app,
  BrowserWindow,
  ipcMain,
  dialog,
  session,
  safeStorage,
  shell
} = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const XLSX = require('xlsx');
const RosterUtils = require('../src/shared/roster-utils');

// Text Blaze official Chrome Web Store Extension ID
const TEXT_BLAZE_EXT_ID = 'idgadaccgipmpannjkmfddolnnhmeklj';

let mainWindow = null;
const initializedPartitions = new Set();

function getCleanUserAgent() {
  const fallback =
    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36';
  if (!app || !app.userAgentFallback) return fallback;
  return app.userAgentFallback
    .replace(/\s*Electron\/[^\s]+/gi, '')
    .replace(/\s*ulink-viewer\/[^\s]+/gi, '');
}

function getDataFilePath(filename) {
  return path.join(app.getPath('userData'), filename);
}

function encryptSecret(plainText) {
  const str = String(plainText ?? '');
  if (!str) return { mode: 'empty', value: '' };
  try {
    if (safeStorage && safeStorage.isEncryptionAvailable()) {
      const encrypted = safeStorage.encryptString(str);
      return { mode: 'safeStorage', value: encrypted.toString('base64') };
    }
  } catch (_) {
    // Fallback below when OS keyring is unavailable
  }
  return { mode: 'base64', value: Buffer.from(str, 'utf8').toString('base64') };
}

function decryptSecret(payload, legacyPlain) {
  if (typeof legacyPlain === 'string' && !payload) {
    return legacyPlain;
  }
  if (!payload || !payload.value) return '';
  try {
    if (payload.mode === 'safeStorage' && safeStorage && safeStorage.isEncryptionAvailable()) {
      return safeStorage.decryptString(Buffer.from(payload.value, 'base64'));
    }
    if (payload.mode === 'base64') {
      return Buffer.from(payload.value, 'base64').toString('utf8');
    }
  } catch (_) {
    return '';
  }
  return '';
}

function loadRosterFromDisk() {
  const filePath = getDataFilePath('roster.json');
  if (!fs.existsSync(filePath)) {
    return [];
  }
  try {
    const raw = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    if (!Array.isArray(raw)) return [];
    return raw.map((item) => ({
      id: item.id || RosterUtils.generateId(),
      name: item.name || '',
      email: item.email || '',
      code: decryptSecret(item.codeSecret, item.code),
      calendar: RosterUtils.normalizeCalendarUrl(item.calendar || ''),
      tag: item.tag || '',
      active: item.active !== false
    }));
  } catch (err) {
    console.error('Failed to read roster.json:', err);
    return [];
  }
}

function saveRosterToDisk(accounts) {
  const filePath = getDataFilePath('roster.json');
  const serialized = (Array.isArray(accounts) ? accounts : []).map((acct) => ({
    id: acct.id || RosterUtils.generateId(),
    name: String(acct.name || '').trim(),
    email: String(acct.email || '').trim(),
    codeSecret: encryptSecret(acct.code || ''),
    calendar: RosterUtils.normalizeCalendarUrl(acct.calendar || ''),
    tag: String(acct.tag || '').trim(),
    active: acct.active !== false
  }));
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  fs.writeFileSync(filePath, JSON.stringify(serialized, null, 2), { mode: 0o600 });
  return true;
}

const DEFAULT_SETTINGS = {
  splitRatio: 0.6667,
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
    },
    {
      id: 'snip_intro',
      shortcut: '/intro',
      label: 'Warm Intro',
      body: 'Thanks for connecting, {prospect_first_name}! Happy to share a few ideas — you can book directly on {first_name}\'s calendar anytime: {calendly}'
    }
  ]
};

function loadSettingsFromDisk() {
  const filePath = getDataFilePath('settings.json');
  if (!fs.existsSync(filePath)) {
    return { ...DEFAULT_SETTINGS };
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    const staggerMs =
      typeof parsed.staggerMs === 'number' && parsed.staggerMs >= 1500
        ? parsed.staggerMs
        : DEFAULT_SETTINGS.staggerMs;
    return {
      ...DEFAULT_SETTINGS,
      ...parsed,
      staggerMs,
      snippets:
        Array.isArray(parsed.snippets) && parsed.snippets.length > 0
          ? parsed.snippets
          : DEFAULT_SETTINGS.snippets
    };
  } catch (_) {
    return { ...DEFAULT_SETTINGS };
  }
}

function saveSettingsToDisk(nextSettings) {
  const current = loadSettingsFromDisk();
  const merged = { ...current, ...(nextSettings || {}) };
  const filePath = getDataFilePath('settings.json');
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  fs.writeFileSync(filePath, JSON.stringify(merged, null, 2), { mode: 0o600 });
  return merged;
}

function detectInstalledTextBlazePath() {
  const home = os.homedir();
  const browserRoots = [];

  if (process.platform === 'darwin') {
    browserRoots.push(
      path.join(home, 'Library/Application Support/Google/Chrome'),
      path.join(home, 'Library/Application Support/BraveSoftware/Brave-Browser'),
      path.join(home, 'Library/Application Support/Microsoft Edge')
    );
  } else if (process.platform === 'win32') {
    const localAppData = process.env.LOCALAPPDATA || path.join(home, 'AppData/Local');
    browserRoots.push(
      path.join(localAppData, 'Google/Chrome/User Data'),
      path.join(localAppData, 'BraveSoftware/Brave-Browser/User Data'),
      path.join(localAppData, 'Microsoft/Edge/User Data')
    );
  } else {
    browserRoots.push(
      path.join(home, '.config/google-chrome'),
      path.join(home, '.config/chromium'),
      path.join(home, '.config/BraveSoftware/Brave-Browser')
    );
  }

  const profiles = ['Default', 'Profile 1', 'Profile 2', 'Profile 3'];
  for (const root of browserRoots) {
    for (const prof of profiles) {
      const extBase = path.join(root, prof, 'Extensions', TEXT_BLAZE_EXT_ID);
      if (fs.existsSync(extBase)) {
        try {
          const versions = fs
            .readdirSync(extBase)
            .map((v) => path.join(extBase, v))
            .filter((full) => fs.existsSync(path.join(full, 'manifest.json')))
            .sort();
          if (versions.length > 0) {
            return versions[versions.length - 1];
          }
        } catch (_) {
          // continue searching
        }
      }
    }
  }
  return null;
}

async function preparePartitionSession(partitionName) {
  if (!partitionName) return { ok: false };
  const partSession = session.fromPartition(partitionName);
  const cleanUA = getCleanUserAgent();
  partSession.setUserAgent(cleanUA);

  const settings = loadSettingsFromDisk();
  const extKey = `${partitionName}::${settings.extensionPath || ''}`;

  if (settings.extensionPath && !initializedPartitions.has(extKey)) {
    if (fs.existsSync(path.join(settings.extensionPath, 'manifest.json'))) {
      try {
        if (partSession.extensions && typeof partSession.extensions.loadExtension === 'function') {
          await partSession.extensions.loadExtension(settings.extensionPath, {
            allowFileAccess: true
          });
        } else if (typeof partSession.loadExtension === 'function') {
          await partSession.loadExtension(settings.extensionPath, { allowFileAccess: true });
        }
        initializedPartitions.add(extKey);
      } catch (err) {
        console.warn('Could not load Chrome extension into partition:', err.message);
      }
    }
  }

  return { ok: true, userAgent: cleanUA };
}

function parseWorkbookToAccounts(workbook) {
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    return { accounts: [], skipped: 0, sheetName: '' };
  }
  const worksheet = workbook.Sheets[firstSheetName];
  const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
  const parsed = RosterUtils.rowsToAccounts(matrix);
  return {
    ...parsed,
    sheetName: firstSheetName,
    sheetCount: workbook.SheetNames.length
  };
}

function createMainWindow() {
  const cleanUA = getCleanUserAgent();
  app.userAgentFallback = cleanUA;

  mainWindow = new BrowserWindow({
    width: 1560,
    height: 940,
    minWidth: 1020,
    minHeight: 660,
    title: 'Ulink Viewer',
    backgroundColor: '#f6f7f9',
    autoHideMenuBar: true,
    titleBarStyle: process.platform === 'darwin' ? 'hiddenInset' : 'default',
    trafficLightPosition: process.platform === 'darwin' ? { x: 14, y: 14 } : undefined,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      webviewTag: true,
      sandbox: false,
      spellcheck: true
    }
  });

  mainWindow.loadFile(path.join(__dirname, '../src/index.html'));

  if (process.env.ELECTRON_DEV === '1' || process.argv.includes('--dev')) {
    mainWindow.webContents.openDevTools({ mode: 'detach' });
  }
}

// Configure embedded <webview> instances for Ulinc & Calendly compatibility
app.on('web-contents-created', (_event, contents) => {
  if (contents.getType() === 'webview') {
    contents.setUserAgent(getCleanUserAgent());

    // Keep ulinc.co popups inside the same isolated user partition; open external links (e.g. LinkedIn profiles) in system browser
    contents.setWindowOpenHandler(({ url }) => {
      try {
        const parsed = new URL(url);
        if (parsed.hostname.endsWith('ulinc.co')) {
          contents.loadURL(url);
          return { action: 'deny' };
        }
        if (parsed.protocol === 'https:' || parsed.protocol === 'http:') {
          shell.openExternal(url);
        }
      } catch (_) {
        // ignore invalid popup URLs
      }
      return { action: 'deny' };
    });
  }
});

// IPC Handlers
ipcMain.handle('roster:load', () => loadRosterFromDisk());
ipcMain.handle('roster:save', (_event, accounts) => saveRosterToDisk(accounts));

ipcMain.handle('settings:load', () => loadSettingsFromDisk());
ipcMain.handle('settings:save', (_event, nextSettings) => saveSettingsToDisk(nextSettings));

ipcMain.handle('session:prepare', async (_event, partitionName) => {
  return preparePartitionSession(partitionName);
});

ipcMain.handle('session:clear', async (_event, partitionName) => {
  if (!partitionName) return { ok: false };
  const partSession = session.fromPartition(partitionName);
  await partSession.clearStorageData();
  return { ok: true };
});

ipcMain.handle('file:open-dialog', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Import Users Spreadsheet (Excel or CSV)',
    properties: ['openFile'],
    filters: [
      { name: 'Spreadsheets (*.xlsx, *.xls, *.csv, *.tsv)', extensions: ['xlsx', 'xls', 'csv', 'tsv'] },
      { name: 'All Files', extensions: ['*'] }
    ]
  });

  if (result.canceled || !result.filePaths || result.filePaths.length === 0) {
    return { canceled: true };
  }

  const filePath = result.filePaths[0];
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.csv' || ext === '.tsv' || ext === '.txt') {
    const rawText = fs.readFileSync(filePath, 'utf8');
    return {
      canceled: false,
      fileName: path.basename(filePath),
      ...RosterUtils.parseTextToAccounts(rawText)
    };
  }

  const workbook = XLSX.readFile(filePath);
  return {
    canceled: false,
    fileName: path.basename(filePath),
    ...parseWorkbookToAccounts(workbook)
  };
});

ipcMain.handle('file:parse-buffer', (_event, { bytes, fileName }) => {
  const ext = path.extname(fileName || '').toLowerCase();
  const buf = Buffer.from(bytes);
  if (ext === '.csv' || ext === '.tsv' || ext === '.txt') {
    return {
      fileName,
      ...RosterUtils.parseTextToAccounts(buf.toString('utf8'))
    };
  }
  const workbook = XLSX.read(buf, { type: 'buffer' });
  return {
    fileName,
    ...parseWorkbookToAccounts(workbook)
  };
});

ipcMain.handle('file:export-dialog', async (_event, { accounts, format = 'xlsx', isTemplate = false }) => {
  const defaultName = isTemplate
    ? `ulink-roster-template.${format}`
    : `ulink-roster-export.${format}`;

  const result = await dialog.showSaveDialog(mainWindow, {
    title: isTemplate ? 'Download Roster Template' : 'Export Roster',
    defaultPath: defaultName,
    filters:
      format === 'csv'
        ? [{ name: 'CSV Spreadsheet', extensions: ['csv'] }]
        : [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
  });

  if (result.canceled || !result.filePath) {
    return { canceled: true };
  }

  const rows = isTemplate
    ? [
        {
          Name: 'Sarah Jenkins',
          Email: 'sarah@example.com',
          Code: 'YourUlincPassword123',
          Calendar: 'https://calendly.com/sarah-jenkins/30min',
          Tag: 'Pod A'
        },
        {
          Name: 'Marcus Vance',
          Email: 'marcus@example.com',
          Code: 'AnotherPassword456',
          Calendar: 'https://calendly.com/marcus-vance/discovery',
          Tag: 'Pod A'
        }
      ]
    : (accounts || []).map((a) => ({
        Name: a.name || '',
        Email: a.email || '',
        Code: a.code || '',
        Calendar: a.calendar || '',
        Tag: a.tag || ''
      }));

  if (format === 'csv') {
    const csv = RosterUtils.accountsToCsv(
      rows.map((r) => ({
        name: r.Name,
        email: r.Email,
        code: r.Code,
        calendar: r.Calendar,
        tag: r.Tag
      }))
    );
    fs.writeFileSync(result.filePath, csv, 'utf8');
  } else {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    ws['!cols'] = [{ wch: 24 }, { wch: 30 }, { wch: 22 }, { wch: 44 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Users');
    XLSX.writeFile(wb, result.filePath);
  }

  return { canceled: false, filePath: result.filePath };
});

ipcMain.handle('extensions:detect-text-blaze', () => {
  const detected = detectInstalledTextBlazePath();
  return { found: Boolean(detected), path: detected || '' };
});

ipcMain.handle('extensions:pick-folder', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Select Unpacked Chrome Extension Folder (containing manifest.json)',
    properties: ['openDirectory']
  });
  if (result.canceled || !result.filePaths || result.filePaths.length === 0) {
    return { canceled: true };
  }
  const chosen = result.filePaths[0];
  const valid = fs.existsSync(path.join(chosen, 'manifest.json'));
  return { canceled: false, valid, path: chosen };
});

ipcMain.handle('shell:open-external', (_event, url) => {
  if (typeof url === 'string' && /^https?:\/\//i.test(url)) {
    shell.openExternal(url);
    return true;
  }
  return false;
});

app.whenReady().then(() => {
  createMainWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createMainWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
