'use strict';

/**
 * Cross-platform Electron launcher (macOS, Windows, Linux).
 * - Strips ELECTRON_RUN_AS_NODE (which some Electron-based IDEs inject into integrated terminals)
 * - Auto-runs electron/install.js if the package manager skipped postinstall scripts
 * - Spawns the Electron desktop app cleanly
 */

const { spawn, execFileSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const rootDir = path.resolve(__dirname, '..');
const electronPkgDir = path.join(rootDir, 'node_modules', 'electron');
const pathTxt = path.join(electronPkgDir, 'path.txt');
const installScript = path.join(electronPkgDir, 'install.js');

if (!fs.existsSync(electronPkgDir)) {
  console.error('\n[Ulink Viewer] Dependencies are not installed yet. Run:\n  npm install\n');
  process.exit(1);
}

if (!fs.existsSync(pathTxt) && fs.existsSync(installScript)) {
  console.log('[Ulink Viewer] Finishing Electron binary download...');
  execFileSync(process.execPath, [installScript], {
    cwd: electronPkgDir,
    stdio: 'inherit'
  });
}

const electronBinary = require('electron');
const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;

const extraArgs = process.argv.slice(2);
const child = spawn(electronBinary, [rootDir, ...extraArgs], {
  cwd: rootDir,
  env,
  stdio: 'inherit',
  windowsHide: false
});

child.on('exit', (code, signal) => {
  if (signal) {
    process.kill(process.pid, signal);
  } else {
    process.exit(code ?? 0);
  }
});
