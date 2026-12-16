'use strict';

/**
 * Cross-platform Electron launcher & self-healing binary installer (macOS, Windows, Linux).
 * - Compatible with Node 18 through Node 26+ (avoids legacy got@11 in @electron/get)
 * - Ignores ELECTRON_SKIP_BINARY_DOWNLOAD (often set by MSYS2 UCRT64 / corporate environments)
 * - Falls back to OS curl (Windows Schannel / system CA store) if Node TLS hits a corporate proxy
 * - Strips ELECTRON_RUN_AS_NODE before spawning the desktop app
 */

const { spawn, execFileSync } = require('child_process');
const crypto = require('crypto');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { Readable } = require('stream');
const { pipeline } = require('stream/promises');

const rootDir = path.resolve(__dirname, '..');
const electronPkgDir = path.join(rootDir, 'node_modules', 'electron');
const distDir = path.join(electronPkgDir, 'dist');
const pathTxt = path.join(electronPkgDir, 'path.txt');

function getPlatformExecutable(platform) {
  switch (platform) {
    case 'darwin':
    case 'mas':
      return 'Electron.app/Contents/MacOS/Electron';
    case 'win32':
      return 'electron.exe';
    case 'linux':
    case 'freebsd':
    case 'openbsd':
      return 'electron';
    default:
      throw new Error(`Unsupported platform: ${platform}`);
  }
}

function getInstalledBinaryPath() {
  if (!fs.existsSync(pathTxt)) return null;
  const rel = fs.readFileSync(pathTxt, 'utf8').trim();
  if (!rel) return null;
  const full = path.join(distDir, rel);
  return fs.existsSync(full) ? full : null;
}

function computeSha256(filePath) {
  return new Promise((resolve, reject) => {
    const hash = crypto.createHash('sha256');
    const stream = fs.createReadStream(filePath);
    stream.on('data', (chunk) => hash.update(chunk));
    stream.on('end', () => resolve(hash.digest('hex')));
    stream.on('error', reject);
  });
}

async function downloadWithNativeFetch(url, destPath) {
  const res = await fetch(url, { redirect: 'follow' });
  if (!res.ok || !res.body) {
    throw new Error(`HTTP ${res.status} ${res.statusText} fetching ${url}`);
  }

  const totalBytes = Number(res.headers.get('content-length') || 0);
  let receivedBytes = 0;
  let lastLoggedPct = -1;

  const nodeReadable = Readable.fromWeb(res.body);
  nodeReadable.on('data', (chunk) => {
    receivedBytes += chunk.length;
    if (totalBytes > 0) {
      const pct = Math.floor((receivedBytes / totalBytes) * 100);
      if (pct >= lastLoggedPct + 10 || pct === 100) {
        lastLoggedPct = pct;
        const mbDone = (receivedBytes / 1048576).toFixed(1);
        const mbTotal = (totalBytes / 1048576).toFixed(1);
        process.stdout.write(`\r[Ulink Viewer] Downloading Electron: ${pct}% (${mbDone} / ${mbTotal} MB)   `);
      }
    }
  });

  await pipeline(nodeReadable, fs.createWriteStream(destPath));
  process.stdout.write('\n');
}

function downloadWithSystemCurl(url, destPath) {
  const curlCmd =
    process.platform === 'win32' && fs.existsSync('C:\\Windows\\System32\\curl.exe')
      ? 'C:\\Windows\\System32\\curl.exe'
      : 'curl';
  console.log(`[Ulink Viewer] Downloading via system curl (${curlCmd})...`);
  execFileSync(curlCmd, ['-fL', '--retry', '3', '-o', destPath, url], {
    stdio: 'inherit'
  });
}

async function extractZipArchive(zipPath, targetDir) {
  fs.rmSync(targetDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
  fs.mkdirSync(targetDir, { recursive: true });

  if (process.platform === 'win32') {
    const winTar = 'C:\\Windows\\System32\\tar.exe';
    if (fs.existsSync(winTar)) {
      execFileSync(winTar, ['-xf', zipPath, '-C', targetDir], { stdio: 'inherit' });
      return;
    }
    const psExe = 'C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe';
    const escapedZip = zipPath.replace(/'/g, "''");
    const escapedDest = targetDir.replace(/'/g, "''");
    execFileSync(
      psExe,
      [
        '-NoProfile',
        '-NonInteractive',
        '-Command',
        `Expand-Archive -LiteralPath '${escapedZip}' -DestinationPath '${escapedDest}' -Force`
      ],
      { stdio: 'inherit' }
    );
    return;
  }

  if (process.platform === 'darwin') {
    execFileSync('/usr/bin/ditto', ['-x', '-k', zipPath, targetDir], { stdio: 'inherit' });
    return;
  }

  // Linux / Unix: try unzip, then python3 zipfile, then bsdtar
  try {
    execFileSync('unzip', ['-q', '-o', zipPath, '-d', targetDir], { stdio: 'inherit' });
    return;
  } catch (_) {
    // fallback to python3 zipfile
  }

  try {
    execFileSync('python3', ['-m', 'zipfile', '-e', zipPath, targetDir], { stdio: 'inherit' });
    return;
  } catch (_) {
    // fallback to extract-zip
  }

  const extract = require('extract-zip');
  await extract(zipPath, { dir: targetDir });
}

async function ensureElectronBinary() {
  if (!fs.existsSync(electronPkgDir)) {
    console.error('\n[Ulink Viewer] Dependencies are not installed yet. Run:\n  npm install\n');
    process.exit(1);
  }

  const existing = getInstalledBinaryPath();
  if (existing) {
    return existing;
  }

  // Keep Node 26+ event loop explicitly ref'd until installation finishes
  const keepAlive = setInterval(() => {}, 1000);

  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(electronPkgDir, 'package.json'), 'utf8'));
    const version = pkg.version;
    const platform = os.platform();
    const arch = os.arch();
    const platformExec = getPlatformExecutable(platform);

    const zipName = `electron-v${version}-${platform}-${arch}.zip`;
    const mirrorBase =
      process.env.ELECTRON_MIRROR || 'https://github.com/electron/electron/releases/download/';
    const normalizedBase = mirrorBase.endsWith('/') ? mirrorBase : `${mirrorBase}/`;
    const downloadUrl = `${normalizedBase}v${version}/${zipName}`;

    let expectedSha = null;
    const checksumsPath = path.join(electronPkgDir, 'checksums.json');
    if (fs.existsSync(checksumsPath)) {
      const checksums = JSON.parse(fs.readFileSync(checksumsPath, 'utf8'));
      expectedSha = checksums[zipName] || null;
    }

    const tmpZip = path.join(os.tmpdir(), zipName);
    let needDownload = true;

    if (fs.existsSync(tmpZip) && expectedSha) {
      const cachedSha = await computeSha256(tmpZip).catch(() => '');
      if (cachedSha === expectedSha) {
        needDownload = false;
        console.log(`[Ulink Viewer] Using verified cached archive ${zipName}`);
      }
    }

    if (needDownload) {
      console.log(`[Ulink Viewer] Downloading Electron v${version} (${platform}-${arch})...`);
      fs.rmSync(tmpZip, { force: true });
      try {
        await downloadWithNativeFetch(downloadUrl, tmpZip);
      } catch (fetchErr) {
        console.warn(`[Ulink Viewer] Native fetch failed (${fetchErr.message}). Falling back to curl...`);
        fs.rmSync(tmpZip, { force: true });
        downloadWithSystemCurl(downloadUrl, tmpZip);
      }

      if (expectedSha) {
        const actualSha = await computeSha256(tmpZip);
        if (actualSha !== expectedSha) {
          fs.rmSync(tmpZip, { force: true });
          throw new Error(
            `Checksum mismatch for ${zipName} (expected ${expectedSha}, got ${actualSha})`
          );
        }
      }
    }

    console.log('[Ulink Viewer] Extracting Electron runtime...');
    await extractZipArchive(tmpZip, distDir);

    if (platform !== 'win32') {
      const binFull = path.join(distDir, platformExec);
      if (fs.existsSync(binFull)) {
        fs.chmodSync(binFull, 0o755);
      }
    }

    fs.writeFileSync(pathTxt, platformExec, 'utf8');

    const verifiedPath = getInstalledBinaryPath();
    if (!verifiedPath) {
      throw new Error(`Extracted archive did not contain expected binary: ${platformExec}`);
    }

    console.log('[Ulink Viewer] Electron runtime ready!');
    return verifiedPath;
  } finally {
    clearInterval(keepAlive);
  }
}

async function main() {
  const electronBinary = await ensureElectronBinary();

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
}

main().catch((err) => {
  console.error('\n[Ulink Viewer] Failed to launch Electron:', err.message || err);
  process.exit(1);
});
