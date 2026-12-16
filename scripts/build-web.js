'use strict';

const fs = require('fs');
const path = require('path');
const esbuild = require('esbuild');

const rootDir = path.resolve(__dirname, '..');
const publicDir = path.join(rootDir, 'public');

async function build() {
  fs.mkdirSync(publicDir, { recursive: true });

  await esbuild.build({
    entryPoints: [path.join(rootDir, 'src/web-app.js')],
    bundle: true,
    outfile: path.join(publicDir, 'bundle.js'),
    format: 'iife',
    platform: 'browser',
    target: ['es2020'],
    sourcemap: false,
    minify: true,
    legalComments: 'none'
  });

  fs.copyFileSync(path.join(rootDir, 'src/index.html'), path.join(publicDir, 'index.html'));
  fs.copyFileSync(path.join(rootDir, 'src/styles.css'), path.join(publicDir, 'styles.css'));

  console.log('Built web bundle into ./public');
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
