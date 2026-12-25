import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const repoRoot = path.resolve(rootDir, '..', '..');
const distDir = path.join(rootDir, 'dist');

fs.rmSync(distDir, { recursive: true, force: true });
fs.mkdirSync(distDir, { recursive: true });

await esbuild.build({
  entryPoints: [
    path.join(rootDir, 'src', 'ribbonHandlers.ts'),
    path.join(rootDir, 'src', 'taskpane.ts'),
    path.join(rootDir, 'src', 'wizard.ts'),
    path.join(rootDir, 'src', 'trendError.ts')
  ],
  outdir: distDir,
  bundle: true,
  format: 'iife',
  target: ['es2020'],
  sourcemap: false
});

for (const file of ['ribbon.xml', 'index.html', 'taskpane.html', 'wizard.html', 'trend-error.html']) {
  fs.copyFileSync(path.join(rootDir, file), path.join(distDir, file));
}

fs.copyFileSync(path.join(rootDir, 'src', 'ui', 'winui3.css'), path.join(distDir, 'winui3.css'));

// Copy shared brand icons into dist/images/ (WPS JSAPI standard getImage relative folder)
const srcIconsDir = path.join(repoRoot, 'shared', 'assets', 'icons');
const dstIconsDir = path.join(distDir, 'images');
if (fs.existsSync(srcIconsDir)) {
  fs.mkdirSync(dstIconsDir, { recursive: true });
  for (const name of fs.readdirSync(srcIconsDir)) {
    if (name.endsWith('.png')) {
      fs.copyFileSync(path.join(srcIconsDir, name), path.join(dstIconsDir, name));
    }
  }
}

console.log('Built WPS M2 bundle (with Wizard & Ribbon icons) in', distDir);
