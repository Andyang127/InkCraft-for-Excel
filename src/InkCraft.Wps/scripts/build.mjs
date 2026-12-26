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
    path.join(rootDir, 'src', 'trendError.ts'),
    path.join(rootDir, 'src', 'settings.ts'),
    path.join(rootDir, 'src', 'about.ts'),
    path.join(rootDir, 'src', 'choiceDialog.ts'),
    path.join(rootDir, 'src', 'exportDialog.ts'),
    path.join(rootDir, 'src', 'chartParams.ts')
  ],
  outdir: distDir,
  bundle: true,
  format: 'iife',
  target: ['es2020'],
  sourcemap: false
});

for (const file of [
  'ribbon.xml',
  'index.html',
  'taskpane.html',
  'wizard.html',
  'trend-error.html',
  'settings.html',
  'about.html',
  'choice-dialog.html',
  'export-dialog.html',
  'chart-params.html'
]) {
  fs.copyFileSync(path.join(rootDir, file), path.join(distDir, file));
}

fs.copyFileSync(path.join(rootDir, 'src', 'ui', 'winui3.css'), path.join(distDir, 'winui3.css'));

// Copy shared brand icons + hero brand_logo into dist/images/
const srcIconsDir = path.join(repoRoot, 'shared', 'assets', 'icons');
const dstIconsDir = path.join(distDir, 'images');
fs.mkdirSync(dstIconsDir, { recursive: true });
if (fs.existsSync(srcIconsDir)) {
  for (const name of fs.readdirSync(srcIconsDir)) {
    if (name.endsWith('.png')) {
      fs.copyFileSync(path.join(srcIconsDir, name), path.join(dstIconsDir, name));
    }
  }
}
const heroLogo = path.join(repoRoot, 'shared', 'assets', 'inkcraft-logo-256.png');
if (fs.existsSync(heroLogo)) {
  fs.copyFileSync(heroLogo, path.join(dstIconsDir, 'brand_logo.png'));
}

console.log('Built WPS v0.1.0 bundle (with Frameless WinUI 3 Workbench, Dialogs, Wizard & 35+1 icons) in', distDir);
