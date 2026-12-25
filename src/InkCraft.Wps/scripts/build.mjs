import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const distDir = path.join(rootDir, 'dist');

fs.rmSync(distDir, { recursive: true, force: true });
fs.mkdirSync(distDir, { recursive: true });

await esbuild.build({
  entryPoints: [
    path.join(rootDir, 'src', 'ribbonHandlers.ts'),
    path.join(rootDir, 'src', 'taskpane.ts')
  ],
  outdir: distDir,
  bundle: true,
  format: 'iife',
  target: ['es2020'],
  sourcemap: false
});

for (const file of ['ribbon.xml', 'index.html', 'taskpane.html']) {
  fs.copyFileSync(path.join(rootDir, file), path.join(distDir, file));
}

console.log('Built WPS PoC bundle in', distDir);
