import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { startLoopbackServer } from '../../src/InkCraft.Wps/tools/loopbackServer';

function httpGet(url: string): Promise<{ status: number; body: string }> {
  return new Promise((resolve, reject) => {
    http.get(url, (res) => {
      let body = '';
      res.on('data', (chunk) => { body += chunk; });
      res.on('end', () => resolve({ status: res.statusCode ?? 0, body }));
    }).on('error', reject);
  });
}

describe('loopbackServer', () => {
  it('bindsStrictlyTo127001_ServesIndexHtml_AndBlocksPathTraversal', async () => {
    const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'inkcraft-loopback-'));
    fs.writeFileSync(path.join(tmpRoot, 'index.html'), '<h1>InkCraft</h1>', 'utf8');
    const handle = await startLoopbackServer(tmpRoot, 0);
    try {
      expect(handle.host).toBe('127.0.0.1');
      expect(handle.url.startsWith('http://127.0.0.1:')).toBe(true);

      const ok = await httpGet(`${handle.url}index.html`);
      expect(ok.status).toBe(200);
      expect(ok.body).toContain('InkCraft');

      const blocked = await httpGet(`${handle.url}../package.json`);
      expect([403, 404]).toContain(blocked.status);
    } finally {
      await handle.close();
      fs.rmSync(tmpRoot, { recursive: true, force: true });
    }
  });
});
