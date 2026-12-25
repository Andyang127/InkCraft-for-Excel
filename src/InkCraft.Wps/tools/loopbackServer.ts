import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';

export interface LoopbackHandle {
  host: '127.0.0.1';
  port: number;
  url: string;
  close: () => Promise<void>;
}

const MIME_MAP: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png'
};

export function startLoopbackServer(rootDir: string, port = 0): Promise<LoopbackHandle> {
  const resolvedRoot = path.resolve(rootDir);

  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      const rawUrl = (req.url || '/').split('?')[0];
      let decodedPath: string;
      try {
        decodedPath = decodeURIComponent(rawUrl);
      } catch {
        res.statusCode = 400;
        res.end('Bad Request');
        return;
      }

      if (decodedPath.includes('..')) {
        res.statusCode = 403;
        res.end('Forbidden');
        return;
      }

      const rel = decodedPath === '/' ? 'index.html' : decodedPath.replace(/^\/+/, '');
      const fullPath = path.resolve(resolvedRoot, rel);
      const rootPrefix = resolvedRoot.endsWith(path.sep) ? resolvedRoot : resolvedRoot + path.sep;
      if (fullPath !== resolvedRoot && !fullPath.startsWith(rootPrefix)) {
        res.statusCode = 403;
        res.end('Forbidden');
        return;
      }

      if (!fs.existsSync(fullPath) || !fs.statSync(fullPath).isFile()) {
        res.statusCode = 404;
        res.end('Not Found');
        return;
      }

      const ext = path.extname(fullPath).toLowerCase();
      res.statusCode = 200;
      res.setHeader('Content-Type', MIME_MAP[ext] ?? 'application/octet-stream');
      res.setHeader('Cache-Control', 'no-store');
      fs.createReadStream(fullPath).pipe(res);
    });

    server.on('error', reject);
    // Strict security boundary: bind ONLY to 127.0.0.1
    server.listen(port, '127.0.0.1', () => {
      const addr = server.address();
      if (!addr || typeof addr === 'string') {
        reject(new Error('Failed to bind loopback port'));
        return;
      }
      resolve({
        host: '127.0.0.1',
        port: addr.port,
        url: `http://127.0.0.1:${addr.port}/`,
        close: () =>
          new Promise<void>((resClose, rejClose) => {
            server.close((err) => (err ? rejClose(err) : resClose()));
          })
      });
    });
  });
}
