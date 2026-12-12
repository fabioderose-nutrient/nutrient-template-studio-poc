import { createReadStream } from 'node:fs';
import { stat } from 'node:fs/promises';
import { createServer } from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createGzip } from 'node:zlib';
import { createApi } from './api.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const distDir = path.join(root, 'dist');
const port = Number(process.env.PORT ?? 3000);

const MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.wasm': 'application/wasm',
  '.woff2': 'font/woff2',
};

const api = createApi({
  env: process.env,
  dataDir: path.resolve(process.env.DATA_DIR ?? path.join(root, 'data')),
  seedDir: path.join(root, 'templates'),
});

const server = createServer((req, res) => {
  api(req, res, async () => {
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.statusCode = 405;
      res.end();
      return;
    }
    const pathname = decodeURIComponent(new URL(req.url ?? '/', 'http://localhost').pathname);
    let file = path.join(distDir, path.normalize(pathname));
    if (!file.startsWith(distDir)) {
      res.statusCode = 403;
      res.end();
      return;
    }
    const info = await stat(file).catch(() => null);
    if (!info || info.isDirectory()) file = path.join(distDir, 'index.html');
    res.setHeader('Content-Type', MIME[path.extname(file)] ?? 'application/octet-stream');
    res.setHeader('Cache-Control', file.includes(`${path.sep}assets${path.sep}`) ? 'public, max-age=31536000, immutable' : 'no-cache');
    const stream = createReadStream(file).on('error', () => {
      res.statusCode = 404;
      res.end();
    });
    // The app bundle is about 6 MB: compress text files when the browser accepts gzip.
    const compressible = /\.(js|css|html|json|svg)$/.test(file);
    if (compressible && /\bgzip\b/.test(String(req.headers['accept-encoding'] ?? ''))) {
      res.setHeader('Content-Encoding', 'gzip');
      res.setHeader('Vary', 'Accept-Encoding');
      stream.pipe(createGzip()).pipe(res);
    } else {
      stream.pipe(res);
    }
  });
});

server.listen(port, () => {
  console.log(`Template Studio listening on http://localhost:${port}`);
  console.log(process.env.DOCUMENT_ENGINE_URL ? `Rendering with Document Engine at ${process.env.DOCUMENT_ENGINE_URL}` : 'No Document Engine configured: rendering in the browser.');
});
