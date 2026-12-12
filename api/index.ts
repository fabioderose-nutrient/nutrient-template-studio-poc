import type { IncomingMessage, ServerResponse } from 'node:http';
import path from 'node:path';
import { createApi } from '../server/api.js';

// Vercel Function: every /api/* request is rewritten to /api?__path=<rest> (see vercel.json).
const api = createApi({
  env: process.env,
  dataDir: '/tmp/template-data',
  seedDir: path.join(process.cwd(), 'templates'),
});

export default function handler(req: IncomingMessage, res: ServerResponse): void {
  const url = new URL(req.url ?? '/', 'http://localhost');
  const rest = url.searchParams.get('__path');
  if (rest !== null) {
    url.searchParams.delete('__path');
    req.url = `/api/${rest}${url.search}`;
  }
  api(req, res, () => {
    res.statusCode = 404;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ error: 'Not found.' }));
  });
}
