import type { IncomingMessage, ServerResponse } from 'node:http';
import { Readable } from 'node:stream';
import { EngineError, engineVersion, readEngineConfig, renderTemplate } from './document-engine.js';
import { kerningFixEnabled, removeKerning } from './docx-fix.js';
import { BlobTemplateStore, useBlobStore } from './blob-store.js';
import { StoreError, TemplateStore, type Store } from './template-store.js';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const MAX_BODY_BYTES = 25 * 1024 * 1024;

type Next = (error?: unknown) => void;
export type ApiHandler = (req: IncomingMessage, res: ServerResponse, next: Next) => void;

class HttpError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
  }
}

function sendJson(res: ServerResponse, status: number, payload: unknown): void {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(payload));
}

async function readBody(req: IncomingMessage): Promise<Buffer> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of req) {
    const buf = typeof chunk === 'string' ? Buffer.from(chunk) : (chunk as Buffer);
    size += buf.byteLength;
    if (size > MAX_BODY_BYTES) throw new HttpError('Request body exceeds 25 MiB.', 413);
    chunks.push(buf);
  }
  return Buffer.concat(chunks);
}

async function readForm(req: IncomingMessage): Promise<FormData> {
  const length = Number(req.headers['content-length'] ?? 0);
  if (length > MAX_BODY_BYTES) throw new HttpError('Request body exceeds 25 MiB.', 413);
  const headers = new Headers();
  for (const [key, value] of Object.entries(req.headers)) {
    if (typeof value === 'string') headers.set(key, value);
  }
  const request = new Request('http://localhost/', {
    method: 'POST',
    headers,
    body: Readable.toWeb(req) as ReadableStream,
    duplex: 'half',
  } as RequestInit);
  try {
    return await request.formData();
  } catch {
    throw new HttpError('Expected a multipart/form-data body.', 400);
  }
}

function parseModel(raw: FormDataEntryValue | null): Record<string, unknown> {
  if (typeof raw !== 'string') throw new HttpError('Missing "model" field.', 400);
  let model: unknown;
  try {
    model = JSON.parse(raw);
  } catch {
    throw new HttpError('"model" must be valid JSON.', 400);
  }
  if (!model || typeof model !== 'object' || Array.isArray(model)) throw new HttpError('"model" must be a JSON object.', 400);
  return model as Record<string, unknown>;
}

function isDocx(bytes: Uint8Array): boolean {
  return bytes.byteLength > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

export type ApiOptions = {
  env: Record<string, string | undefined>;
  dataDir: string;
  seedDir: string;
};

export function createApi({ env, dataDir, seedDir }: ApiOptions): ApiHandler {
  const engine = readEngineConfig(env);
  const fixKerning = kerningFixEnabled(env);
  const normalize = (bytes: Uint8Array): Uint8Array => {
    if (!fixKerning) return bytes;
    try {
      return removeKerning(bytes).bytes;
    } catch {
      throw new HttpError('The file is not a valid .docx document.', 415);
    }
  };
  const store: Store = useBlobStore(env) ? new BlobTemplateStore(seedDir) : new TemplateStore(dataDir, seedDir);
  const licenseKeys = {
    documentAuthoring: env.DOCUMENT_AUTHORING_LICENSE_KEY?.trim() || null,
    webSdk: env.WEB_SDK_LICENSE_KEY?.trim() || null,
  };

  async function route(req: IncomingMessage, res: ServerResponse): Promise<boolean> {
    const url = new URL(req.url ?? '/', 'http://localhost');
    const parts = url.pathname.split('/').filter(Boolean);
    if (parts[0] !== 'api') return false;
    const method = req.method ?? 'GET';
    const [, resource, id, sub, subId] = parts;

    if (resource === 'config' && method === 'GET' && parts.length === 2) {
      const engineVer = engine ? await engineVersion(engine) : null;
      sendJson(res, 200, {
        renderer: engine ? 'document-engine' : 'browser',
        documentEngine: engine ? { reachable: engineVer !== null, version: engineVer } : null,
        licenseKeys,
      });
      return true;
    }

    if (resource === 'render' && method === 'POST' && parts.length === 2) {
      if (!engine) throw new HttpError('Document Engine is not configured on the server.', 501);
      const requested = url.searchParams.get('output') ?? 'pdf';
      if (requested !== 'pdf' && requested !== 'docx') throw new HttpError('"output" must be pdf or docx.', 400);
      const form = await readForm(req);
      const template = form.get('template');
      if (!(template instanceof Blob)) throw new HttpError('Missing "template" file.', 400);
      const model = parseModel(form.get('model'));
      const output = requested;
      const controller = new AbortController();
      res.on('close', () => {
        if (!res.writableEnded) controller.abort();
      });
      const templateBytes = normalize(new Uint8Array(await template.arrayBuffer()));
      const result = await renderTemplate(engine, new Blob([templateBytes as Uint8Array<ArrayBuffer>]), model, output, controller.signal);
      res.statusCode = 200;
      res.setHeader('Content-Type', output === 'pdf' ? 'application/pdf' : DOCX_MIME);
      res.setHeader('Cache-Control', 'no-store');
      res.setHeader('X-Populate-Ms', result.populateMs.toFixed(0));
      res.setHeader('X-Build-Ms', result.buildMs.toFixed(0));
      res.end(Buffer.from(result.bytes));
      return true;
    }

    if (resource !== 'templates') return false;

    if (!id && method === 'GET') {
      sendJson(res, 200, await store.list());
      return true;
    }
    if (id && !sub && method === 'GET') {
      sendJson(res, 200, await store.get(id));
      return true;
    }
    if (id && sub === 'versions' && subId && method === 'GET') {
      const requested = subId === 'latest' ? 'latest' : Number(subId);
      if (requested !== 'latest' && !Number.isInteger(requested)) throw new HttpError('Invalid version.', 400);
      const { bytes, version: v } = await store.readDocx(id, requested);
      res.statusCode = 200;
      res.setHeader('Content-Type', DOCX_MIME);
      res.setHeader('Cache-Control', 'no-store');
      res.setHeader('X-Template-Version', String(v));
      res.end(bytes);
      return true;
    }
    if (id && sub === 'versions' && !subId && method === 'POST') {
      const body = await readBody(req);
      if (!isDocx(body)) throw new HttpError('Body must be a .docx file.', 415);
      const bytes = Buffer.from(normalize(body));
      const base = req.headers['x-base-version'];
      const info = await store.saveVersion(id, bytes, {
        savedBy: decodeURIComponent(String(req.headers['x-saved-by'] ?? '')),
        note: decodeURIComponent(String(req.headers['x-note'] ?? '')),
        baseVersion: typeof base === 'string' && base !== '' ? Number(base) : null,
      });
      sendJson(res, 201, info);
      return true;
    }
    if (id && sub === 'sample-data' && method === 'GET') {
      res.statusCode = 200;
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Cache-Control', 'no-store');
      res.end(await store.readSampleData(id));
      return true;
    }
    if (id && sub === 'sample-data' && method === 'PUT') {
      const text = (await readBody(req)).toString('utf8');
      parseModel(text);
      await store.writeSampleData(id, text.endsWith('\n') ? text : `${text}\n`);
      sendJson(res, 200, { ok: true });
      return true;
    }
    return false;
  }

  return (req, res, next) => {
    route(req, res)
      .then((handled) => {
        if (handled) return;
        if ((req.url ?? '').startsWith('/api/')) sendJson(res, 404, { error: 'Not found.' });
        else next();
      })
      .catch((error: unknown) => {
        if (res.headersSent) {
          res.destroy();
          return;
        }
        if (error instanceof DOMException && error.name === 'AbortError') {
          res.destroy();
          return;
        }
        const status = error instanceof HttpError || error instanceof StoreError ? error.status : error instanceof EngineError ? (error.status === 503 ? 503 : 502) : 500;
        const details = error instanceof EngineError ? error.details : undefined;
        sendJson(res, status, { error: error instanceof Error ? error.message : String(error), details });
      });
  };
}
