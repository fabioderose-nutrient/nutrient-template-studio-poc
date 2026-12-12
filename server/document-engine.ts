const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** `version` comes from DOCUMENT_ENGINE_VERSION, for hosts that replace the `Server` header (Vercel does). */
export type EngineConfig = { url: string; apiToken: string; version?: string };

export class EngineError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly details?: unknown,
  ) {
    super(message);
  }
}

export function readEngineConfig(env: Record<string, string | undefined>): EngineConfig | null {
  const url = env.DOCUMENT_ENGINE_URL?.trim();
  const apiToken = env.DOCUMENT_ENGINE_API_TOKEN?.trim();
  const version = env.DOCUMENT_ENGINE_VERSION?.trim() || undefined;
  return url && apiToken ? { url: url.replace(/\/+$/, ''), apiToken, version } : null;
}

export async function engineVersion(config: EngineConfig): Promise<string | null> {
  try {
    const res = await fetch(`${config.url}/healthcheck`, { signal: AbortSignal.timeout(5000) });
    const server = res.headers.get('server') ?? '';
    return res.ok ? (server.match(/Document Engine\/([\w.-]+)/)?.[1] ?? config.version ?? 'unknown') : null;
  } catch {
    return null;
  }
}

async function call(config: EngineConfig, path: string, form: FormData, signal?: AbortSignal): Promise<Uint8Array<ArrayBuffer>> {
  let res: Response;
  try {
    res = await fetch(`${config.url}${path}`, {
      method: 'POST',
      headers: { Authorization: `Token token=${config.apiToken}` },
      body: form,
      signal,
    });
  } catch (error) {
    if (signal?.aborted) throw error;
    throw new EngineError(`Document Engine is not reachable at ${config.url}.`, 503);
  }
  if (!res.ok) {
    const text = await res.text();
    let details: unknown = text;
    try {
      details = JSON.parse(text);
    } catch {
      // Keep the raw text.
    }
    const message =
      details && typeof details === 'object' && 'details' in details ? String((details as { details: unknown }).details) : text;
    throw new EngineError(`Document Engine ${path} returned ${res.status}: ${message || res.statusText}`, res.status, details);
  }
  return new Uint8Array(await res.arrayBuffer());
}

/**
 * The same two calls a production generator makes:
 * 1. POST /api/process_office_template merges the JSON model into the DOCX template.
 * 2. POST /api/build converts the merged DOCX to PDF.
 */
export async function renderTemplate(
  config: EngineConfig,
  template: Blob,
  model: Record<string, unknown>,
  output: 'pdf' | 'docx',
  signal?: AbortSignal,
): Promise<{ bytes: Uint8Array<ArrayBuffer>; populateMs: number; buildMs: number }> {
  const started = performance.now();
  const populateForm = new FormData();
  populateForm.append('document', new Blob([template], { type: DOCX_MIME }), 'template.docx');
  populateForm.append(
    'model',
    new Blob([JSON.stringify({ config: { delimiter: { start: '{{', end: '}}' } }, model })], { type: 'application/json' }),
  );
  const populated = await call(config, '/api/process_office_template', populateForm, signal);
  const populateMs = performance.now() - started;
  if (output === 'docx') return { bytes: populated, populateMs, buildMs: 0 };

  const buildForm = new FormData();
  buildForm.append('document', new Blob([populated], { type: DOCX_MIME }), 'populated.docx');
  buildForm.append('instructions', JSON.stringify({ parts: [{ file: 'document' }] }));
  const pdf = await call(config, '/api/build', buildForm, signal);
  return { bytes: pdf, populateMs, buildMs: performance.now() - started - populateMs };
}
