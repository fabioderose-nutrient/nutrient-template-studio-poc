export type AppConfig = {
  renderer: 'document-engine' | 'browser';
  documentEngine: { reachable: boolean; version: string | null } | null;
  licenseKeys: { documentAuthoring: string | null; webSdk: string | null };
};

export type VersionInfo = { version: number; savedAt: string; savedBy: string; note: string; size: number };
export type TemplateSummary = {
  id: string;
  name: string;
  category: string;
  description: string;
  currentVersion: number;
  updatedAt: string;
  updatedBy: string;
};
export type TemplateRecord = Omit<TemplateSummary, 'currentVersion' | 'updatedAt' | 'updatedBy'> & { versions: VersionInfo[] };

export class ApiError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
  }
}

async function check(res: Response): Promise<Response> {
  if (res.ok) return res;
  const payload = (await res.json().catch(() => null)) as { error?: string } | null;
  throw new ApiError(payload?.error ?? `Request failed (${res.status})`, res.status);
}

export async function getConfig(): Promise<AppConfig> {
  try {
    return (await (await check(await fetch('/api/config', { cache: 'no-store' }))).json()) as AppConfig;
  } catch {
    return { renderer: 'browser', documentEngine: null, licenseKeys: { documentAuthoring: null, webSdk: null } };
  }
}

export async function listTemplates(): Promise<TemplateSummary[]> {
  return (await (await check(await fetch('/api/templates'))).json()) as TemplateSummary[];
}

export async function getTemplate(id: string): Promise<TemplateRecord> {
  return (await (await check(await fetch(`/api/templates/${id}`))).json()) as TemplateRecord;
}

export async function getTemplateDocx(id: string, version: number | 'latest'): Promise<{ bytes: ArrayBuffer; version: number }> {
  const res = await check(await fetch(`/api/templates/${id}/versions/${version}`, { cache: 'no-store' }));
  return { bytes: await res.arrayBuffer(), version: Number(res.headers.get('X-Template-Version')) };
}

export async function saveTemplateVersion(
  id: string,
  docx: ArrayBuffer,
  options: { savedBy: string; note: string; baseVersion: number },
): Promise<VersionInfo> {
  const res = await check(
    await fetch(`/api/templates/${id}/versions`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'X-Saved-By': encodeURIComponent(options.savedBy),
        'X-Note': encodeURIComponent(options.note),
        'X-Base-Version': String(options.baseVersion),
      },
      body: docx,
    }),
  );
  return (await res.json()) as VersionInfo;
}

export async function getSampleData(id: string): Promise<string> {
  return (await check(await fetch(`/api/templates/${id}/sample-data`, { cache: 'no-store' }))).text();
}

export async function saveSampleData(id: string, json: string): Promise<void> {
  await check(await fetch(`/api/templates/${id}/sample-data`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: json }));
}

export async function renderOnServer(
  docx: ArrayBuffer,
  model: Record<string, unknown>,
  output: 'pdf' | 'docx',
  signal?: AbortSignal,
): Promise<{ bytes: ArrayBuffer; populateMs: number; buildMs: number }> {
  const form = new FormData();
  form.append('template', new Blob([docx]), 'template.docx');
  form.append('model', JSON.stringify(model));
  const res = await check(await fetch(`/api/render?output=${output}`, { method: 'POST', body: form, signal }));
  return {
    bytes: await res.arrayBuffer(),
    populateMs: Number(res.headers.get('X-Populate-Ms') ?? 0),
    buildMs: Number(res.headers.get('X-Build-Ms') ?? 0),
  };
}
