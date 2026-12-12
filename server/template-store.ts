import { cp, mkdir, readdir, readFile, rename, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';

export type VersionInfo = { version: number; savedAt: string; savedBy: string; note: string; size: number };

export type TemplateRecord = {
  id: string;
  order?: number;
  name: string;
  category: string;
  description: string;
  versions: VersionInfo[];
};

export type TemplateSummary = Omit<TemplateRecord, 'versions'> & {
  currentVersion: number;
  updatedAt: string;
  updatedBy: string;
};

export class StoreError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
  }
}

export const ID_PATTERN = /^[a-z0-9][a-z0-9-]{0,63}$/;

export type SaveOptions = { savedBy: string; note: string; baseVersion: number | null };

/** The operations the API needs. TemplateStore keeps files on disk, BlobTemplateStore in Vercel Blob. */
export interface Store {
  list(): Promise<TemplateSummary[]>;
  get(id: string): Promise<TemplateRecord>;
  readDocx(id: string, version: number | 'latest'): Promise<{ bytes: Uint8Array; version: number }>;
  saveVersion(id: string, bytes: Uint8Array, options: SaveOptions): Promise<VersionInfo>;
  readSampleData(id: string): Promise<string>;
  writeSampleData(id: string, json: string): Promise<void>;
}

export function summarize({ versions, ...rest }: TemplateRecord): TemplateSummary {
  const last = versions[versions.length - 1];
  return { ...rest, currentVersion: last.version, updatedAt: last.savedAt, updatedBy: last.savedBy };
}

export function nextVersion(record: TemplateRecord, bytes: Uint8Array, options: SaveOptions): VersionInfo {
  const current = record.versions[record.versions.length - 1].version;
  if (options.baseVersion !== null && options.baseVersion !== current) {
    throw new StoreError(`Version ${current} was saved after you opened version ${options.baseVersion}.`, 409);
  }
  return {
    version: current + 1,
    savedAt: new Date().toISOString(),
    savedBy: options.savedBy.slice(0, 80) || 'Unknown user',
    note: options.note.slice(0, 200),
    size: bytes.byteLength,
  };
}

async function exists(p: string): Promise<boolean> {
  try {
    await stat(p);
    return true;
  } catch {
    return false;
  }
}

async function writeAtomic(file: string, data: string | Uint8Array): Promise<void> {
  const tmp = `${file}.${process.pid}.${Date.now()}.tmp`;
  await writeFile(tmp, data);
  await rename(tmp, file);
}

/**
 * Stands in for the customer's own template storage: every save is a new immutable version.
 * Document Engine never stores templates; the server sends the template with each render request.
 */
export class TemplateStore implements Store {
  private ready: Promise<void> | null = null;
  private queue: Promise<unknown> = Promise.resolve();

  constructor(
    private readonly dataDir: string,
    private readonly seedDir: string,
  ) {}

  async init(): Promise<void> {
    // Seed again if the data folder was removed while the server runs (for example to reset the demo).
    if (this.ready && !(await exists(this.dataDir))) this.ready = null;
    this.ready ??= this.seed().catch((error: unknown) => {
      this.ready = null;
      throw error;
    });
    return this.ready;
  }

  private async seed(): Promise<void> {
    await mkdir(this.dataDir, { recursive: true });
    for (const id of await readdir(this.seedDir)) {
      const src = path.join(this.seedDir, id);
      const dest = path.join(this.dataDir, id);
      if (!ID_PATTERN.test(id) || !(await exists(path.join(src, 'template.docx'))) || (await exists(dest))) continue;
      const meta = JSON.parse(await readFile(path.join(src, 'meta.json'), 'utf8')) as Omit<TemplateRecord, 'id' | 'versions'>;
      await mkdir(dest, { recursive: true });
      await cp(path.join(src, 'template.docx'), path.join(dest, 'v1.docx'));
      await cp(path.join(src, 'sample-data.json'), path.join(dest, 'sample-data.json'));
      const size = (await stat(path.join(dest, 'v1.docx'))).size;
      const record: TemplateRecord = {
        id,
        ...meta,
        versions: [{ version: 1, savedAt: new Date().toISOString(), savedBy: 'Initial import', note: 'Imported from Word', size }],
      };
      await writeAtomic(path.join(dest, 'record.json'), JSON.stringify(record, null, 2));
    }
  }

  private dir(id: string): string {
    if (!ID_PATTERN.test(id)) throw new StoreError('Invalid template id.', 400);
    return path.join(this.dataDir, id);
  }

  async get(id: string): Promise<TemplateRecord> {
    await this.init();
    const file = path.join(this.dir(id), 'record.json');
    if (!(await exists(file))) throw new StoreError(`Template "${id}" not found.`, 404);
    return JSON.parse(await readFile(file, 'utf8')) as TemplateRecord;
  }

  async list(): Promise<TemplateSummary[]> {
    await this.init();
    const ids = (await readdir(this.dataDir)).filter((id) => ID_PATTERN.test(id)).sort();
    const records = await Promise.all(ids.map((id) => this.get(id).catch(() => null)));
    return records
      .filter((r): r is TemplateRecord => r !== null)
      .sort((a, b) => (a.order ?? 99) - (b.order ?? 99) || a.name.localeCompare(b.name))
      .map(summarize);
  }

  async readDocx(id: string, version: number | 'latest'): Promise<{ bytes: Buffer; version: number }> {
    const record = await this.get(id);
    const v = version === 'latest' ? record.versions[record.versions.length - 1].version : version;
    if (!record.versions.some((info) => info.version === v)) throw new StoreError(`Version ${v} not found.`, 404);
    return { bytes: await readFile(path.join(this.dir(id), `v${v}.docx`)), version: v };
  }

  saveVersion(id: string, bytes: Uint8Array, options: SaveOptions): Promise<VersionInfo> {
    const task = this.queue.then(async () => {
      const record = await this.get(id);
      const info = nextVersion(record, bytes, options);
      await writeAtomic(path.join(this.dir(id), `v${info.version}.docx`), bytes);
      record.versions.push(info);
      await writeAtomic(path.join(this.dir(id), 'record.json'), JSON.stringify(record, null, 2));
      return info;
    });
    this.queue = task.catch(() => undefined);
    return task;
  }

  async readSampleData(id: string): Promise<string> {
    await this.get(id);
    return readFile(path.join(this.dir(id), 'sample-data.json'), 'utf8');
  }

  async writeSampleData(id: string, json: string): Promise<void> {
    await this.get(id);
    await writeAtomic(path.join(this.dir(id), 'sample-data.json'), json);
  }
}
