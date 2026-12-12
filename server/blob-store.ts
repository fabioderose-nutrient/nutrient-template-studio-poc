import { readdir, readFile } from 'node:fs/promises';
import path from 'node:path';
import { BlobPreconditionFailedError, get, put } from '@vercel/blob';
import {
  ID_PATTERN,
  nextVersion,
  StoreError,
  summarize,
  type SaveOptions,
  type Store,
  type TemplateRecord,
  type VersionInfo,
} from './template-store.js';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** The record as stored in the blob store: each version also has the pathname of its file. */
type StoredRecord = TemplateRecord & { files: Record<string, string> };

async function readBlob(pathname: string, useCache: boolean): Promise<{ bytes: Uint8Array; etag: string } | null> {
  const result = await get(pathname, { access: 'private', useCache });
  if (!result || result.statusCode !== 200) return null;
  return { bytes: new Uint8Array(await new Response(result.stream).arrayBuffer()), etag: result.blob.etag };
}

function isConflict(error: unknown): boolean {
  return error instanceof BlobPreconditionFailedError || (error instanceof Error && /already exists/i.test(error.message));
}

/**
 * Template storage in a private Vercel Blob store, for serverless hosting where the disk is not kept.
 *
 * Version files never change: each save writes a new file with a random name, then commits it by
 * writing `record.json` only if it did not change since it was read (ETag check). When two users
 * save at the same time, one of them gets the same 409 conflict as with the disk store.
 */
export class BlobTemplateStore implements Store {
  /** Seeding in progress, so that parallel requests seed a template only once. */
  private seeded = new Map<string, Promise<void>>();

  constructor(
    private readonly seedDir: string,
    private readonly prefix = 'templates',
  ) {}

  private key(id: string, name: string): string {
    if (!ID_PATTERN.test(id)) throw new StoreError('Invalid template id.', 400);
    return `${this.prefix}/${id}/${name}`;
  }

  private async seedIds(): Promise<string[]> {
    const ids = await readdir(this.seedDir);
    return ids.filter((id) => ID_PATTERN.test(id)).sort();
  }

  /** Copies a sample template from the deployment into the store the first time it is used. */
  private seed(id: string): Promise<void> {
    let task = this.seeded.get(id);
    if (!task) {
      task = (async () => {
        if (await readBlob(this.key(id, 'record.json'), false)) return;
        const src = path.join(this.seedDir, id);
        const docx = await readFile(path.join(src, 'template.docx')).catch(() => null);
        if (!docx) throw new StoreError(`Template "${id}" not found.`, 404);
        const meta = JSON.parse(await readFile(path.join(src, 'meta.json'), 'utf8')) as Omit<TemplateRecord, 'id' | 'versions'>;
        const file = await put(this.key(id, 'v1.docx'), docx, { access: 'private', addRandomSuffix: true, contentType: DOCX_MIME });
        await put(this.key(id, 'sample-data.json'), await readFile(path.join(src, 'sample-data.json')), {
          access: 'private',
          allowOverwrite: true,
          contentType: 'application/json',
        });
        const record: StoredRecord = {
          id,
          ...meta,
          versions: [{ version: 1, savedAt: new Date().toISOString(), savedBy: 'Initial import', note: 'Imported from Word', size: docx.byteLength }],
          files: { '1': file.pathname },
        };
        try {
          await put(this.key(id, 'record.json'), JSON.stringify(record, null, 2), { access: 'private', contentType: 'application/json' });
        } catch (error) {
          // Another instance seeded the same template first: keep its record.
          if (!isConflict(error)) throw error;
        }
      })().finally(() => this.seeded.delete(id));
      this.seeded.set(id, task);
    }
    return task;
  }

  private async readRecord(id: string): Promise<{ record: StoredRecord; etag: string }> {
    const key = this.key(id, 'record.json');
    let blob = await readBlob(key, false);
    if (!blob) {
      await this.seed(id);
      blob = await readBlob(key, false);
    }
    if (!blob) throw new StoreError(`Template "${id}" not found.`, 404);
    return { record: JSON.parse(new TextDecoder().decode(blob.bytes)) as StoredRecord, etag: blob.etag };
  }

  async get(id: string): Promise<TemplateRecord> {
    const { files: _files, ...record } = (await this.readRecord(id)).record;
    return record;
  }

  async list() {
    const records = await Promise.all((await this.seedIds()).map((id) => this.get(id).catch(() => null)));
    return records
      .filter((r): r is TemplateRecord => r !== null)
      .sort((a, b) => (a.order ?? 99) - (b.order ?? 99) || a.name.localeCompare(b.name))
      .map(summarize);
  }

  async readDocx(id: string, version: number | 'latest'): Promise<{ bytes: Uint8Array; version: number }> {
    const { record } = await this.readRecord(id);
    const v = version === 'latest' ? record.versions[record.versions.length - 1].version : version;
    const file = record.files[String(v)];
    if (!file) throw new StoreError(`Version ${v} not found.`, 404);
    // Version files never change, so the cached copy is always correct.
    const blob = await readBlob(file, true);
    if (!blob) throw new StoreError(`The file of version ${v} is missing.`, 500);
    return { bytes: blob.bytes, version: v };
  }

  async saveVersion(id: string, bytes: Uint8Array, options: SaveOptions): Promise<VersionInfo> {
    const { record, etag } = await this.readRecord(id);
    const info = nextVersion(record, bytes, options);
    const file = await put(this.key(id, `v${info.version}.docx`), Buffer.from(bytes), {
      access: 'private',
      addRandomSuffix: true,
      contentType: DOCX_MIME,
    });
    record.versions.push(info);
    record.files[String(info.version)] = file.pathname;
    try {
      await put(this.key(id, 'record.json'), JSON.stringify(record, null, 2), {
        access: 'private',
        ifMatch: etag,
        contentType: 'application/json',
      });
    } catch (error) {
      if (!isConflict(error)) throw error;
      const latest = (await this.readRecord(id)).record.versions.at(-1)?.version ?? info.version;
      throw new StoreError(`Version ${latest} was saved after you opened version ${info.version - 1}.`, 409);
    }
    return info;
  }

  async readSampleData(id: string): Promise<string> {
    await this.readRecord(id);
    const blob = await readBlob(this.key(id, 'sample-data.json'), false);
    if (!blob) throw new StoreError(`Test data of "${id}" not found.`, 404);
    return new TextDecoder().decode(blob.bytes);
  }

  async writeSampleData(id: string, json: string): Promise<void> {
    await this.readRecord(id);
    await put(this.key(id, 'sample-data.json'), json, { access: 'private', allowOverwrite: true, contentType: 'application/json' });
  }
}

/** Uses Vercel Blob when the deployment has a connected Blob store, and the disk otherwise. */
export function useBlobStore(env: Record<string, string | undefined>): boolean {
  if (env.TEMPLATE_STORAGE) return env.TEMPLATE_STORAGE === 'blob';
  return Boolean(env.BLOB_STORE_ID || env.BLOB_READ_WRITE_TOKEN);
}
