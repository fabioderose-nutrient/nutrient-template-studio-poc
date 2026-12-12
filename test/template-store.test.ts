import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { test } from 'node:test';
import { StoreError, TemplateStore } from '../server/template-store';

async function setup() {
  const root = await mkdtemp(path.join(tmpdir(), 'template-store-'));
  const seed = path.join(root, 'seed', 'loan-notice');
  await mkdir(seed, { recursive: true });
  await writeFile(path.join(seed, 'template.docx'), 'PK-v1');
  await writeFile(path.join(seed, 'sample-data.json'), '{"a":1}\n');
  await writeFile(path.join(seed, 'meta.json'), JSON.stringify({ name: 'Loan notice', category: 'Test', description: 'Test template' }));
  return { root, store: new TemplateStore(path.join(root, 'data'), path.join(root, 'seed')) };
}

test('seeds version 1 and saves new versions', async () => {
  const { root, store } = await setup();
  try {
    const [summary] = await store.list();
    assert.equal(summary.id, 'loan-notice');
    assert.equal(summary.currentVersion, 1);
    const info = await store.saveVersion('loan-notice', Buffer.from('PK-v2'), { savedBy: 'QA', note: 'Edit', baseVersion: 1 });
    assert.equal(info.version, 2);
    const latest = await store.readDocx('loan-notice', 'latest');
    assert.equal(latest.version, 2);
    assert.equal(Buffer.from(latest.bytes).toString(), 'PK-v2');
    assert.equal(Buffer.from((await store.readDocx('loan-notice', 1)).bytes).toString(), 'PK-v1');
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('rejects a save based on an old version with 409', async () => {
  const { root, store } = await setup();
  try {
    await store.saveVersion('loan-notice', Buffer.from('PK-v2'), { savedBy: 'A', note: '', baseVersion: 1 });
    await assert.rejects(
      store.saveVersion('loan-notice', Buffer.from('PK-v3'), { savedBy: 'B', note: '', baseVersion: 1 }),
      (error: unknown) => error instanceof StoreError && error.status === 409,
    );
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('serializes concurrent saves without losing a version', async () => {
  const { root, store } = await setup();
  try {
    const saves = await Promise.all(
      Array.from({ length: 5 }, (_, i) => store.saveVersion('loan-notice', Buffer.from(`PK-${i}`), { savedBy: 'QA', note: '', baseVersion: null })),
    );
    assert.deepEqual(saves.map((s) => s.version).sort(), [2, 3, 4, 5, 6]);
    const record = JSON.parse(await readFile(path.join(root, 'data', 'loan-notice', 'record.json'), 'utf8'));
    assert.equal(record.versions.length, 6);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('rejects ids that could leave the data folder', async () => {
  const { root, store } = await setup();
  try {
    await assert.rejects(store.get('../etc'), (error: unknown) => error instanceof StoreError && error.status === 400);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
