import assert from 'node:assert/strict';
import { test } from 'node:test';
import { analyze, parseTags, snippetFor, type Segment } from '../src/fields';

const body = (text: string): Segment[] => [{ text, part: 'body' }];
const field = (text: string, data: Record<string, unknown>, raw: string) =>
  analyze(body(text), data as never).fields.find((f) => f.raw === raw);

test('parses every tag kind and prefix', () => {
  const { tags, issues } = parseTags(body('{{a.b}} {{#list}}{{x}}{{/list}} {{^flag}}no{{/flag}} {{%logo}} {{p#items}}{{t}}{{/items}}'));
  assert.equal(issues.length, 0);
  assert.deepEqual(
    tags.map((t) => [t.kind, t.name, t.prefix]),
    [
      ['value', 'a.b', ''],
      ['section', 'list', ''],
      ['value', 'x', ''],
      ['close', 'list', ''],
      ['inverse', 'flag', ''],
      ['close', 'flag', ''],
      ['image', 'logo', ''],
      ['section', 'items', 'p'],
      ['value', 't', ''],
      ['close', 'items', ''],
    ],
  );
});

test('flags the syntax that Document Engine renders blank', () => {
  const messages = analyze(body('{{ name }} {{items.0.label}} {{#xs}}{{.}}{{/xs}}'), { name: 'A', items: [], xs: [] }).issues.map((i) => i.message);
  assert.ok(messages.some((m) => m.includes('{{ name }} has spaces')));
  assert.ok(messages.some((m) => m.includes('list index')));
  assert.ok(messages.some((m) => m.includes('{{.}}')));
});

test('flags sections that are not closed or closed with another name', () => {
  const unclosed = analyze(body('{{#promo}}Offer'), {}).issues;
  assert.ok(unclosed.some((i) => i.severity === 'error' && i.message.includes('never closed')));
  const stray = analyze(body('{{#a}}x{{/b}}'), {}).issues.map((i) => i.message);
  assert.ok(stray.some((m) => m.includes('{{/b}} has no matching')));
  assert.ok(stray.some((m) => m.includes('{{#a}} is never closed')));
  const crossed = analyze(body('{{#a}}{{#b}}x{{/a}}'), {}).issues;
  assert.ok(crossed.some((i) => i.severity === 'error' && i.message.includes('{{#b}} is closed by {{/a}} instead of {{/b}}')));
});

test('resolves values, missing fields and loop items', () => {
  const data = { borrower: { name: 'Jordan' }, payments: [{ n: 1 }, { n: 2 }], bank: 'Summit' };
  assert.equal(field('{{borrower.name}}', data, '{{borrower.name}}')?.status, 'ok');
  assert.equal(field('{{borrower.phone}}', data, '{{borrower.phone}}')?.status, 'missing');
  const loop = analyze(body('{{#payments}}{{n}} {{bank}}{{/payments}}'), data as never).fields;
  assert.match(loop.find((f) => f.raw === '{{#payments}}')!.detail, /Repeats 2 time/);
  assert.equal(loop.find((f) => f.raw === '{{n}}')!.status, 'ok');
  assert.equal(loop.find((f) => f.raw === '{{bank}}')!.status, 'ok', 'outer fields resolve inside a loop');
});

test('marks a condition on text or a number as invalid, like Document Engine evaluates it', () => {
  assert.equal(field('{{#flag}}x{{/flag}}', { flag: true }, '{{#flag}}')?.status, 'ok');
  assert.equal(field('{{#flag}}x{{/flag}}', { flag: 'true' }, '{{#flag}}')?.status, 'ok');
  assert.equal(field('{{#flag}}x{{/flag}}', { flag: 'yes' }, '{{#flag}}')?.status, 'invalid');
  assert.equal(field('{{#flag}}x{{/flag}}', { flag: 3 }, '{{#flag}}')?.status, 'invalid');
});

test('lists the data paths and builds snippets to insert', () => {
  const { dataPaths } = analyze(body('{{a}}'), { a: 1, list: [{ x: 1 }], logo: { _type: 'image', source: 'base64', format: 'png', data: '' } } as never);
  const byPath = Object.fromEntries(dataPaths.map((p) => [p.path, p]));
  assert.equal(byPath.a.used, true);
  assert.equal(byPath.list.kind, 'list');
  assert.equal(snippetFor(byPath.list), '{{#list}}{{/list}}');
  assert.equal(snippetFor(byPath.logo), '{{%logo}}');
});
