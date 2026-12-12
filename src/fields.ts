/**
 * Static checks for Document Engine Office templates ({{ }} delimiters).
 * The rules mirror what Document Engine 1.21.0 does at generation time; it reports none of these
 * problems itself and renders blanks or ignores the broken section instead.
 */

export type Part = 'body' | 'header' | 'footer';
export type Segment = { text: string; part: Part };

export type TagKind = 'value' | 'section' | 'inverse' | 'close' | 'image';
export type Tag = { raw: string; kind: TagKind; name: string; prefix: string; part: Part };

export type Issue = { severity: 'error' | 'warning'; message: string; raw?: string };
export type FieldStatus = 'ok' | 'missing' | 'unchecked' | 'invalid';
export type FieldRow = {
  raw: string;
  kind: TagKind;
  name: string;
  scope: string[];
  status: FieldStatus;
  detail: string;
  count: number;
};
export type DataPath = { path: string; kind: 'value' | 'list' | 'object' | 'image'; used: boolean };
export type Analysis = { fields: FieldRow[]; issues: Issue[]; dataPaths: DataPath[] };

const TAG = /\{\{([^{}]*)\}\}/g;
const NAME = /^[A-Za-z0-9_][A-Za-z0-9_.-]*$/;

type Json = unknown;
type Context = { value: Json; path: string[]; unchecked?: boolean };

function isObject(v: Json): v is Record<string, Json> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

function isImage(v: Json): boolean {
  return isObject(v) && v._type === 'image';
}

/** Merges list items so a field counts as present when any item has it; the first item's values win. */
function mergeItems(items: Json[]): Record<string, Json> {
  return Object.assign({}, ...items.filter(isObject).reverse()) as Record<string, Json>;
}

function preview(v: Json): string {
  if (v === null) return 'null';
  if (Array.isArray(v)) return `${v.length} item${v.length === 1 ? '' : 's'}`;
  if (isImage(v)) return 'image';
  if (isObject(v)) return 'object';
  const s = String(v);
  return s.length > 48 ? `${s.slice(0, 47)}…` : s;
}

export function parseTags(segments: Segment[]): { tags: Tag[]; issues: Issue[] } {
  const tags: Tag[] = [];
  const issues: Issue[] = [];
  for (const { text, part } of segments) {
    const stripped = text.replace(TAG, (m) => ' '.repeat(m.length));
    const openAt = stripped.indexOf('{{');
    if (openAt >= 0) {
      issues.push({
        severity: 'error',
        message: `"${stripped.slice(openAt, openAt + 30).trim()}" has no closing }}. Document Engine prints it as plain text.`,
        raw: text.slice(openAt, openAt + 30).trim(),
      });
    } else if (stripped.includes('}}')) {
      issues.push({ severity: 'warning', message: 'A stray }} has no opening {{.' });
    }
    for (const match of text.matchAll(TAG)) {
      const raw = match[0];
      const inner = match[1];
      if (inner.trim() === '') {
        issues.push({ severity: 'error', message: 'Empty field {{}}.', raw });
        continue;
      }
      if (inner !== inner.trim()) {
        issues.push({ severity: 'error', message: `${raw} has spaces inside the braces. Document Engine renders it blank: write {{${inner.trim()}}}.`, raw });
        continue;
      }
      const m = inner.match(/^(%%|%|(?:p|r|tr)?#|\^|\/)?(.*)$/)!;
      const marker = m[1] ?? '';
      const name = m[2];
      const kind: TagKind = marker.startsWith('%') ? 'image' : marker.endsWith('#') ? 'section' : marker === '^' ? 'inverse' : marker === '/' ? 'close' : 'value';
      if (name === '.' || name === 'this') {
        issues.push({ severity: 'error', message: `${raw} is not supported. Loop over a list of objects and name the field, for example {{text}}.`, raw });
        continue;
      }
      if (/\.\d+(\.|$)/.test(name)) {
        issues.push({ severity: 'error', message: `${raw} uses a list index. Document Engine does not support indexes and renders it blank.`, raw });
        continue;
      }
      if (!NAME.test(name)) {
        issues.push({ severity: 'error', message: `${raw} contains characters that are not allowed in a field name.`, raw });
        continue;
      }
      tags.push({ raw, kind, name, prefix: marker.replace(/[#%^/]/g, ''), part });
    }
  }
  return { tags, issues };
}

function checkStructure(tags: Tag[], issues: Issue[]): void {
  for (const part of ['body', 'header', 'footer'] as Part[]) {
    const stack: Tag[] = [];
    for (const tag of tags.filter((t) => t.part === part)) {
      if (tag.kind === 'section' || tag.kind === 'inverse') stack.push(tag);
      if (tag.kind !== 'close') continue;
      const at = stack.map((t) => t.name).lastIndexOf(tag.name);
      if (at < 0) {
        issues.push({ severity: 'error', message: `${tag.raw} has no matching {{#${tag.name}}} before it.`, raw: tag.raw });
        continue;
      }
      for (const open of stack.splice(at).slice(1)) {
        issues.push({ severity: 'error', message: `${open.raw} is closed by ${tag.raw} instead of {{/${open.name}}}. Document Engine reports no error and ignores the section: its content always shows, once.`, raw: open.raw });
      }
    }
    for (const open of stack) {
      issues.push({ severity: 'error', message: `${open.raw} is never closed with {{/${open.name}}}. Document Engine reports no error and ignores the section: its content always shows, once.`, raw: open.raw });
    }
  }
}

function resolve(name: string, contexts: Context[]): { found: boolean; value?: Json; path: string[]; unchecked: boolean } {
  const [head, ...rest] = name.split('.');
  for (let i = contexts.length - 1; i >= 0; i--) {
    const ctx = contexts[i];
    if (ctx.unchecked) return { found: false, path: [], unchecked: true };
    if (!isObject(ctx.value) || !Object.prototype.hasOwnProperty.call(ctx.value, head)) continue;
    let value: Json = ctx.value[head];
    const path = [...ctx.path, head];
    for (const segment of rest) {
      if (!isObject(value) || !Object.prototype.hasOwnProperty.call(value, segment)) return { found: false, path, unchecked: false };
      value = value[segment];
      path.push(segment);
    }
    return { found: true, value, path, unchecked: false };
  }
  return { found: false, path: [], unchecked: false };
}

function collectDataPaths(value: Json, prefix: string[], out: Map<string, DataPath['kind']>): void {
  if (isImage(value)) {
    out.set(prefix.join('.'), 'image');
    return;
  }
  if (Array.isArray(value)) {
    out.set(prefix.join('.'), 'list');
    const merged = mergeItems(value);
    for (const key of Object.keys(merged)) collectDataPaths(merged[key], [...prefix, '[]', key], out);
    return;
  }
  if (isObject(value)) {
    if (prefix.length) out.set(prefix.join('.'), 'object');
    for (const key of Object.keys(value)) collectDataPaths(value[key], [...prefix, key], out);
    return;
  }
  out.set(prefix.join('.'), 'value');
}

export function analyze(segments: Segment[], data: Record<string, Json>): Analysis {
  const { tags, issues } = parseTags(segments);
  checkStructure(tags, issues);

  const rows = new Map<string, FieldRow>();
  const used = new Set<string>();
  const addRow = (row: Omit<FieldRow, 'count'>) => {
    const key = `${row.scope.join('>')}|${row.raw}`;
    const existing = rows.get(key);
    if (existing) existing.count += 1;
    else rows.set(key, { ...row, count: 1 });
  };

  for (const part of ['body', 'header', 'footer'] as Part[]) {
    const contexts: Context[] = [{ value: data, path: [] }];
    const scopes: { name: string; pushed: boolean }[] = [];
    for (const tag of tags.filter((t) => t.part === part)) {
      const scope = scopes.map((s) => s.name);
      if (tag.kind === 'close') {
        const at = scopes.map((s) => s.name).lastIndexOf(tag.name);
        if (at >= 0) {
          for (const s of scopes.splice(at)) if (s.pushed) contexts.pop();
        }
        continue;
      }
      const r = resolve(tag.name, contexts);
      if (r.found) used.add(r.path.join('.'));
      let status: FieldStatus = r.unchecked ? 'unchecked' : r.found ? 'ok' : 'missing';
      let detail = r.unchecked ? 'Cannot check: the list is empty in the test data' : '';
      let push: Context | null = null;

      if (tag.kind === 'value') {
        if (!r.found && !r.unchecked) detail = 'No value in the test data: renders blank';
        else if (r.found && (isObject(r.value) || Array.isArray(r.value))) {
          status = 'invalid';
          detail = `Is ${Array.isArray(r.value) ? 'a list' : 'an object'}, not text. Use {{#${tag.name}}}…{{/${tag.name}}}`;
        } else if (r.found) detail = r.value === '' || r.value === null ? 'Empty value: renders blank' : preview(r.value);
      } else if (tag.kind === 'image') {
        if (!r.found && !r.unchecked) detail = 'No image in the test data: nothing is inserted';
        else if (r.found && !isImage(r.value)) {
          status = 'invalid';
          detail = 'Needs an image object: {"_type":"image","source":"base64","format":"png","data":"…"}';
        } else if (r.found) detail = 'Image';
      } else {
        const inverse = tag.kind === 'inverse';
        if (!r.found && !r.unchecked) {
          detail = inverse ? 'No value: the content is shown' : 'No value: the section is hidden';
        } else if (r.found && Array.isArray(r.value)) {
          detail = inverse
            ? `List with ${r.value.length} item(s): content ${r.value.length ? 'hidden' : 'shown'}`
            : `Repeats ${r.value.length} time(s)${tag.prefix ? ` (${tag.prefix}#)` : ''}`;
          if (!inverse) push = r.value.length ? { value: mergeItems(r.value), path: [...r.path, '[]'] } : { value: null, path: [], unchecked: true };
        } else if (r.found && isObject(r.value)) {
          detail = inverse ? 'Object: content hidden' : 'Object scope';
          if (!inverse) push = { value: r.value, path: r.path };
        } else if (r.found) {
          // Document Engine 1.21.0 treats only true (or the text "true") as true for a scalar.
          // Other texts and all numbers count as false, even when they are not empty.
          const shown = r.value === true || r.value === 'true';
          detail = `${preview(r.value)}: content ${shown !== inverse ? 'shown' : 'hidden'}`;
          const surprising = typeof r.value === 'number' || (typeof r.value === 'string' && r.value !== '' && r.value !== 'true' && r.value !== 'false');
          if (surprising) {
            status = 'invalid';
            detail = `${preview(r.value)}: Document Engine counts text and numbers as false, so the content is ${inverse ? 'shown' : 'hidden'}. Use true or false.`;
          }
        }
      }
      addRow({ raw: tag.raw, kind: tag.kind, name: tag.name, scope, status, detail });
      if (tag.kind === 'section' || tag.kind === 'inverse') {
        scopes.push({ name: tag.name, pushed: push !== null });
        if (push) contexts.push(push);
      }
    }
  }

  const all = new Map<string, DataPath['kind']>();
  collectDataPaths(data, [], all);
  const dataPaths: DataPath[] = [...all.entries()].map(([path, kind]) => ({
    path,
    kind,
    used: [...used].some((u) => u === path || u.startsWith(`${path}.`)),
  }));

  return { fields: [...rows.values()], issues, dataPaths };
}

/** Tag text to insert for a data path, relative to the loop the cursor is in when the user picks an item path. */
export function snippetFor(path: DataPath): string {
  const segments = path.path.split('.');
  const last = segments.lastIndexOf('[]');
  const name = last >= 0 ? segments.slice(last + 1).join('.') : path.path;
  if (path.kind === 'list') return `{{#${name}}}{{/${name}}}`;
  if (path.kind === 'image') return `{{%${name}}}`;
  if (path.kind === 'object') return `{{#${name}}}{{/${name}}}`;
  return `{{${name}}}`;
}
