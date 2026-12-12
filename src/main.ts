import DocAuth, {
  type DocAuthDocument,
  type DocAuthEditor,
  type DocAuthSystem,
  type ToolbarConfig,
  type ToolbarItem,
} from '@nutrient-sdk/document-authoring';
import NutrientViewer, { type Instance as ViewerInstance, type ToolbarItemType } from '@nutrient-sdk/viewer';
import {
  ApiError,
  getConfig,
  getSampleData,
  getTemplate,
  getTemplateDocx,
  listTemplates,
  saveSampleData,
  saveTemplateVersion,
  type AppConfig,
  type TemplateRecord,
  type TemplateSummary,
} from './api';
import { analyze, snippetFor, type Analysis, type DataPath, type FieldRow } from './fields';
import { renderTemplate } from './render';
import { readSegments } from './template-text';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const LETTER_WIDTH_PX = 816;
const AUTHOR_KEY = 'template-studio.author';
const PREVIEW_TOOLBAR = new Set<ToolbarItemType>(['pager', 'zoom-out', 'zoom-in', 'zoom-mode', 'spacer', 'search', 'export-pdf']);

// Compact editor toolbar for template work. Font, color and page setup controls stay out because a
// compliance template takes its formatting from its styles. The app sets the zoom, the editor mode and
// the downloads itself.
const builtIn = (...types: Extract<ToolbarItem, { type: 'built-in' }>['builtInType'][]): ToolbarItem[] =>
  types.map((builtInType) => ({ type: 'built-in', id: builtInType, builtInType }));
const separator = (id: string): ToolbarItem => ({ type: 'separator', id });
const TEMPLATE_TOOLBAR: ToolbarConfig = {
  items: [
    ...builtIn('undo', 'redo'),
    separator('sep-style'),
    ...builtIn('style-menu', 'bold', 'italic', 'underline'),
    separator('sep-paragraph'),
    ...builtIn('align-left', 'align-center', 'align-right', 'bulleted-list', 'numbered-list', 'decrease-indent', 'increase-indent'),
    separator('sep-insert'),
    ...builtIn('insert-menu', 'table-menu', 'formatting-marks', 'find'),
  ],
};

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const el = {
  templateSelect: $<HTMLSelectElement>('template-select'),
  versionBadge: $<HTMLSpanElement>('version-badge'),
  docState: $<HTMLSpanElement>('doc-state'),
  roleSelect: $<HTMLSelectElement>('role-select'),
  historyBtn: $<HTMLButtonElement>('history-btn'),
  moreBtn: $<HTMLButtonElement>('more-btn'),
  moreMenu: $<HTMLDivElement>('more-menu'),
  discardBtn: $<HTMLButtonElement>('discard-btn'),
  saveBtn: $<HTMLButtonElement>('save-btn'),
  fileInput: $<HTMLInputElement>('docx-file-input'),
  workspace: $<HTMLElement>('workspace'),
  readonlyBanner: $<HTMLDivElement>('readonly-banner'),
  editorLoading: $<HTMLDivElement>('editor-loading'),
  editorHost: $<HTMLDivElement>('editor-host'),
  jsonInput: $<HTMLTextAreaElement>('json-input'),
  jsonError: $<HTMLDivElement>('json-error'),
  formatJsonBtn: $<HTMLButtonElement>('format-json-btn'),
  resetJsonBtn: $<HTMLButtonElement>('reset-json-btn'),
  saveJsonBtn: $<HTMLButtonElement>('save-json-btn'),
  fieldsBadge: $<HTMLSpanElement>('fields-badge'),
  fieldsSummary: $<HTMLDivElement>('fields-summary'),
  issuesList: $<HTMLDivElement>('issues-list'),
  fieldsList: $<HTMLDivElement>('fields-list'),
  dataPaths: $<HTMLDivElement>('data-paths'),
  previewStatus: $<HTMLSpanElement>('preview-status'),
  previewNotice: $<HTMLDivElement>('preview-notice'),
  viewerHost: $<HTMLDivElement>('pdf-viewer-host'),
  saveDialog: $<HTMLDialogElement>('save-dialog'),
  saveSummary: $<HTMLParagraphElement>('save-summary'),
  saveIssues: $<HTMLDivElement>('save-issues'),
  saveAuthor: $<HTMLInputElement>('save-author'),
  saveNote: $<HTMLInputElement>('save-note'),
  historyDialog: $<HTMLDialogElement>('history-dialog'),
  historyBody: $<HTMLTableSectionElement>('history-body'),
  toast: $<HTMLDivElement>('toast'),
};

let config: AppConfig;
let system: DocAuthSystem | null = null;
let editor: DocAuthEditor | null = null;
let viewer: ViewerInstance | null = null;
let templates: TemplateSummary[] = [];
let record: TemplateRecord | null = null;
let openVersion = 0;
let dirty = false;
let loading = false;
let role: 'admin' | 'viewer' = 'admin';
let data: Record<string, unknown> = {};
let jsonValid = true;
let savedSampleJson = '';
let analysis: Analysis | null = null;
let lastPdf: ArrayBuffer | null = null;
let revision = 0;
let refreshTimer: number | null = null;
let rendering = false;
let renderQueued = false;
let renderAbort: AbortController | null = null;
const findCursor = new Map<string, number>();

function latestVersion(): number {
  return record ? record.versions[record.versions.length - 1].version : 0;
}

function currentDoc(): DocAuthDocument | null {
  return editor?.currentDocument() ?? null;
}

function toast(message: string, kind: 'info' | 'error' = 'info', ms = 4200): void {
  el.toast.textContent = message;
  el.toast.dataset.kind = kind;
  el.toast.hidden = false;
  window.clearTimeout(Number(el.toast.dataset.timer));
  el.toast.dataset.timer = String(window.setTimeout(() => (el.toast.hidden = true), ms));
}

function formatDate(iso: string): string {
  return new Date(iso).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
}

function escapeHtml(text: string): string {
  return text.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
}

function download(bytes: ArrayBuffer, fileName: string, mime: string): void {
  const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
  const link = Object.assign(document.createElement('a'), { href: url, download: fileName });
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function fileBase(): string {
  return record ? `${record.id}-v${openVersion}${dirty ? '-draft' : ''}` : 'template';
}

/* ---------- Header state ---------- */

function updateChrome(): void {
  const admin = role === 'admin';
  const latest = latestVersion();
  el.versionBadge.textContent = record ? `v${openVersion}${openVersion !== latest ? ` of ${latest}` : ''}` : '';
  if (!record) {
    el.docState.dataset.state = '';
    el.docState.textContent = '';
  } else if (dirty) {
    el.docState.dataset.state = 'unsaved';
    el.docState.textContent = openVersion !== latest ? `Unsaved: based on v${openVersion}` : 'Unsaved changes';
  } else {
    const info = record.versions.find((v) => v.version === openVersion);
    el.docState.dataset.state = 'saved';
    el.docState.textContent = info ? `Saved ${formatDate(info.savedAt)} by ${info.savedBy}` : '';
  }
  el.saveBtn.disabled = !admin || !record || !dirty || loading;
  el.discardBtn.disabled = !admin || !record || !dirty || loading;
  el.historyBtn.disabled = !record || loading;
  el.moreBtn.disabled = !record || loading;
  el.templateSelect.disabled = loading || templates.length === 0;
  el.saveJsonBtn.disabled = !admin || !record || !jsonValid;
  el.readonlyBanner.hidden = admin;
  const upload = el.moreMenu.querySelector<HTMLButtonElement>('[data-action="upload"]');
  if (upload) upload.disabled = !admin;
}

function setDirty(value: boolean): void {
  dirty = value;
  updateChrome();
}

/* ---------- Preview ---------- */

function setPreview(status: 'idle' | 'rendering' | 'ready' | 'warning' | 'error', summary: string, notice?: string): void {
  el.previewStatus.dataset.status = status;
  el.previewStatus.dataset.revision = String(revision);
  el.previewStatus.textContent = summary;
  el.previewNotice.hidden = !notice;
  el.previewNotice.textContent = notice ?? '';
  el.previewNotice.className = `inline-alert ${status === 'error' ? 'inline-alert-error' : 'inline-alert-warn'}`;
}

async function showPdf(pdf: ArrayBuffer): Promise<void> {
  if (viewer) {
    await viewer.load({ document: pdf, initialViewState: viewer.viewState });
    return;
  }
  NutrientViewer.unload(el.viewerHost);
  viewer = await NutrientViewer.load({
    container: el.viewerHost,
    document: pdf,
    useCDN: true,
    licenseKey: config.licenseKeys.webSdk ?? undefined,
    theme: NutrientViewer.Theme.LIGHT,
    autoSaveMode: NutrientViewer.AutoSaveMode.DISABLED,
    toolbarItems: NutrientViewer.defaultToolbarItems.filter((item) => PREVIEW_TOOLBAR.has(item.type)),
    initialViewState: new NutrientViewer.ViewState({ readOnly: true, zoom: NutrientViewer.ZoomMode.FIT_TO_WIDTH }),
  });
}

function scheduleRefresh(delay: number): void {
  if (refreshTimer !== null) window.clearTimeout(refreshTimer);
  refreshTimer = window.setTimeout(() => {
    refreshTimer = null;
    void refresh();
  }, delay);
}

async function refresh(): Promise<void> {
  await runAnalysis();
  await renderPreview();
}

async function renderPreview(): Promise<void> {
  const doc = currentDoc();
  if (!doc || !record) return;
  if (!jsonValid) {
    setPreview('warning', 'Paused', 'Fix the JSON in Test data to update the PDF.');
    return;
  }
  if (rendering) {
    renderQueued = true;
    renderAbort?.abort();
    return;
  }
  rendering = true;
  renderQueued = false;
  renderAbort = new AbortController();
  const signal = renderAbort.signal;
  setPreview('rendering', 'Generating…');
  try {
    const docx = await doc.export({ format: 'docx' });
    const result = await renderTemplate(config, docx, data, 'pdf', signal);
    if (signal.aborted || renderQueued) return;
    lastPdf = result.bytes.slice(0);
    await showPdf(result.bytes);
    if (renderQueued) return;
    revision += 1;
    const pages = viewer?.totalPageCount ?? 0;
    const summary = `${result.label} · ${pages} page${pages === 1 ? '' : 's'} · ${Math.round(result.ms)} ms`;
    const errors = analysis?.issues.filter((i) => i.severity === 'error').length ?? 0;
    const missing = analysis?.fields.filter((f) => f.status === 'missing').length ?? 0;
    if (errors) setPreview('warning', summary, `${errors} template error${errors > 1 ? 's' : ''}: this PDF can be missing content. Open the Fields tab.`);
    else if (missing) setPreview('warning', summary, `${missing} field${missing > 1 ? 's have' : ' has'} no value in the test data and render${missing > 1 ? '' : 's'} blank. See the Fields tab.`);
    else setPreview('ready', summary);
  } catch (error) {
    if (!(error instanceof DOMException && error.name === 'AbortError')) {
      setPreview('error', 'Error', error instanceof Error ? error.message : String(error));
    }
  } finally {
    rendering = false;
    renderAbort = null;
    if (renderQueued) {
      renderQueued = false;
      void renderPreview();
    }
  }
}

/* ---------- Fields ---------- */

async function runAnalysis(): Promise<void> {
  const doc = currentDoc();
  if (!doc) return;
  try {
    analysis = analyze(await readSegments(doc), jsonValid ? data : {});
    renderFields();
  } catch (error) {
    console.error('Field analysis failed', error);
  }
}

function renderFields(): void {
  if (!analysis) return;
  const { fields, issues, dataPaths } = analysis;
  const errors = issues.filter((i) => i.severity === 'error').length + fields.filter((f) => f.status === 'invalid').length;
  const warnings = issues.filter((i) => i.severity === 'warning').length + fields.filter((f) => f.status === 'missing').length;
  const ok = fields.filter((f) => f.status === 'ok').length;

  el.fieldsBadge.hidden = false;
  el.fieldsBadge.dataset.level = errors ? 'error' : warnings ? 'warning' : 'ok';
  el.fieldsBadge.textContent = String(errors || warnings || fields.length);
  el.fieldsSummary.innerHTML = [
    `<span class="pill">${fields.length} distinct field${fields.length === 1 ? '' : 's'}</span>`,
    `<span class="pill pill-ok">${ok} resolved</span>`,
    warnings ? `<span class="pill pill-warn">${warnings} warning${warnings === 1 ? '' : 's'}</span>` : '',
    errors ? `<span class="pill pill-err">${errors} error${errors === 1 ? '' : 's'}</span>` : '',
  ].join('');

  el.issuesList.replaceChildren(
    ...issues.map((issue) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'issue';
      btn.dataset.severity = issue.severity;
      btn.textContent = issue.message;
      if (issue.raw) btn.addEventListener('click', () => void findInTemplate(issue.raw!));
      return btn;
    }),
  );

  const sorted = [...fields].sort((a, b) => rank(a) - rank(b));
  el.fieldsList.replaceChildren(
    ...(sorted.length
      ? sorted.map((field) => fieldRow(field))
      : [Object.assign(document.createElement('div'), { className: 'empty-state', textContent: 'No {{fields}} in this template yet.' })]),
  );

  el.dataPaths.replaceChildren(...dataPaths.filter((p) => p.path).map((p) => dataRow(p)));
}

function rank(field: FieldRow): number {
  return { invalid: 0, missing: 1, unchecked: 2, ok: 3 }[field.status];
}

function fieldRow(field: FieldRow): HTMLElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'field-row';
  btn.dataset.status = field.status;
  btn.title = 'Find in template';
  const scope = field.scope.length ? `<span class="field-scope">in ${escapeHtml(field.scope.join(' › '))} · </span>` : '';
  const count = field.count > 1 ? ` <span class="field-scope">×${field.count}</span>` : '';
  btn.innerHTML = `<span class="dot"></span><span class="field-name">${escapeHtml(field.raw)}${count}</span><span class="field-detail">${scope}${escapeHtml(field.detail)}</span>`;
  btn.addEventListener('click', () => void findInTemplate(field.raw));
  return btn;
}

function dataRow(path: DataPath): HTMLElement {
  const row = document.createElement('div');
  row.className = 'data-row';
  const label = path.path.replace(/\.\[\]\./g, ' › ');
  const kind = path.kind === 'value' ? '' : `<span class="tag">${path.kind}</span>`;
  row.innerHTML = `<span class="field-name${path.used ? '' : ' unused'}" title="${path.used ? 'Used in the template' : 'Not used in the template'}">${escapeHtml(label)}${kind}${path.used ? '' : '<span class="tag">not used</span>'}</span>`;
  const insert = document.createElement('button');
  insert.type = 'button';
  insert.className = 'btn btn-small btn-secondary';
  insert.textContent = 'Insert';
  insert.disabled = role !== 'admin';
  insert.addEventListener('click', () => insertField(snippetFor(path)));
  row.append(insert);
  return row;
}

async function findInTemplate(raw: string): Promise<void> {
  if (!editor) return;
  const results = await editor.find.search(raw);
  if (!results.length) {
    toast(`${raw} is not in the document body. It can be in a header or a footer.`);
    return;
  }
  const index = (findCursor.get(raw) ?? -1) + 1;
  findCursor.set(raw, index % results.length);
  await results[index % results.length].select();
}

function insertField(snippet: string): void {
  if (!editor || role !== 'admin') return;
  if (!editor.hasActiveCursor()) {
    toast('Click in the template where the field should go, then click Insert again.');
    return;
  }
  editor.insertTextAtCursor(snippet);
  toast(`Inserted ${snippet}`);
}

/* ---------- JSON ---------- */

function parseJson(): boolean {
  try {
    const parsed = JSON.parse(el.jsonInput.value) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) throw new Error('The root value must be a JSON object.');
    data = parsed as Record<string, unknown>;
    jsonValid = true;
    el.jsonError.hidden = true;
    el.jsonInput.classList.remove('is-invalid');
  } catch (error) {
    jsonValid = false;
    el.jsonError.hidden = false;
    el.jsonError.textContent = `Invalid JSON: ${error instanceof Error ? error.message : String(error)}`;
    el.jsonInput.classList.add('is-invalid');
  }
  updateChrome();
  return jsonValid;
}

/* ---------- Templates ---------- */

function confirmDiscard(action: string): boolean {
  return !dirty || window.confirm(`You have unsaved changes to "${record?.name}". ${action} and lose them?`);
}

async function importIntoEditor(bytes: ArrayBuffer | Blob): Promise<void> {
  if (!system) return;
  const doc = await system.import(bytes, { format: 'docx' });
  if (!editor) {
    editor = await system.createEditor(el.editorHost, {
      document: doc,
      ui: { toolbar: TEMPLATE_TOOLBAR, ruler: { enabled: false } },
    });
    editor.on('content.change', () => {
      if (loading) return;
      if (!dirty) setDirty(true);
      scheduleRefresh(500);
    });
    new ResizeObserver(() => editor?.setZoom(fitZoom())).observe(el.editorHost);
  } else {
    editor.setCurrentDocument(doc);
  }
  editor.setZoom(fitZoom());
  editor.setEditorMode(role === 'admin' ? 'edit' : 'view');
}

function fitZoom(): number {
  const width = el.editorHost.clientWidth - 56;
  if (width <= 0) return 0.75;
  return Math.max(0.5, Math.min(1.25, Math.floor((width / LETTER_WIDTH_PX) * 20) / 20));
}

async function loadTemplate(id: string, version: number | 'latest' = 'latest', keepData = false): Promise<void> {
  loading = true;
  updateChrome();
  el.editorLoading.hidden = false;
  el.editorLoading.textContent = 'Opening template…';
  try {
    const [rec, docx, sample] = await Promise.all([
      getTemplate(id),
      getTemplateDocx(id, version),
      keepData ? Promise.resolve(savedSampleJson) : getSampleData(id),
    ]);
    record = rec;
    openVersion = docx.version;
    findCursor.clear();
    if (!keepData) {
      savedSampleJson = sample;
      el.jsonInput.value = JSON.stringify(JSON.parse(sample), null, 2);
      parseJson();
    }
    await importIntoEditor(docx.bytes);
    el.templateSelect.value = id;
    el.templateSelect.title = rec.description;
    history.replaceState(null, '', `#${id}`);
    el.editorLoading.hidden = true;
    dirty = openVersion !== latestVersion();
  } catch (error) {
    el.editorLoading.textContent = `Could not open the template: ${error instanceof Error ? error.message : String(error)}`;
    throw error;
  } finally {
    loading = false;
    updateChrome();
  }
  await refresh();
}

async function refreshTemplateList(): Promise<void> {
  templates = await listTemplates();
  const selected = el.templateSelect.value;
  el.templateSelect.replaceChildren(
    ...templates.map((t) => {
      const option = document.createElement('option');
      option.value = t.id;
      option.textContent = `${t.name} · ${t.category}`;
      return option;
    }),
  );
  if (selected) el.templateSelect.value = selected;
}

/* ---------- Save, discard, history ---------- */

function openSaveDialog(): void {
  if (!record || role !== 'admin') return;
  const next = latestVersion() + 1;
  el.saveSummary.textContent = `${record.name}: version ${next} becomes the version your application uses for new documents.`;
  const errors = analysis?.issues.filter((i) => i.severity === 'error') ?? [];
  el.saveIssues.hidden = errors.length === 0;
  el.saveIssues.textContent = errors.length
    ? `This template has ${errors.length} error${errors.length > 1 ? 's' : ''} that Document Engine will not report, for example: ${errors[0].message}`
    : '';
  el.saveAuthor.value = localStorage.getItem(AUTHOR_KEY) ?? 'Template admin';
  el.saveNote.value = '';
  el.saveDialog.showModal();
  el.saveNote.focus();
}

async function saveVersion(): Promise<void> {
  const doc = currentDoc();
  if (!doc || !record) return;
  const author = el.saveAuthor.value.trim() || 'Template admin';
  localStorage.setItem(AUTHOR_KEY, author);
  el.saveBtn.disabled = true;
  el.saveBtn.textContent = 'Saving…';
  try {
    const docx = await doc.export({ format: 'docx' });
    const info = await saveTemplateVersion(record.id, docx, { savedBy: author, note: el.saveNote.value.trim(), baseVersion: latestVersion() });
    record.versions.push(info);
    openVersion = info.version;
    setDirty(false);
    await refreshTemplateList();
    toast(`Saved version ${info.version}. New documents now use this version.`);
  } catch (error) {
    if (error instanceof ApiError && error.status === 409) {
      // Someone else saved first. Keep the edits, refresh the history so the newer version shows.
      record = await getTemplate(record.id).catch(() => record);
      const newest = record?.versions[record.versions.length - 1];
      toast(
        `${newest?.savedBy ?? 'Someone'} saved version ${newest?.version ?? latestVersion()} while you were editing. Your changes are kept. Open History to compare, or save again to make yours the latest version.`,
        'error',
        10000,
      );
    } else {
      toast(`Save failed: ${error instanceof Error ? error.message : String(error)}`, 'error', 8000);
    }
  } finally {
    el.saveBtn.textContent = 'Save version';
    updateChrome();
  }
}

function renderHistory(): void {
  if (!record) return;
  const latest = latestVersion();
  el.historyBody.replaceChildren(
    ...[...record.versions].reverse().map((info) => {
      const tr = document.createElement('tr');
      tr.className = [info.version === latest ? 'current' : '', info.version === openVersion ? 'open' : ''].join(' ').trim();
      tr.innerHTML = `<td>v${info.version}</td><td>${escapeHtml(formatDate(info.savedAt))}</td><td>${escapeHtml(info.savedBy)}</td><td>${escapeHtml(info.note || '–')}</td><td></td>`;
      const actions = tr.lastElementChild as HTMLTableCellElement;
      const open = Object.assign(document.createElement('button'), { type: 'button', className: 'btn btn-small btn-secondary', textContent: info.version === openVersion ? 'Open (current)' : 'Open' });
      open.disabled = info.version === openVersion && !dirty;
      open.addEventListener('click', () => {
        if (!confirmDiscard(`Open version ${info.version}`)) return;
        el.historyDialog.close();
        void loadTemplate(record!.id, info.version, true).then(() => {
          if (info.version !== latest) toast(`Version ${info.version} is open. Save it to make it the latest version again.`, 'info', 7000);
        });
      });
      const get = Object.assign(document.createElement('button'), { type: 'button', className: 'btn btn-small btn-ghost', textContent: 'Download' });
      get.addEventListener('click', async () => {
        const { bytes } = await getTemplateDocx(record!.id, info.version);
        download(bytes, `${record!.id}-v${info.version}.docx`, DOCX_MIME);
      });
      actions.append(open, ' ', get);
      return tr;
    }),
  );
}

/* ---------- Layout ---------- */

function setupSplitters(): void {
  const columns = ['--col-1', '--col-2', '--col-3'];
  for (const splitter of document.querySelectorAll<HTMLDivElement>('.splitter')) {
    const index = Number(splitter.dataset.index);
    splitter.addEventListener('pointerdown', (event) => {
      const panes = [...el.workspace.querySelectorAll<HTMLElement>('.pane')];
      const widths = panes.map((p) => p.getBoundingClientRect().width);
      const startX = event.clientX;
      splitter.setPointerCapture(event.pointerId);
      splitter.classList.add('dragging');
      const move = (e: PointerEvent) => {
        const delta = e.clientX - startX;
        const next = [...widths];
        next[index] = Math.max(260, widths[index] + delta);
        next[index + 1] = Math.max(260, widths[index + 1] - delta);
        if (next[index] + next[index + 1] !== widths[index] + widths[index + 1]) return;
        next.forEach((w, i) => el.workspace.style.setProperty(columns[i], `${w}fr`));
      };
      const up = () => {
        splitter.classList.remove('dragging');
        splitter.removeEventListener('pointermove', move);
        splitter.removeEventListener('pointerup', up);
      };
      splitter.addEventListener('pointermove', move);
      splitter.addEventListener('pointerup', up);
    });
  }
}

function setupTabs(): void {
  const tabs = [...document.querySelectorAll<HTMLButtonElement>('.tab')];
  for (const tab of tabs) {
    tab.addEventListener('click', () => {
      for (const t of tabs) {
        const selected = t === tab;
        t.setAttribute('aria-selected', String(selected));
        $(`panel-${t.dataset.tab}`).hidden = !selected;
      }
    });
  }
}

/* ---------- Events ---------- */

function bindEvents(): void {
  el.templateSelect.addEventListener('change', () => {
    const id = el.templateSelect.value;
    if (!confirmDiscard(`Switch template`)) {
      el.templateSelect.value = record?.id ?? '';
      return;
    }
    void loadTemplate(id);
  });

  el.roleSelect.addEventListener('change', () => {
    role = el.roleSelect.value === 'viewer' ? 'viewer' : 'admin';
    editor?.setEditorMode(role === 'admin' ? 'edit' : 'view');
    updateChrome();
    renderFields();
  });

  el.saveBtn.addEventListener('click', openSaveDialog);
  el.saveDialog.addEventListener('close', () => {
    if (el.saveDialog.returnValue === 'save') void saveVersion();
  });

  el.discardBtn.addEventListener('click', () => {
    if (!record || !window.confirm(`Discard your changes and reopen version ${latestVersion()}?`)) return;
    void loadTemplate(record.id, 'latest', true);
  });

  el.historyBtn.addEventListener('click', () => {
    renderHistory();
    el.historyDialog.showModal();
  });

  el.moreBtn.addEventListener('click', (event) => {
    event.stopPropagation();
    el.moreMenu.hidden = !el.moreMenu.hidden;
    el.moreBtn.setAttribute('aria-expanded', String(!el.moreMenu.hidden));
  });
  document.addEventListener('click', () => {
    el.moreMenu.hidden = true;
    el.moreBtn.setAttribute('aria-expanded', 'false');
  });
  el.moreMenu.addEventListener('click', (event) => {
    const action = (event.target as HTMLElement).closest<HTMLButtonElement>('[data-action]')?.dataset.action;
    if (action) void runMenuAction(action);
  });

  el.fileInput.addEventListener('change', async () => {
    const file = el.fileInput.files?.[0];
    if (!file || !record) return;
    try {
      loading = true;
      await importIntoEditor(file);
      loading = false;
      setDirty(true);
      toast(`Loaded ${file.name}. Save to make it version ${latestVersion() + 1}.`);
      await refresh();
    } catch (error) {
      toast(`Could not open ${file.name}: ${error instanceof Error ? error.message : String(error)}`, 'error');
    } finally {
      loading = false;
      updateChrome();
    }
  });

  el.jsonInput.addEventListener('input', () => {
    if (parseJson()) scheduleRefresh(350);
    else setPreview('warning', 'Paused', 'Fix the JSON in Test data to update the PDF.');
  });
  el.formatJsonBtn.addEventListener('click', () => {
    if (!parseJson()) return;
    el.jsonInput.value = JSON.stringify(data, null, 2);
  });
  el.resetJsonBtn.addEventListener('click', () => {
    el.jsonInput.value = JSON.stringify(JSON.parse(savedSampleJson), null, 2);
    if (parseJson()) scheduleRefresh(0);
  });
  el.saveJsonBtn.addEventListener('click', async () => {
    if (!record || !parseJson()) return;
    const json = JSON.stringify(data, null, 2);
    await saveSampleData(record.id, json);
    savedSampleJson = json;
    toast('Test data saved for this template.');
  });

  window.addEventListener('beforeunload', (event) => {
    if (dirty) event.preventDefault();
  });
}

async function runMenuAction(action: string): Promise<void> {
  el.moreMenu.hidden = true;
  const doc = currentDoc();
  if (!doc) return;
  try {
    if (action === 'upload') {
      if (confirmDiscard('Replace the template with a file')) {
        el.fileInput.value = '';
        el.fileInput.click();
      }
    } else if (action === 'download-docx') {
      download(await doc.export({ format: 'docx' }), `${fileBase()}.docx`, DOCX_MIME);
    } else if (action === 'download-merged') {
      if (!jsonValid) throw new Error('Fix the JSON first.');
      const merged = await renderTemplate(config, await doc.export({ format: 'docx' }), data, 'docx');
      download(merged.bytes, `${fileBase()}-merged.docx`, DOCX_MIME);
    } else if (action === 'download-pdf') {
      if (!lastPdf) throw new Error('No PDF generated yet.');
      download(lastPdf.slice(0), `${fileBase()}.pdf`, 'application/pdf');
    }
  } catch (error) {
    toast(error instanceof Error ? error.message : String(error), 'error');
  }
}

/* ---------- Start ---------- */

async function bootstrap(): Promise<void> {
  setupTabs();
  setupSplitters();
  bindEvents();
  config = await getConfig();
  if (config.renderer === 'document-engine' && !config.documentEngine?.reachable) {
    setPreview('error', 'Document Engine unreachable', 'The server cannot reach Document Engine. Check DOCUMENT_ENGINE_URL and that Document Engine is running.');
  } else {
    setPreview('idle', config.renderer === 'document-engine' ? `Document Engine ${config.documentEngine?.version ?? ''}` : 'Web SDK (browser)');
  }
  try {
    system = await DocAuth.createDocAuthSystem({ licenseKey: config.licenseKeys.documentAuthoring ?? undefined });
    await refreshTemplateList();
    if (!templates.length) throw new Error('No templates found on the server.');
    const fromHash = decodeURIComponent(location.hash.slice(1));
    await loadTemplate(templates.some((t) => t.id === fromHash) ? fromHash : templates[0].id);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    el.editorLoading.hidden = false;
    el.editorLoading.textContent = `Could not start: ${message}`;
    setPreview('error', 'Error', message);
  }
}

if (import.meta.env.DEV) {
  // Test hook for browser checks during development. Not included in production builds.
  Object.assign(window, {
    __studio: {
      get editor() {
        return editor;
      },
      get viewer() {
        return viewer;
      },
      get analysis() {
        return analysis;
      },
      get state() {
        return { dirty, openVersion, latest: latestVersion(), role, jsonValid, revision, rendering };
      },
    },
  });
}

void bootstrap();
