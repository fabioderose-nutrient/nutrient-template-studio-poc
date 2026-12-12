import NutrientViewer from '@nutrient-sdk/viewer';
import { renderOnServer, type AppConfig } from './api';

export type RenderOutput = 'pdf' | 'docx';
export type Rendered = { bytes: ArrayBuffer; label: string; ms: number };

const DELIMITERS = { delimiter: { start: '{{', end: '}}' } };

function abortIfNeeded(signal?: AbortSignal): void {
  if (signal?.aborted) throw new DOMException('Render aborted', 'AbortError');
}

/**
 * Document Engine mode sends the unsaved template and the JSON to the server, which makes the same
 * two Document Engine calls as production generation. Browser mode runs the same template engine
 * inside Nutrient Web SDK (WebAssembly) when no Document Engine is configured.
 */
export async function renderTemplate(
  config: AppConfig,
  docx: ArrayBuffer,
  model: Record<string, unknown>,
  output: RenderOutput,
  signal?: AbortSignal,
): Promise<Rendered> {
  const started = performance.now();
  if (config.renderer === 'document-engine') {
    const result = await renderOnServer(docx, model, output, signal);
    return {
      bytes: result.bytes,
      label: `Document Engine ${config.documentEngine?.version ?? ''}`.trim(),
      ms: performance.now() - started,
    };
  }

  const shared = { useCDN: true, licenseKey: config.licenseKeys.webSdk ?? undefined };
  const populated = await NutrientViewer.populateDocumentTemplate(
    { ...shared, document: docx },
    { config: DELIMITERS, model: model as Parameters<typeof NutrientViewer.populateDocumentTemplate>[1]['model'] },
  );
  abortIfNeeded(signal);
  if (output === 'docx') return { bytes: populated, label: 'Web SDK (browser)', ms: performance.now() - started };
  const pdf = await NutrientViewer.convertToPDF({ ...shared, document: populated });
  abortIfNeeded(signal);
  return { bytes: pdf, label: 'Web SDK (browser)', ms: performance.now() - started };
}
