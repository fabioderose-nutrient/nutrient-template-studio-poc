import type { DocAuthDocument, Programmatic } from '@nutrient-sdk/document-authoring';
import type { Part, Segment } from './fields';

function visit(container: Programmatic.BlockLevelContainer | null | undefined, part: Part, out: Segment[]): void {
  if (!container) return;
  for (const block of container.blocklevels()) {
    if (block.type === 'paragraph') {
      out.push({ text: block.asTextView().getPlainText(), part });
    } else if (block.type === 'table') {
      for (const row of block.rows()) {
        for (const cell of row.cells()) visit(cell, part, out);
      }
    }
  }
}

/** Reads every paragraph of the template in document order, without changing the document. */
export async function readSegments(doc: DocAuthDocument): Promise<Segment[]> {
  return doc.transaction(async ({ draft }) => {
    const out: Segment[] = [];
    const body = draft.body();
    visit(body.content(), 'body', out);
    for (const section of body.sections()) {
      const hf = section.headersAndFooters();
      for (const container of [hf.headers().default(), hf.headers().first(), hf.headers().even()]) visit(container, 'header', out);
      for (const container of [hf.footers().default(), hf.footers().first(), hf.footers().even()]) visit(container, 'footer', out);
    }
    return { commit: false, result: out };
  });
}
