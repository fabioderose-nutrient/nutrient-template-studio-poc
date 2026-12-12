import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from 'fflate';

/**
 * Workaround for a Document Engine PDF conversion issue (seen on 1.20.0 and 1.21.0).
 *
 * When font kerning is on (<w:kern w:val="2"/>, the default in recent Word versions and in
 * Document Authoring exports), the space at a formatting change collapses in the PDF:
 * "guaranteed for 30 days from" becomes "guaranteed for 30 daysfrom". Spaces inside one run
 * are not affected, and Document Engine does not apply kerning pairs anyway, so removing the
 * kerning element changes nothing else in the output.
 */
const KERN = /<w:kern\b[^>]*\/>/g;
const PARTS = /^word\/(document|styles|header\d*|footer\d*|footnotes|endnotes|numbering)\.xml$/;

export function removeKerning(docx: Uint8Array): { bytes: Uint8Array; removed: number } {
  const files = unzipSync(docx);
  let removed = 0;
  for (const name of Object.keys(files)) {
    if (!PARTS.test(name)) continue;
    const xml = strFromU8(files[name]);
    const matches = xml.match(KERN);
    if (!matches) continue;
    removed += matches.length;
    files[name] = strToU8(xml.replace(KERN, ''));
  }
  if (!removed) return { bytes: docx, removed: 0 };
  const zippable: Zippable = {};
  for (const [name, data] of Object.entries(files)) zippable[name] = [data, { level: 6 }];
  return { bytes: zipSync(zippable), removed };
}

export function kerningFixEnabled(env: Record<string, string | undefined>): boolean {
  return (env.DOCX_REMOVE_KERNING ?? 'true').toLowerCase() !== 'false';
}
