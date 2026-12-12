import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { kerningFixEnabled, removeKerning } from '../server/docx-fix';

const docx = (styles: string) =>
  zipSync({
    '[Content_Types].xml': strToU8('<Types/>'),
    'word/styles.xml': strToU8(styles),
    'word/document.xml': strToU8('<w:document><w:r><w:rPr><w:kern w:val="28"/></w:rPr><w:t>x</w:t></w:r></w:document>'),
    'word/media/image1.png': new Uint8Array([1, 2, 3]),
  });

test('removes kerning from styles and document parts and keeps other files', () => {
  const { bytes, removed } = removeKerning(docx('<w:rPrDefault><w:rPr><w:kern w:val="2"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>'));
  assert.equal(removed, 2);
  const files = unzipSync(bytes);
  assert.equal(strFromU8(files['word/styles.xml']), '<w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault>');
  assert.ok(!strFromU8(files['word/document.xml']).includes('w:kern'));
  assert.deepEqual([...files['word/media/image1.png']], [1, 2, 3]);
  assert.deepEqual(Object.keys(files), ['[Content_Types].xml', 'word/styles.xml', 'word/document.xml', 'word/media/image1.png']);
});

test('returns the same bytes when there is no kerning', () => {
  const input = zipSync({ 'word/styles.xml': strToU8('<w:styles/>') });
  assert.equal(removeKerning(input).bytes, input);
});

test('can be turned off with DOCX_REMOVE_KERNING=false', () => {
  assert.equal(kerningFixEnabled({}), true);
  assert.equal(kerningFixEnabled({ DOCX_REMOVE_KERNING: 'false' }), false);
});
