import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { docToPlainText, exportDocx, loadDocx } from '../src/lib/docx';
import { resolve } from '../src/lib/compare';
import { planMerge } from '../src/lib/multi';

Object.assign(globalThis, { DOMParser, XMLSerializer });

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const fixtureDir = new URL('./fixtures/', import.meta.url);
const [masterBytes, editBytes] = await Promise.all([
  readFile(new URL('format.docx', fixtureDir)),
  readFile(new URL('format-edit.docx', fixtureDir)),
]);

const model = await loadDocx(masterBytes, 'format.docx');
const fragmentText = docToPlainText(await loadDocx(editBytes, 'format-edit.docx'));
const plan = planMerge(model.paras, [{ id: 1, name: 'format-edit.docx', text: fragmentText }], true);
assert.equal(plan.usable.length, 1, '格式样本应正确定位');
assert.equal(plan.session.review.length, 1, '格式样本应产生一处文字修改');

const exported = await exportDocx(model, plan.session, resolve(plan.session, () => 'accepted'));
const zip = await JSZip.loadAsync(exported);
for (const name of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/media/logo.txt']) {
  assert.ok(zip.file(name), `导出包必须保留 ${name}`);
}
assert.equal(await zip.file('word/media/logo.txt')!.async('string'), 'KEEP-THIS-ASSET', '附加媒体资产必须原样保留');

const xml = await zip.file('word/document.xml')!.async('string');
const doc = new DOMParser().parseFromString(xml, 'application/xml');
assert.equal(doc.getElementsByTagName('parsererror').length, 0, '导出 XML 必须可解析');
assert.equal(doc.getElementsByTagNameNS(W, 'ins').length, 0, '干净稿不应包含原生插入修订');
assert.equal(doc.getElementsByTagNameNS(W, 'del').length, 0, '干净稿不应包含原生删除修订');

const paras = Array.from(doc.getElementsByTagNameNS(W, 'p'));
assert.equal(paras.length, 2, '段落数量应保持不变');
const text = (el: Element) => Array.from(el.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join('');
assert.equal(text(paras[0]), '重要说明');
assert.equal(text(paras[1]), '保持这一段落的格式和斜体。');

const firstStyle = paras[0].getElementsByTagNameNS(W, 'pStyle')[0];
assert.equal(firstStyle?.getAttributeNS(W, 'val'), 'Heading1', '未改标题的段落样式必须保留');
const firstColor = paras[0].getElementsByTagNameNS(W, 'color')[0];
assert.equal(firstColor?.getAttributeNS(W, 'val'), 'FF0000', '未改标题的字体颜色必须保留');
assert.ok(paras[1].getElementsByTagNameNS(W, 'i').length > 0, '被修改文字所在 run 的斜体格式必须保留');

console.log('docx export tests passed: text patch, run format, paragraph style, package parts, media asset');
