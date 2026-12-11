/**
 * .docx 读写。
 *
 * 导出时不重新生成文档，而是在原始 document.xml 上「打补丁」：
 * - 没有改动的段落节点原样保留；
 * - 有改动的段落只改写其中的文字节点（w:t），因此字体、加粗、超链接、
 *   图片、书签等都留在原处，新增文字沿用它前一个字符的格式；
 * - 新增段落复制相邻段落的段落属性；被删除的段落直接移除。
 */
import JSZip from 'jszip';
import type { OutPara, SrcPara } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const SENT = '\uE000';

export interface ParaInfo extends SrcPara {
  /** 标题级别：0 = 文档标题，1–9 = 各级标题，null = 正文 */
  heading: number | null;
  align: 'center' | 'right' | null;
  inTable: boolean;
}

export interface DocModel {
  name: string;
  zip: JSZip;
  xml: string;
  paras: ParaInfo[];
  chars: number;
}

/* ---------------------------- DOM 小工具 ---------------------------- */

function kids(el: Node): Element[] {
  const out: Element[] = [];
  for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c as Element);
  return out;
}
const isW = (el: Node | null, name: string): el is Element =>
  !!el && el.nodeType === 1 && (el as Element).localName === name && (el as Element).namespaceURI === W;
const child = (el: Element, name: string) => kids(el).find((k) => isW(k, name));
const attr = (el: Element, name: string) => el.getAttributeNS(W, name) || el.getAttribute('w:' + name) || '';
const detach = (el: Node) => {
  if (el.parentNode) el.parentNode.removeChild(el);
};

function parseXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('文档内容无法解析，文件可能已损坏。');
  return doc;
}

function hasAncestor(el: Element, name: string): boolean {
  for (let p = el.parentNode; p; p = p.parentNode) if (isW(p, name)) return true;
  return false;
}

const REVISION_TAGS = new Set([
  'ins', 'del', 'moveFrom', 'moveTo',
  'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange',
  'tblGridChange', 'numberingChange', 'cellIns', 'cellDel', 'cellMerge', 'customXmlInsRangeStart',
]);

function hasRevisions(doc: Document): boolean {
  return Array.from(doc.getElementsByTagName('*')).some((el) => REVISION_TAGS.has(el.localName));
}

/** 文档里所有「顶层」段落（含表格单元格内的段落，不含文本框里嵌套的段落），按文档顺序 */
function collectParas(doc: Document): Element[] {
  return Array.from(doc.getElementsByTagNameNS(W, 'p')).filter((p) => !hasAncestor(p, 'p'));
}

interface CharNode {
  el: Element;
  isText: boolean;
  text: string;
  start: number;
  len: number;
}
interface Scan {
  nodes: CharNode[];
  /** 不占字符位置的节点（图片、书签、域代码……）及其所在的字符偏移 */
  leaves: { el: Element; pos: number }[];
  text: string;
}

const CONTAINERS = new Set([
  'hyperlink',
  'ins',
  'moveTo',
  'smartTag',
  'sdt',
  'sdtContent',
  'fldSimple',
  'customXml',
  'dir',
  'bdo',
]);
const SKIP = new Set(['pPr', 'rPr', 'sdtPr', 'sdtEndPr', 'customXmlPr']);

function scan(p: Element): Scan {
  const nodes: CharNode[] = [];
  const leaves: { el: Element; pos: number }[] = [];
  let pos = 0;
  let text = '';
  const add = (el: Element, isText: boolean, t: string) => {
    nodes.push({ el, isText, text: t, start: pos, len: t.length });
    pos += t.length;
    text += t;
  };
  const walk = (node: Element) => {
    for (const c of kids(node)) {
      if (c.namespaceURI !== W) {
        leaves.push({ el: c, pos });
        continue;
      }
      const n = c.localName;
      if (SKIP.has(n)) continue;
      if (n === 'r') {
        for (const rc of kids(c)) {
          if (rc.namespaceURI !== W) {
            leaves.push({ el: rc, pos });
            continue;
          }
          const rn = rc.localName;
          if (rn === 'rPr') continue;
          if (rn === 't') add(rc, true, rc.textContent ?? '');
          else if (rn === 'tab') add(rc, false, '\t');
          else if (rn === 'cr' || (rn === 'br' && !/^(page|column)$/.test(attr(rc, 'type')))) add(rc, false, '\v');
          else leaves.push({ el: rc, pos });
        }
      } else if (CONTAINERS.has(n)) walk(c);
      else leaves.push({ el: c, pos });
    }
  };
  walk(p);
  return { nodes, leaves, text };
}

function isCellEnd(el: Element): boolean {
  const tc = el.parentNode;
  if (!isW(tc, 'tc')) return false;
  for (let s = el.nextSibling; s; s = s.nextSibling) if (isW(s, 'p') || isW(s, 'tbl')) return false;
  for (let s = tc.nextSibling; s; s = s.nextSibling) if (isW(s, 'tc')) return true;
  return false;
}

function headingLevel(name: string): number | null {
  const s = name.trim().toLowerCase();
  const m = /^(?:heading|标题)\s*(\d)$/.exec(s);
  if (m) return +m[1];
  if (s === 'title' || s === '标题') return 0;
  return null;
}

async function readStyleNames(zip: JSZip): Promise<Map<string, string>> {
  const map = new Map<string, string>();
  const f = zip.file('word/styles.xml');
  if (!f) return map;
  try {
    const doc = parseXml(await f.async('string'));
    for (const st of Array.from(doc.getElementsByTagNameNS(W, 'style'))) {
      const name = child(st, 'name');
      if (name) map.set(attr(st, 'styleId'), attr(name, 'val'));
    }
  } catch {
    /* 样式表读不出来不影响比对 */
  }
  return map;
}

/* ------------------------------ 读取 ------------------------------ */

export async function loadDocx(data: ArrayBuffer | Uint8Array, name: string): Promise<DocModel> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    throw new Error('这不是有效的 .docx 文件。旧版 .doc 请先在 Word 里「另存为」.docx。');
  }
  const f = zip.file('word/document.xml');
  if (!f) throw new Error('这个文件里没有找到 Word 正文，请确认它是 .docx 文档。');
  const xml = await f.async('string');
  const doc = parseXml(xml);
  if (hasRevisions(doc))
    throw new Error(`「${name}」含未接受的 Word 修订或格式更改。请先在 Word 里另存一份并接受全部修订，再用于合并，以免丢字。`);
  const styles = await readStyleNames(zip);

  let chars = 0;
  const paras = collectParas(doc).map((el): ParaInfo => {
    const text = scan(el).text;
    chars += text.replace(/\s/g, '').length;
    const pPr = child(el, 'pPr');
    const pStyle = pPr && child(pPr, 'pStyle');
    const styleId = pStyle ? attr(pStyle, 'val') : '';
    const jc = pPr && child(pPr, 'jc');
    const jcVal = jc ? attr(jc, 'val') : '';
    return {
      text,
      cellEnd: isCellEnd(el),
      hasObject:
        el.getElementsByTagNameNS(W, 'drawing').length > 0 ||
        el.getElementsByTagNameNS(W, 'pict').length > 0 ||
        el.getElementsByTagNameNS(W, 'object').length > 0,
      heading: styleId ? headingLevel(styles.get(styleId) ?? styleId) : null,
      align: jcVal === 'center' ? 'center' : jcVal === 'right' || jcVal === 'end' ? 'right' : null,
      inTable: hasAncestor(el, 'tc'),
    };
  });
  return { name, zip, xml, paras, chars };
}

/** 把文档转成纯文本（表格同一行的单元格用制表符隔开），用于把 .docx 当作「修改后的片段」读入 */
export function docToPlainText(model: DocModel): string {
  let out = '';
  for (const p of model.paras) out += p.text.replace(/\v/g, '\n') + (p.cellEnd ? '\t' : '\n');
  return out.replace(/\n{3,}/g, '\n\n').trim();
}

/* ------------------------- 由纯文本生成 .docx ------------------------- */

export interface PlainPara {
  text: string;
  style?: 'Title' | 'Heading1' | 'Heading2';
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  // eslint-disable-next-line no-control-regex
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="宋体" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="240" w:after="240"/><w:jc w:val="center"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style></w:styles>`;

export async function buildDocx(items: PlainPara[]): Promise<Uint8Array> {
  const body = items
    .map((it) => {
      const runs = it.text
        .split('\t')
        .map((part, i) => (i ? '<w:tab/>' : '') + (part ? `<w:t xml:space="preserve">${esc(part)}</w:t>` : ''))
        .join('');
      const pPr = it.style ? `<w:pPr><w:pStyle w:val="${it.style}"/></w:pPr>` : '';
      return `<w:p>${pPr}${runs ? `<w:r>${runs}</w:r>` : ''}</w:p>`;
    })
    .join('');
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
  );
  zip.file('word/styles.xml', STYLES_XML);
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/* ------------------------------ 导出 ------------------------------ */

function textEls(doc: Document, s: string): Element[] {
  const out: Element[] = [];
  s.split('\t').forEach((part, i) => {
    if (i > 0) out.push(doc.createElementNS(W, 'w:tab'));
    if (part) {
      const t = doc.createElementNS(W, 'w:t');
      t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
      t.textContent = part;
      out.push(t);
    }
  });
  return out;
}

function stripContent(p: Element) {
  for (const c of Array.from(p.childNodes)) if (!isW(c, 'pPr')) p.removeChild(c);
}

function removePara(el: Element) {
  const parent = el.parentNode;
  if (!parent) return;
  const pPr = child(el, 'pPr');
  const mustKeep =
    (pPr && child(pPr, 'sectPr')) || (isW(parent, 'tc') && kids(parent).filter((k) => isW(k, 'p')).length <= 1);
  if (mustKeep) stripContent(el);
  else parent.removeChild(el);
}

interface Part {
  k: number;
  clone: Element;
  sc: Scan;
  outs: string[];
  lo: number;
  hi: number;
  ni: number;
}

export interface MergeRange {
  firstPara: number;
  lastPara: number;
  members: number[];
}

export async function exportDocx(model: DocModel, range: MergeRange, outs: OutPara[]): Promise<Uint8Array> {
  const doc = parseXml(model.xml);
  const els = collectParas(doc);
  const paras = model.paras;
  const memberSet = new Set(range.members);
  const pristine = new Map<number, Element>();
  for (const k of range.members) pristine.set(k, els[k].cloneNode(true) as Element);

  // 一个原文段落如果被拆进多个输出段落，记录每一部分的起点，用来分配图片/书签等节点
  const partStarts = new Map<number, number[]>();
  for (const o of outs) {
    const seen = new Set<number>();
    for (const pc of o.pieces) {
      const ref = 'p' in pc ? { p: pc.p, c: pc.s } : pc.src;
      if (ref && !seen.has(ref.p)) {
        seen.add(ref.p);
        const arr = partStarts.get(ref.p) ?? [];
        arr.push(ref.c);
        partStarts.set(ref.p, arr);
      }
    }
  }
  const partCount = new Map<number, number>();
  const hosts = new Set<number>();
  for (const o of outs) if (o.host !== null) hosts.add(o.host);

  const nextHost = (oi: number) => {
    for (let x = oi + 1; x < outs.length; x++) if (outs[x].host !== null) return outs[x].host;
    return null;
  };
  const prevHost = (oi: number) => {
    for (let x = oi - 1; x >= 0; x--) if (outs[x].host !== null) return outs[x].host;
    return range.firstPara > 0 ? range.firstPara - 1 : null;
  };
  const firstRunProps = (k: number): Element | null => {
    const src = pristine.get(k) ?? els[k];
    const first = scan(src).nodes.find((n) => n.isText);
    const run = first?.el.parentNode as Element | undefined;
    const rPr = run && child(run, 'rPr');
    return rPr ? (rPr.cloneNode(true) as Element) : null;
  };

  const firstEl = els[range.firstPara];
  let prevEl: Element | null = null;

  outs.forEach((o, oi) => {
    const hostEl = o.host !== null ? els[o.host] : null;

    // 没有任何改动的段落：原样保留
    if (o.host !== null) {
      const len = paras[o.host].text.length;
      const only = o.pieces[0];
      const same =
        (o.pieces.length === 0 && len === 0) ||
        (o.pieces.length === 1 && 'p' in only && only.p === o.host && only.s === 0 && only.e === len);
      if (same) {
        prevEl = hostEl;
        return;
      }
    }

    const parts: Part[] = [];
    const byPara = new Map<number, Part>();
    let pending = '';
    let anchor: { outs: string[]; idx: number } | null = null;
    let firstSrc = -1;
    const getPart = (k: number): Part => {
      let pt = byPara.get(k);
      if (pt) return pt;
      if (firstSrc < 0) firstSrc = k;
      const clone = pristine.get(k)!.cloneNode(true) as Element;
      const sc = scan(clone);
      const starts = partStarts.get(k)!;
      const n = partCount.get(k) ?? 0;
      partCount.set(k, n + 1);
      pt = {
        k,
        clone,
        sc,
        outs: sc.nodes.map(() => ''),
        lo: n === 0 ? -Infinity : starts[n],
        hi: n >= starts.length - 1 ? Infinity : starts[n + 1],
        ni: 0,
      };
      byPara.set(k, pt);
      parts.push(pt);
      return pt;
    };

    for (const pc of o.pieces) {
      if ('t' in pc) {
        const srcPart = pc.src ? getPart(pc.src.p) : null;
        if (srcPart && srcPart.sc.nodes.length) {
          // 替换：新文字写进被替换文字所在的节点，沿用它的格式
          const nodes = srcPart.sc.nodes;
          let ni = srcPart.ni;
          while (ni < nodes.length - 1 && nodes[ni].start + nodes[ni].len <= pc.src!.c) ni++;
          srcPart.ni = ni;
          srcPart.outs[ni] += pending + pc.t;
          pending = '';
          anchor = { outs: srcPart.outs, idx: ni };
        } else if (anchor) anchor.outs[anchor.idx] += pc.t;
        else pending += pc.t;
        continue;
      }
      const part = getPart(pc.p);
      const nodes = part.sc.nodes;
      let ni = part.ni;
      for (let c = pc.s; c < pc.e; ) {
        while (nodes[ni].start + nodes[ni].len <= c) ni++;
        const nd = nodes[ni];
        const upto = Math.min(pc.e, nd.start + nd.len);
        if (pending) {
          part.outs[ni] += pending;
          pending = '';
        }
        part.outs[ni] += nd.isText ? nd.text.slice(c - nd.start, upto - nd.start) : SENT;
        anchor = { outs: part.outs, idx: ni };
        c = upto;
      }
      part.ni = ni;
    }

    const content: Node[] = [];
    for (const pt of parts) {
      pt.sc.nodes.forEach((nd, i) => {
        const s = pt.outs[i];
        if (nd.isText) {
          if (s === '') detach(nd.el);
          else if (!s.includes('\t')) {
            nd.el.textContent = s;
            nd.el.setAttributeNS(XML_NS, 'xml:space', 'preserve');
          } else {
            for (const t of textEls(doc, s)) nd.el.parentNode!.insertBefore(t, nd.el);
            detach(nd.el);
          }
        } else {
          const at = s.indexOf(SENT);
          const parent = nd.el.parentNode!;
          for (const t of textEls(doc, at < 0 ? s : s.slice(0, at))) parent.insertBefore(t, nd.el);
          if (at < 0) detach(nd.el);
          else {
            const after = nd.el.nextSibling;
            for (const t of textEls(doc, s.slice(at + 1))) parent.insertBefore(t, after);
          }
        }
      });
      if (pt.lo !== -Infinity || pt.hi !== Infinity)
        for (const lf of pt.sc.leaves) if (lf.pos < pt.lo || lf.pos >= pt.hi) detach(lf.el);
      // 文字被删光的 run、空的超链接一并清理
      for (const r of Array.from(pt.clone.getElementsByTagNameNS(W, 'r')))
        if (kids(r).every((k) => isW(k, 'rPr'))) detach(r);
      for (const h of Array.from(pt.clone.getElementsByTagNameNS(W, 'hyperlink')))
        if (!h.getElementsByTagNameNS(W, 'r').length) detach(h);
      for (const c of Array.from(pt.clone.childNodes)) if (!isW(c, 'pPr')) content.push(c);
    }

    // 新增段落的格式来源：拆分出来的段落沿用原段落；全新段落优先沿用上一段（上一段是标题则用下一段）
    let styleSrc: number | null = firstSrc >= 0 ? firstSrc : o.host;
    if (styleSrc === null) {
      const pv = prevHost(oi);
      const nx = nextHost(oi);
      styleSrc = pv !== null && paras[pv].heading === null ? pv : nx !== null ? nx : pv;
    }

    if (pending) {
      const r = doc.createElementNS(W, 'w:r');
      const rPr = styleSrc !== null ? firstRunProps(styleSrc) : null;
      if (rPr) r.appendChild(rPr);
      for (const t of textEls(doc, pending)) r.appendChild(t);
      content.push(r);
    }

    let el: Element;
    if (hostEl) {
      el = hostEl;
      stripContent(el);
    } else {
      el = doc.createElementNS(W, 'w:p');
      const srcPr = styleSrc !== null ? child(els[styleSrc], 'pPr') : undefined;
      if (srcPr) {
        const cp = srcPr.cloneNode(true) as Element;
        const sect = child(cp, 'sectPr');
        if (sect) cp.removeChild(sect);
        el.appendChild(cp);
      }
      const nh = nextHost(oi);
      const nextEl: Element | null = nh !== null ? els[nh] : null;
      const prev = prevEl as Element | null;
      if (nextEl && !(isW(nextEl.parentNode, 'tc') && prev && prev.parentNode !== nextEl.parentNode))
        nextEl.parentNode!.insertBefore(el, nextEl);
      else if (prev) prev.parentNode!.insertBefore(el, prev.nextSibling);
      else if (nextEl) nextEl.parentNode!.insertBefore(el, nextEl);
      else firstEl.parentNode!.insertBefore(el, firstEl);
    }
    for (const c of content) el.appendChild(c);
    prevEl = el;
  });

  // 段落标记被删掉的段落（整段删除或并入了别的段落）
  for (const k of range.members) {
    if (hosts.has(k)) continue;
    removePara(els[k]);
    for (let j = k + 1; j <= range.lastPara && !memberSet.has(j); j++)
      if (paras[j].text === '' && !paras[j].hasObject) removePara(els[j]);
  }

  let xml = new XMLSerializer().serializeToString(doc);
  xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml.replace(/^\s*<\?xml[^>]*\?>\s*/, '');
  model.zip.file('word/document.xml', xml);
  return model.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
