/**
 * 比对核心：
 * 1. 把原文档与片段切成「词元」（中文按字、英文按词、数字整体、空白成段）。
 * 2. 用三元组指纹在原文里定位片段所属的连续段落范围。
 * 3. 先做段落级对齐（完全相同 → 相似 → 拆分/合并 → 顺序配对），
 *    再在每组内部做词元级差异，得到一串「修改块」。
 * 4. 根据每个修改块的接受/拒绝状态，重建最终段落。
 */
import { diff_match_patch } from 'diff-match-patch';

export interface SrcPara {
  text: string;
  /** 表格中非行尾单元格的最后一段：纯文本里它后面是制表符而不是换行 */
  cellEnd: boolean;
  /** 段落里含图片等非文字对象 */
  hasObject: boolean;
}

export interface Tok {
  text: string;
  /** 用于比较的键（忽略空白差异时，所有空白归一为一个空格） */
  key: string;
  para: number;
  s: number;
  e: number;
  /** 段落标记 */
  br: boolean;
}

export interface Unit {
  /** 组成这个对齐单元的原文段落下标（普通段落只有一个；表格的一行是一个单元） */
  paras: number[];
}

export type Status = 'pending' | 'accepted' | 'rejected';
export type HunkKind = 'ins' | 'del' | 'rep';

export interface Hunk {
  id: number;
  a0: number;
  a1: number;
  b0: number;
  b1: number;
  kind: HunkKind;
  /** 只有空白差异，在「忽略空白」模式下自动保留原文、不进入审阅 */
  trivial: boolean;
  /** 位于片段首尾的纯删除：可能只是对方没有复制这部分 */
  edge: boolean;
}

export type Seg = { eq: true; a0: number; a1: number } | { eq: false; hunk: number };

export interface Prep {
  paras: SrcPara[];
  units: Unit[];
  unitToks: Tok[][];
  fragToks: Tok[][];
  /** 段落下标 → 所属单元下标（不属于任何单元为 -1） */
  unitOfPara: number[];
  ignoreWs: boolean;
}

export interface Session {
  prep: Prep;
  us: number;
  ue: number;
  A: Tok[];
  B: Tok[];
  segs: Seg[];
  hunks: Hunk[];
  /** 需要人工审阅的修改块（按文档顺序） */
  review: Hunk[];
  firstPara: number;
  lastPara: number;
  members: number[];
}

export type Piece =
  | { p: number; s: number; e: number }
  /** 新增文字；src 指向它所替换的原文位置，导出时据此沿用原有的字符格式 */
  | { t: string; src?: { p: number; c: number } };

export interface OutPara {
  pieces: Piece[];
  /** 这段沿用哪个原文段落的段落标记（格式）；null 表示新增段落 */
  host: number | null;
}

/* ------------------------------------------------------------------ */
/* 分词                                                                 */
/* ------------------------------------------------------------------ */

const TOKEN_RE =
  /[\t\v]|[^\S\t\v]+|\d+(?:[.,]\d+)*|[A-Za-z\u00C0-\u024F\u0400-\u04FF]+(?:['’][A-Za-z\u00C0-\u024F]+)*|[\uD800-\uDBFF][\uDC00-\uDFFF]|[\s\S]/g;
const INVISIBLE_RE = /^[\s\u200B-\u200D\u2060\uFEFF\u00AD]+$/;

function tokenize(text: string, para: number, ignoreWs: boolean): Tok[] {
  const out: Tok[] = [];
  TOKEN_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = TOKEN_RE.exec(text))) {
    const t = m[0];
    let key = t;
    if (t === '\v') key = '\n';
    else if (t !== '\t' && ignoreWs && INVISIBLE_RE.test(t)) key = ' ';
    out.push({ text: t, key, para, s: m.index, e: m.index + t.length, br: false });
  }
  return out;
}

const significant = (t: Tok) => !t.br && !INVISIBLE_RE.test(t.text);

export function splitFragment(text: string): string[] {
  return text
    .replace(/\r\n?/g, '\n')
    .split(/[\n\v\f\u2028\u2029]/)
    .map((l) => l.replace(/[\u200B\u2060\uFEFF]/g, ''))
    .filter((l) => l.trim() !== '');
}

function shingles(toks: Tok[], k: number): Set<string> {
  const keys: string[] = [];
  for (const t of toks) if (significant(t)) keys.push(t.key);
  const set = new Set<string>();
  if (!keys.length) return set;
  if (keys.length < k) {
    set.add(keys.join('\u0001'));
    return set;
  }
  for (let i = 0; i + k <= keys.length; i++) set.add(keys.slice(i, i + k).join('\u0001'));
  return set;
}

export function prepare(paras: SrcPara[], fragText: string, ignoreWs: boolean): Prep {
  const base = prepareOriginal(paras, ignoreWs);
  return { ...base, fragToks: fragmentTokens(fragText, ignoreWs) };
}

/** 复用已经计算好的原文模型，只增加片段词元。 */
export function prepareFragment(base: Prep, fragText: string): Prep {
  return { ...base, fragToks: fragmentTokens(fragText, base.ignoreWs) };
}

function fragmentTokens(fragText: string, ignoreWs: boolean): Tok[][] {
  return splitFragment(fragText).map((line, j) => {
    const toks = tokenize(line, j, ignoreWs);
    toks.push({ text: '\n', key: '\n', para: j, s: line.length, e: line.length, br: true });
    return toks;
  });
}

export function prepareOriginal(paras: SrcPara[], ignoreWs: boolean): Prep {
  let units: Unit[] = [];
  let cur: number[] | null = null;
  paras.forEach((p, i) => {
    const blank = p.text.trim() === '';
    if (cur) {
      cur.push(i);
      if (!p.cellEnd) {
        units.push({ paras: cur });
        cur = null;
      }
    } else if (p.cellEnd) {
      cur = [i];
    } else if (!blank) {
      units.push({ paras: [i] });
    }
  });
  if (cur) units.push({ paras: cur });
  units = units.filter((u) => u.paras.some((i) => paras[i].text.trim() !== ''));

  const unitOfPara = new Array<number>(paras.length).fill(-1);
  const unitToks = units.map((u, ui) => {
    const toks: Tok[] = [];
    u.paras.forEach((pi, k) => {
      unitOfPara[pi] = ui;
      const text = paras[pi].text;
      for (const t of tokenize(text, pi, ignoreWs)) toks.push(t);
      const last = k === u.paras.length - 1;
      toks.push({ text: '\n', key: last ? '\n' : '\t', para: pi, s: text.length, e: text.length, br: true });
    });
    return toks;
  });

  return { paras, units, unitToks, fragToks: [], unitOfPara, ignoreWs };
}

/* ------------------------------------------------------------------ */
/* 定位                                                                 */
/* ------------------------------------------------------------------ */

export interface Located {
  us: number;
  ue: number;
  confidence: number;
}

function coverage(prep: Prep, us: number, ue: number, frag: Set<string>): number {
  if (!frag.size) return 0;
  const seen = new Set<string>();
  for (let u = us; u < ue; u++) for (const s of shingles(prep.unitToks[u], 3)) if (frag.has(s)) seen.add(s);
  return seen.size / frag.size;
}

function fragShingles(prep: Prep): Set<string> {
  const frag = new Set<string>();
  for (const t of prep.fragToks) for (const s of shingles(t, 3)) frag.add(s);
  return frag;
}

/** 片段指纹在指定范围内的覆盖率（0–1） */
export function rangeConfidence(prep: Prep, us: number, ue: number): number {
  return coverage(prep, us, ue, fragShingles(prep));
}

function locateShort(prep: Prep): Located | null {
  const fragKeys = new Set(prep.fragToks.flatMap((line) => line.filter(significant).map((t) => t.key)));
  if (!fragKeys.size) return null;
  let bestUnit = -1;
  let bestScore = 0;
  prep.units.forEach((unit, u) => {
    const keys = unit.paras.flatMap((p) => tokenize(prep.paras[p].text, p, prep.ignoreWs)).filter(significant).map((t) => t.key);
    const positions = keys.map((k, i) => fragKeys.has(k) ? i : -1).filter((i) => i >= 0);
    const matched = new Set(keys.filter((k) => fragKeys.has(k))).size;
    if (!matched) return;
    const span = positions[positions.length - 1] - positions[0] + 1;
    const density = matched / Math.max(1, span);
    // 集合覆盖率避免重复单字把置信度放大；密度惩罚散落在长段中的套话。
    const score = (matched / fragKeys.size) * (0.6 + 0.4 * density);
    if (score > bestScore) { bestScore = score; bestUnit = u; }
  });
  return bestScore >= 0.65 && bestUnit >= 0 ? { us: bestUnit, ue: bestUnit + 1, confidence: bestScore } : null;
}

export function locate(prep: Prep): Located | null {
  const frag = fragShingles(prep);
  const F = frag.size;
  const n = prep.units.length;
  if (!F || !n) return locateShort(prep);

  const hits = new Float64Array(n);
  const total = new Float64Array(n);
  for (let u = 0; u < n; u++) {
    const sh = shingles(prep.unitToks[u], 3);
    total[u] = sh.size;
    let h = 0;
    for (const s of sh) if (frag.has(s)) h++;
    hits[u] = h;
  }

  // 最大子段和：命中多的段落加分，无关段落扣分
  let best = 0;
  let bs = -1;
  let be = -1;
  let cur = 0;
  let cs = 0;
  for (let u = 0; u < n; u++) {
    const score = hits[u] - 0.2 * Math.min(total[u], F);
    if (cur <= 0) {
      cur = score;
      cs = u;
    } else cur += score;
    if (cur > best) {
      best = cur;
      bs = cs;
      be = u + 1;
    }
  }
  if (bs < 0) return locateShort(prep);

  const weak = (u: number) => hits[u] < 3 && hits[u] < 0.5 * total[u];
  while (be - bs > 1 && weak(bs)) bs++;
  while (be - bs > 1 && weak(be - 1)) be--;

  const confidence = coverage(prep, bs, be, frag);
  if (bs === be - 1 && prep.units[bs].paras.length === 1) {
    const originalText = prep.paras[prep.units[bs].paras[0]].text.replace(/\r/g, '');
    const fragmentText = prep.fragToks.map((line) => line.filter((t) => !t.br).map((t) => t.text).join('')).join('');
    if (originalText !== fragmentText && confidence < 0.65) return locateShort(prep);
  }
  return { us: bs, ue: be, confidence };
}

/* ------------------------------------------------------------------ */
/* 差异                                                                 */
/* ------------------------------------------------------------------ */

const dmp = new diff_match_patch();
dmp.Diff_Timeout = 2;

/** 对两个键数组做差异，返回 [操作, 词元数] 列表（-1 删除 / 0 相同 / 1 新增） */
function diffKeys(a: string[], b: string[], cleanup: boolean): [number, number][] {
  const map = new Map<string, string>([
    [' ', ' '],
    ['\n', '\n'],
    ['\t', '\t'],
  ]);
  let next = 0x100;
  let overflow = false;
  const enc = (keys: string[]) => {
    const out: string[] = [];
    for (const k of keys) {
      let c = map.get(k);
      if (c === undefined) {
        if (next === 0xd800) next = 0xe000;
        if (next > 0xfffd) {
          overflow = true;
          c = '\ufffd';
        } else {
          c = String.fromCharCode(next++);
          map.set(k, c);
        }
      }
      out.push(c);
    }
    return out.join('');
  };
  const sa = enc(a);
  const sb = enc(b);

  if (overflow) {
    // 极端情况（不同词元超过六万种）：退化为公共前后缀 + 整体替换
    let p = 0;
    while (p < a.length && p < b.length && a[p] === b[p]) p++;
    let q = 0;
    while (q < a.length - p && q < b.length - p && a[a.length - 1 - q] === b[b.length - 1 - q]) q++;
    const res: [number, number][] = [
      [0, p],
      [-1, a.length - p - q],
      [1, b.length - p - q],
      [0, q],
    ];
    return res.filter((x) => x[1] > 0);
  }

  const d = dmp.diff_main(sa, sb, false);
  if (cleanup) dmp.diff_cleanupSemantic(d);
  return d.map(([op, s]) => [op, s.length] as [number, number]);
}

function dice(a: Set<string>, b: Set<string>): number {
  if (!a.size || !b.size) return 0;
  const [s, l] = a.size < b.size ? [a, b] : [b, a];
  let c = 0;
  for (const x of s) if (l.has(x)) c++;
  return (2 * c) / (a.size + b.size);
}

function contained(small: Set<string>, bigs: Set<string>[]): boolean {
  if (small.size < 4) return false;
  let c = 0;
  for (const x of small) if (bigs.some((b) => b.has(x))) c++;
  return c / small.size >= 0.6;
}

const SIM_THRESHOLD = 0.3;

/** 相似度加权的段落对齐（动态规划），返回匹配上的 (i, j) 对 */
function simPairs(U: Set<string>[], V: Set<string>[]): [number, number][] {
  const n = U.length;
  const m = V.length;
  if (n * m > 200_000) return [];
  const sim = new Float32Array(n * m);
  for (let i = 0; i < n; i++) for (let j = 0; j < m; j++) sim[i * m + j] = dice(U[i], V[j]);
  const w = m + 1;
  const S = new Float64Array((n + 1) * w);
  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      let v = Math.max(S[(i - 1) * w + j], S[i * w + j - 1]);
      const s = sim[(i - 1) * m + j - 1];
      if (s >= SIM_THRESHOLD) v = Math.max(v, S[(i - 1) * w + j - 1] + s);
      S[i * w + j] = v;
    }
  }
  const pairs: [number, number][] = [];
  let i = n;
  let j = m;
  while (i > 0 && j > 0) {
    const s = sim[(i - 1) * m + j - 1];
    const v = S[i * w + j];
    if (s >= SIM_THRESHOLD && Math.abs(v - (S[(i - 1) * w + j - 1] + s)) < 1e-9) {
      pairs.push([i - 1, j - 1]);
      i--;
      j--;
    } else if (v === S[(i - 1) * w + j]) i--;
    else j--;
  }
  return pairs.reverse();
}

interface Group {
  us: number[];
  vs: number[];
}

function alignGroups(prep: Prep, us: number, ue: number): Group[] {
  const sigKey = (toks: Tok[]) =>
    toks
      .filter(significant)
      .map((t) => t.key)
      .join('\u0001');
  const ak: string[] = [];
  for (let u = us; u < ue; u++) ak.push(sigKey(prep.unitToks[u]));
  const bk = prep.fragToks.map(sigKey);

  const biU = new Map<number, Set<string>>();
  const biV = new Map<number, Set<string>>();
  const unitBi = (u: number) => {
    let s = biU.get(u);
    if (!s) biU.set(u, (s = shingles(prep.unitToks[u], 2)));
    return s;
  };
  const fragBi = (v: number) => {
    let s = biV.get(v);
    if (!s) biV.set(v, (s = shingles(prep.fragToks[v], 2)));
    return s;
  };

  const groups: Group[] = [];

  const flushGap = (U: number[], V: number[]) => {
    if (!U.length) {
      for (const v of V) groups.push({ us: [], vs: [v] });
      return;
    }
    if (!V.length) {
      for (const u of U) groups.push({ us: [u], vs: [] });
      return;
    }
    const matches = simPairs(U.map(unitBi), V.map(fragBi));
    let pu = 0;
    let pv = 0;
    let prev: Group | null = null;
    const between = (uEnd: number, vEnd: number, next: Group | null) => {
      const U2 = U.slice(pu, uEnd);
      const V2 = V.slice(pv, vEnd);
      // 段落被拆分：多出来的片段段落其实来自相邻的原文段落
      while (V2.length && prev && contained(fragBi(V2[0]), prev.us.map(unitBi))) prev.vs.push(V2.shift()!);
      while (V2.length && next && contained(fragBi(V2[V2.length - 1]), next.us.map(unitBi)))
        next.vs.unshift(V2.pop()!);
      // 段落被合并：多出来的原文段落被并进了相邻的片段段落
      while (U2.length && prev && contained(unitBi(U2[0]), prev.vs.map(fragBi))) prev.us.push(U2.shift()!);
      while (U2.length && next && contained(unitBi(U2[U2.length - 1]), next.vs.map(fragBi)))
        next.us.unshift(U2.pop()!);
      // 剩下的按顺序配对，视为「整段改写」
      const k = Math.min(U2.length, V2.length);
      for (let x = 0; x < k; x++) groups.push({ us: [U2[x]], vs: [V2[x]] });
      for (let x = k; x < U2.length; x++) groups.push({ us: [U2[x]], vs: [] });
      for (let x = k; x < V2.length; x++) groups.push({ us: [], vs: [V2[x]] });
    };
    for (const [a, b] of matches) {
      const g: Group = { us: [U[a]], vs: [V[b]] };
      between(a, b, g);
      groups.push(g);
      prev = g;
      pu = a + 1;
      pv = b + 1;
    }
    between(U.length, V.length, null);
  };

  let i = 0;
  let j = 0;
  let gu: number[] = [];
  let gv: number[] = [];
  for (const [op, c] of diffKeys(ak, bk, false)) {
    if (op === 0) {
      flushGap(gu, gv);
      gu = [];
      gv = [];
      for (let k = 0; k < c; k++) groups.push({ us: [us + i + k], vs: [j + k] });
      i += c;
      j += c;
    } else if (op === -1) {
      for (let k = 0; k < c; k++) gu.push(us + i + k);
      i += c;
    } else {
      for (let k = 0; k < c; k++) gv.push(j + k);
      j += c;
    }
  }
  flushGap(gu, gv);
  return groups;
}

export function buildSession(prep: Prep, us: number, ue: number): Session {
  const A: Tok[] = [];
  const B: Tok[] = [];
  const aOff = new Map<number, number>();
  const bOff: number[] = [];
  for (let u = us; u < ue; u++) {
    aOff.set(u, A.length);
    for (const t of prep.unitToks[u]) A.push(t);
  }
  prep.fragToks.forEach((toks) => {
    bOff.push(B.length);
    for (const t of toks) B.push(t);
  });

  const segs: Seg[] = [];
  const hunks: Hunk[] = [];
  const pushEq = (a0: number, a1: number) => {
    if (a1 <= a0) return;
    const last = segs[segs.length - 1];
    if (last && last.eq && last.a1 === a0) last.a1 = a1;
    else segs.push({ eq: true, a0, a1 });
  };
  const pushHunk = (a0: number, a1: number, b0: number, b1: number): Hunk => {
    let trivial = prep.ignoreWs;
    if (trivial) {
      for (let x = a0; x < a1 && trivial; x++) if (A[x].br || !INVISIBLE_RE.test(A[x].text)) trivial = false;
      for (let x = b0; x < b1 && trivial; x++) if (B[x].br || !INVISIBLE_RE.test(B[x].text)) trivial = false;
    }
    const h: Hunk = {
      id: hunks.length,
      a0,
      a1,
      b0,
      b1,
      kind: a1 === a0 ? 'ins' : b1 === b0 ? 'del' : 'rep',
      trivial,
      edge: false,
    };
    hunks.push(h);
    segs.push({ eq: false, hunk: h.id });
    return h;
  };

  const lastFrag = prep.fragToks.length - 1;
  let aPos = 0;
  let bPos = 0;
  for (const g of alignGroups(prep, us, ue)) {
    if (g.us.length && g.vs.length) {
      const a0 = aOff.get(g.us[0])!;
      const lastU = g.us[g.us.length - 1];
      const aEnd = aOff.get(lastU)! + prep.unitToks[lastU].length;
      const b0 = bOff[g.vs[0]];
      const lastV = g.vs[g.vs.length - 1];
      const bEnd = bOff[lastV] + prep.fragToks[lastV].length;
      const ak: string[] = [];
      for (let x = a0; x < aEnd - 1; x++) ak.push(A[x].key);
      const bk: string[] = [];
      for (let x = b0; x < bEnd - 1; x++) bk.push(B[x].key);

      let i = a0;
      let j = b0;
      let hi = -1;
      let hj = -1;
      const mine: Hunk[] = [];
      const closeHunk = () => {
        if (hi >= 0) mine.push(pushHunk(hi, i, hj, j));
        hi = hj = -1;
      };
      for (const [op, c] of diffKeys(ak, bk, true)) {
        if (op === 0) {
          closeHunk();
          pushEq(i, i + c);
          i += c;
          j += c;
        } else {
          if (hi < 0) {
            hi = i;
            hj = j;
          }
          if (op === -1) i += c;
          else j += c;
        }
      }
      closeHunk();
      pushEq(aEnd - 1, aEnd);
      aPos = aEnd;
      bPos = bEnd;

      if (mine.length) {
        const first = mine[0];
        const last = mine[mine.length - 1];
        if (g.vs[0] === 0 && first.kind === 'del' && first.a0 === a0 && first.a1 < aEnd - 1) first.edge = true;
        if (lastV === lastFrag && last.kind === 'del' && last.a1 === aEnd - 1 && last.a0 > a0) last.edge = true;
      }
    } else if (g.us.length) {
      const u = g.us[0];
      const a0 = aOff.get(u)!;
      pushHunk(a0, a0 + prep.unitToks[u].length, bPos, bPos);
      aPos = a0 + prep.unitToks[u].length;
    } else {
      const v = g.vs[0];
      pushHunk(aPos, aPos, bOff[v], bOff[v] + prep.fragToks[v].length);
      bPos = bOff[v] + prep.fragToks[v].length;
    }
  }

  const members: number[] = [];
  for (let u = us; u < ue; u++) for (const p of prep.units[u].paras) members.push(p);

  return {
    prep,
    us,
    ue,
    A,
    B,
    segs,
    hunks,
    review: hunks.filter((h) => !h.trivial),
    firstPara: members[0],
    lastPara: members[members.length - 1],
    members,
  };
}

/* ------------------------------------------------------------------ */
/* 按审阅结果重建                                                         */
/* ------------------------------------------------------------------ */

export type StatusOf = (id: number) => Status;

export function resolve(session: Session, statusOf: StatusOf): OutPara[] {
  const { A, B, segs, hunks } = session;
  const outs: OutPara[] = [];
  let cur: Piece[] = [];
  const orig = (t: Tok) => {
    if (t.br) {
      outs.push({ pieces: cur, host: t.para });
      cur = [];
      return;
    }
    const last = cur[cur.length - 1];
    if (last && 'p' in last && last.p === t.para && last.e === t.s) last.e = t.e;
    else cur.push({ p: t.para, s: t.s, e: t.e });
  };
  let src: { p: number; c: number } | undefined;
  const added = (t: Tok) => {
    if (t.br) {
      outs.push({ pieces: cur, host: null });
      cur = [];
      return;
    }
    const last = cur[cur.length - 1];
    if (last && 't' in last) last.t += t.text;
    else cur.push(src ? { t: t.text, src } : { t: t.text });
  };
  for (const seg of segs) {
    if (seg.eq) {
      for (let x = seg.a0; x < seg.a1; x++) orig(A[x]);
    } else {
      const h = hunks[seg.hunk];
      if (!h.trivial && statusOf(h.id) === 'accepted') {
        src = undefined;
        for (let x = h.a0; x < h.a1 && !src; x++) if (!A[x].br) src = { p: A[x].para, c: A[x].s };
        for (let x = h.b0; x < h.b1; x++) added(B[x]);
      } else for (let x = h.a0; x < h.a1; x++) orig(A[x]);
    }
  }
  if (cur.length) outs.push({ pieces: cur, host: null });
  return outs;
}

function outText(paras: SrcPara[], o: OutPara): string {
  return o.pieces.map((pc) => ('t' in pc ? pc.t : paras[pc.p].text.slice(pc.s, pc.e))).join('');
}

/** 合并后的全文（每段一个字符串） */
export function finalParagraphs(session: Session, outs: OutPara[]): string[] {
  const paras = session.prep.paras;
  const memberSet = new Set(session.members);
  const slots = new Map<number, OutPara[]>();
  let buf: OutPara[] = [];
  for (const o of outs) {
    buf.push(o);
    if (o.host !== null) {
      slots.set(o.host, buf);
      buf = [];
    }
  }
  const res: string[] = [];
  const clean = (s: string) => s.replace(/\v/g, '\n');
  paras.forEach((p, i) => {
    if (i < session.firstPara || i > session.lastPara || !memberSet.has(i)) res.push(clean(p.text));
    else for (const o of slots.get(i) ?? []) res.push(clean(outText(paras, o)));
    if (i === session.lastPara) for (const o of buf) res.push(clean(outText(paras, o)));
  });
  return res;
}

/* ------------------------------------------------------------------ */
/* 供界面使用的显示模型                                                    */
/* ------------------------------------------------------------------ */

export type SpanKind = 'eq' | 'ins' | 'del' | 'acc' | 'rej';

export interface Span {
  text: string;
  kind: SpanKind;
  hunk: number;
  /** 段落标记（¶）或「此处有已处理的修改」的定位点 */
  mark?: boolean;
}

export interface Block {
  id: string;
  spans: Span[];
  /** 样式来源的原文段落下标，新增段落为 -1 */
  para: number;
  inRange: boolean;
  /** 段落序号（从 1 起），0 表示不显示 */
  unitNo: number;
  object: boolean;
}

export function buildBlocks(session: Session, statusOf: StatusOf): Block[] {
  const { prep, A, B, segs, hunks, firstPara, lastPara } = session;
  const paras = prep.paras;
  const memberSet = new Set(session.members);
  const blocks: Block[] = [];

  const numberOf = (p: number) => {
    const u = prep.unitOfPara[p];
    return u >= 0 && prep.units[u].paras[0] === p ? u + 1 : 0;
  };
  const plain = (p: number, inRange: boolean) => {
    const para = paras[p];
    if (para.text.trim() === '' && !para.hasObject) return;
    blocks.push({
      id: 'p' + p,
      spans: para.text ? [{ text: para.text.replace(/\v/g, '\n'), kind: 'eq', hunk: -1 }] : [],
      para: p,
      inRange,
      unitNo: numberOf(p),
      object: para.hasObject,
    });
  };

  for (let p = 0; p < firstPara; p++) plain(p, false);

  let cur: Span[] = [];
  let curPara = -1;
  let curNo = 0;
  let deferred: number[] = [];
  let n = 0;
  const push = (text: string, kind: SpanKind, hunk: number, mark?: boolean) => {
    const last = cur[cur.length - 1];
    if (last && !mark && !last.mark && last.kind === kind && last.hunk === hunk) last.text += text;
    else cur.push({ text, kind, hunk, mark });
  };
  const close = () => {
    const object = curPara >= 0 && paras[curPara].hasObject;
    if (cur.length || object)
      blocks.push({ id: 'r' + n++, spans: cur, para: curPara, inRange: true, unitNo: curNo, object });
    cur = [];
    curPara = -1;
    curNo = 0;
    for (const p of deferred) plain(p, true);
    deferred = [];
  };
  const origTok = (t: Tok, kind: SpanKind, hunk: number, visible: boolean) => {
    if (visible && curPara < 0) {
      curPara = t.para;
      curNo = t.s === 0 ? numberOf(t.para) : 0;
    }
    if (t.br) {
      for (let p = t.para + 1; p <= lastPara && !memberSet.has(p); p++) deferred.push(p);
      if (visible) {
        if (kind === 'del') push('¶', 'del', hunk, true);
        close();
      }
    } else if (visible) {
      push(t.text === '\v' ? '\n' : t.text, kind, hunk);
    }
  };
  const fragTok = (t: Tok, kind: SpanKind, hunk: number) => {
    if (t.br) {
      if (kind === 'ins') push('¶', 'ins', hunk, true);
      close();
    } else push(t.text, kind, hunk);
  };

  for (const seg of segs) {
    if (seg.eq) {
      for (let x = seg.a0; x < seg.a1; x++) origTok(A[x], 'eq', -1, true);
      continue;
    }
    const h = hunks[seg.hunk];
    if (h.trivial) {
      for (let x = h.a0; x < h.a1; x++) origTok(A[x], 'eq', -1, true);
      continue;
    }
    const st = statusOf(h.id);
    if (st === 'pending') {
      for (let x = h.a0; x < h.a1; x++) origTok(A[x], 'del', h.id, true);
      for (let x = h.b0; x < h.b1; x++) fragTok(B[x], 'ins', h.id);
    } else if (st === 'accepted') {
      for (let x = h.a0; x < h.a1; x++) origTok(A[x], 'del', h.id, false);
      // 定位点放在前面，保证整段新增被接受后仍然能在文档里点到它
      if (h.b1 === h.b0 || B[h.b0].br) push('', 'acc', h.id, true);
      for (let x = h.b0; x < h.b1; x++) fragTok(B[x], 'acc', h.id);
    } else {
      if (h.a1 === h.a0 || A[h.a0].br) push('', 'rej', h.id, true);
      for (let x = h.a0; x < h.a1; x++) origTok(A[x], 'rej', h.id, true);
    }
  }
  if (cur.length) close();
  for (const p of deferred) plain(p, true);

  for (let p = lastPara + 1; p < paras.length; p++) plain(p, false);
  return blocks;
}

export interface HunkPreview {
  before: string;
  after: string;
  del: string;
  ins: string;
  moreBefore: boolean;
  moreAfter: boolean;
  /** 所在段落序号（从 1 起） */
  unitNo: number;
  wholePara: boolean;
  /** 修改位于合并范围的最末尾（在最后一段之后） */
  tail: boolean;
}

export function hunkPreview(session: Session, h: Hunk): HunkPreview {
  const { A, B, prep } = session;
  const txt = (toks: Tok[]) => toks.map((t) => (t.br ? '¶' : t.text === '\v' ? '↵' : t.text)).join('');
  const del = txt(A.slice(h.a0, h.a1));
  const ins = txt(B.slice(h.b0, h.b1));
  const LIMIT = 16;
  let before = '';
  let i = h.a0 - 1;
  while (i >= 0 && !A[i].br && before.length < LIMIT) before = A[i--].text + before;
  const moreBefore = i >= 0 && !A[i].br;
  let after = '';
  let k = h.a1;
  while (k < A.length && !A[k].br && after.length < LIMIT) after += A[k++].text;
  const moreAfter = k < A.length && !A[k].br;
  const at = A[Math.min(h.a0, A.length - 1)];
  const wholePara =
    (h.kind === 'ins' && B[h.b1 - 1].br && (h.a0 === 0 || A[h.a0 - 1].br)) ||
    (h.kind === 'del' && A[h.a1 - 1].br && (h.a0 === 0 || A[h.a0 - 1].br));
  return {
    before: before.replace(/\v/g, ' '),
    after: after.replace(/\v/g, ' '),
    del,
    ins,
    moreBefore,
    moreAfter,
    unitNo: prep.unitOfPara[at.para] + 1,
    wholePara,
    tail: h.a0 >= A.length,
  };
}
