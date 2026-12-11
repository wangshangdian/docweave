import { buildSession, locate, prepare, prepareFragment, type Located, type Session, type SrcPara } from './compare';

export interface FragmentInput {
  id: number;
  name: string;
  text: string;
}

export interface FragmentPlan extends FragmentInput {
  located: Located | null;
  error: string | null;
  conflict: boolean;
  /** 纯新增段落无法凭自身定位，按添加顺序放在相邻片段之间 */
  insertOnly?: boolean;
  /** 新增段落插入到第几个原文单元之后（1-based） */
  insertAfter?: number;
}

export interface MergePlan {
  fragments: FragmentPlan[];
  usable: FragmentPlan[];
  candidate: string;
  session: Session;
  sources: Map<number, number>;
}

/** 先逐片定位，再按文档顺序拼出完整候选稿；重叠片段保留原文，绝不静默覆盖。 */
export function planMerge(paras: SrcPara[], fragments: FragmentInput[], ignoreWs: boolean): MergePlan {
  const original = prepare(paras, '', ignoreWs);
  const located = fragments.map((f): FragmentPlan => {
    const prep = prepareFragment(original, f.text);
    const range = prep.fragToks.length ? locate(prep) : null;
    return {
      ...f,
      located: range,
      error: range ? null : '没有在原文中找到足够相似的内容。请补充几句未改动的上下文，或确认它来自这份主文件。',
      conflict: false,
    };
  });

  // 先认领高置信度区间；同一段被两处修改时，让用户明确取舍。
  const claimed = new Set<number>();
  for (const f of [...located].sort((a, b) => (b.located?.confidence ?? 0) - (a.located?.confidence ?? 0))) {
    if (!f.located) continue;
    const units = Array.from({ length: f.located.ue - f.located.us }, (_, i) => f.located!.us + i);
    if (units.some((u) => claimed.has(u))) {
      f.conflict = true;
      f.error = '与另一片段定位到同一段原文。请返回调整片段内容，只保留此处需要合并的修改。';
    } else for (const u of units) claimed.add(u);
  }

  // 找不到原文锚点的新增段落，按添加顺序放进相邻片段之间。
  for (let i = 0; i < located.length; i++) {
    const f = located[i];
    if (f.located || f.conflict) continue;
    const prev = located.slice(0, i).reverse().find((x) => x.located && !x.conflict);
    const next = located.slice(i + 1).find((x) => x.located && !x.conflict);
    if (!prev || !next || next.located!.us < prev.located!.ue) {
      f.error = '没有找到原文锚点，且缺少可靠的前后片段来确定插入位置。请补充上下文，或把新增内容并入相邻片段。';
      continue;
    }
    f.located = { us: prev.located!.us, ue: prev.located!.ue, confidence: 0 };
    f.insertAfter = prev.located!.ue;
    f.insertOnly = true;
    f.error = null;
  }

  const usable = located.filter((f) => f.located && !f.conflict).sort((a, b) => a.located!.us - b.located!.us);
  const insertions = new Map<number, FragmentPlan[]>();
  for (const f of usable) if (f.insertOnly) {
    const anchor = original.units[f.insertAfter! - 1].paras;
    const after = anchor[anchor.length - 1] + 1;
    insertions.set(after, [...(insertions.get(after) ?? []), f]);
  }
  const replacements = usable.filter((f) => !f.insertOnly);
  const chunks: string[] = [];
  const candidateSources: (number | null)[] = [];
  const appendCandidate = (text: string, source: number | null) => {
    chunks.push(text);
    const normalized = text.replace(/\r\n?/g, '\n').replace(/[\u200B\u2060\uFEFF]/g, '');
    for (const line of normalized.split(/[\n\v\f\u2028\u2029]/)) if (line.trim() !== '') candidateSources.push(source);
  };
  let p = 0;
  for (const f of replacements) {
    const { us, ue } = f.located!;
    const first = original.units[us].paras[0];
    for (; p < first; p++) appendCandidate(paraText(paras[p]), null);
    appendCandidate(f.text.replace(/\r\n?/g, '\n').replace(/[\n\v\f]+$/, '') + '\n', f.id);
    const lastUnit = original.units[ue - 1].paras;
    p = lastUnit[lastUnit.length - 1] + 1;
    for (const ins of insertions.get(p) ?? []) appendCandidate(ins.text.replace(/\r\n?/g, '\n').replace(/[\n\v\f]+$/, '') + '\n', ins.id);
  }
  for (; p < paras.length; p++) appendCandidate(paraText(paras[p]), null);
  const candidate = chunks.join('');

  const prep = prepareFragment(original, candidate);
  const session = buildSession(prep, 0, prep.units.length);
  const sources = new Map<number, number>();
  for (const h of session.review) {
    let sourceId: number | undefined;
    if (h.b1 > h.b0) sourceId = candidateSources[session.B[h.b0].para] ?? undefined;
    if (sourceId === undefined) {
      const tok = session.A[Math.min(h.a0, session.A.length - 1)];
      if (!tok) continue;
      const unit = prep.unitOfPara[tok.para];
      sourceId = usable.find((f) => !f.insertOnly && unit >= f.located!.us && unit < f.located!.ue)?.id;
    }
    if (sourceId !== undefined) sources.set(h.id, sourceId);
  }
  return { fragments: located, usable, candidate, session, sources };
}

function paraText(p: SrcPara): string {
  return p.text.replace(/\v/g, '\n') + (p.cellEnd ? '\t' : '\n');
}
