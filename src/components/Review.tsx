import { Fragment, memo, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  buildBlocks,
  finalParagraphs,
  hunkPreview,
  resolve,
  type Block,
  type Hunk,
  type HunkPreview,
  type Status,
} from '../lib/compare';
import type { MergePlan } from '../lib/multi';
import { exportDocx, type DocModel, type ParaInfo } from '../lib/docx';
import { cn } from '../utils/cn';
import { IconCheck, IconCopy, IconDown, IconDownload, IconLeft, IconUndo, IconUp, IconX, Seal, btn } from './ui';

interface Props {
  doc: DocModel;
  plan: MergePlan;
  onBack: () => void;
}

const EMPTY: Record<number, Status> = {};
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function kindLabel(h: Hunk, pv: HunkPreview): string {
  if (pv.wholePara) return h.kind === 'ins' ? '新增段落' : '删除段落';
  if (pv.del === '¶' && pv.ins === '') return '合并段落';
  if (pv.ins === '¶' && pv.del === '') return '拆分段落';
  return h.kind === 'ins' ? '新增' : h.kind === 'del' ? '删除' : '修改';
}
const kindTone: Record<Hunk['kind'], string> = {
  ins: 'bg-pine-bg text-pine-ink',
  del: 'bg-seal-bg text-seal-ink',
  rep: 'bg-desk-2 text-ink-2',
};

/* ------------------------------------------------------------------ */
/* 文档段落                                                              */
/* ------------------------------------------------------------------ */

interface BlockProps {
  block: Block;
  info: ParaInfo | undefined;
  active: number | null;
  onPick: (id: number) => void;
}

const BlockView = memo(
  function BlockView({ block, info, active, onPick }: BlockProps) {
    const h = info?.heading ?? null;
    const Tag = h === null ? 'p' : 'h3';
    return (
      <Tag
        className={cn(
          'doc-text relative',
          h === 0
            ? 'mb-5 mt-1 text-center font-sans text-2xl font-bold leading-snug sm:text-[28px]'
            : h === 1
              ? 'mb-3 mt-7 font-sans text-xl font-bold leading-snug first:mt-0'
              : h === 2
                ? 'mb-2.5 mt-6 font-sans text-lg font-semibold leading-snug first:mt-0'
                : h !== null
                  ? 'mb-2 mt-5 font-sans text-base font-semibold leading-7 first:mt-0'
                  : info?.inTable
                    ? '-mt-px border border-line px-3 py-1.5 text-[15px] leading-7'
                    : 'mb-3.5 text-base leading-[1.95] sm:text-[17px]',
          info?.align === 'center' && 'text-center',
          info?.align === 'right' && 'text-right',
          !block.inRange && 'text-ink-3',
        )}
      >
        {block.unitNo > 0 && (
          <span
            aria-hidden="true"
            className="absolute -left-10 top-0 hidden w-8 select-none text-right font-mono text-[11px] font-normal text-ink-3 sm:block"
          >
            {block.unitNo}
          </span>
        )}
        {block.spans.map((sp, i) => {
          if (sp.hunk < 0) return <Fragment key={i}>{sp.text}</Fragment>;
          const on = sp.hunk === active;
          const common = { 'data-hunk': sp.hunk, onClick: () => onPick(sp.hunk) };
          if (sp.mark && sp.text === '')
            return (
              <span
                key={i}
                {...common}
                className={cn('d d-dot', `d-${sp.kind}`, on && 'd-active')}
                title={sp.kind === 'acc' ? '此处有一处已接受的修改' : '此处有一处已拒绝的修改'}
              />
            );
          const El = sp.kind === 'ins' ? 'ins' : sp.kind === 'del' ? 'del' : 'span';
          return (
            <El key={i} {...common} className={cn('d', `d-${sp.kind}`, sp.mark && 'd-mark', on && 'd-active')}>
              {sp.text}
            </El>
          );
        })}
        {block.object && (
          <span className="mx-1 inline-block rounded border border-dashed border-line-2 px-2 align-middle font-sans text-xs font-normal leading-6 text-ink-3">
            图片或嵌入对象 · 导出时保留
          </span>
        )}
      </Tag>
    );
  },
  (a, b) => !a.block.inRange && !b.block.inRange && a.block.id === b.block.id && a.info === b.info,
);

/* ------------------------------------------------------------------ */
/* 修改卡片                                                              */
/* ------------------------------------------------------------------ */

function DiffRow({ sign, pv, tone }: { sign: '+' | '−'; pv: HunkPreview; tone: 'ins' | 'del' }) {
  const ctx = !pv.wholePara;
  return (
    <div className={cn('flex gap-2 rounded px-2 py-1', tone === 'ins' ? 'bg-pine-bg/45' : 'bg-seal-bg/50')}>
      <span aria-hidden="true" className={cn('select-none font-mono text-sm leading-6', tone === 'ins' ? 'text-pine-ink' : 'text-seal-ink')}>
        {sign}
      </span>
      <p className="line-clamp-4 min-w-0 flex-1 whitespace-pre-wrap text-[13px] leading-6 text-ink-2 [overflow-wrap:anywhere]">
        <span className="sr-only">{tone === 'ins' ? '改后：' : '原文：'}</span>
        {ctx && (pv.moreBefore ? '…' : '') + pv.before}
        <span className={cn('rounded-sm px-0.5 font-medium', tone === 'ins' ? 'bg-pine-bg text-pine-ink' : 'bg-seal-bg text-seal-ink')}>
          {tone === 'ins' ? pv.ins : pv.del}
        </span>
        {ctx && pv.after + (pv.moreAfter ? '…' : '')}
      </p>
    </div>
  );
}

interface CardProps {
  h: Hunk;
  pv: HunkPreview;
  index: number;
  status: Status;
  active: boolean;
  source: string;
  onSelect: () => void;
  onDecide: (st: Status) => void;
}

function ChangeCard({ h, pv, index, status, active, source, onSelect, onDecide }: CardProps) {
  const label = kindLabel(h, pv);
  return (
    <li
      data-card={h.id}
      className={cn(
        'scroll-my-3 rounded-lg border bg-white transition-shadow',
        active ? 'border-ink shadow-[0_0_0_1px_var(--color-ink)]' : 'border-line hover:border-line-2',
      )}
    >
      <button type="button" onClick={onSelect} aria-current={active} className="block w-full rounded-t-lg px-3 pb-2 pt-2.5 text-left">
        <span className="mb-2 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs">
          <span className="font-mono text-ink-3">#{index + 1}</span>
          <span className={cn('rounded px-1.5 py-0.5 font-medium', kindTone[h.kind])}>{label}</span>
          <span className="text-ink-3">第 {pv.unitNo} 段{pv.wholePara && h.kind === 'ins' ? (pv.tail ? '后' : '前') : ''}</span>
          <span className="max-w-full truncate rounded border border-line-2 px-1.5 py-0.5 text-ink-2" title={`来源：${source}`}>来源：{source}</span>
          {h.edge && <span className="rounded border border-line-2 px-1.5 py-0.5 text-ink-2">片段边缘</span>}
        </span>
        <span className={cn('block space-y-1', status !== 'pending' && 'opacity-60')}>
          {pv.del && <DiffRow sign="−" pv={pv} tone="del" />}
          {pv.ins && <DiffRow sign="+" pv={pv} tone="ins" />}
        </span>
        {h.edge && status === 'pending' && (
          <span className="mt-2 block text-xs leading-relaxed text-ink-3">
            这部分没有出现在对方发回的片段里——可能只是没被复制，而不是被删除。不确定就拒绝。
          </span>
        )}
      </button>
      <div className="flex items-center justify-end gap-2 px-3 pb-2.5">
        {status === 'pending' ? (
          <>
            <button type="button" className={cn(btn.reject, 'h-8')} onClick={() => onDecide('rejected')}>
              <IconX width={15} height={15} />
              拒绝
            </button>
            <button type="button" className={cn(btn.accept, 'h-8')} onClick={() => onDecide('accepted')}>
              <IconCheck width={15} height={15} />
              接受
            </button>
          </>
        ) : (
          <>
            <span className={cn('mr-auto inline-flex items-center gap-1 text-sm font-medium', status === 'accepted' ? 'text-pine-ink' : 'text-ink-2')}>
              {status === 'accepted' ? <IconCheck width={15} height={15} /> : <IconX width={15} height={15} />}
              {status === 'accepted' ? '已接受' : '已拒绝，保留原文'}
            </span>
            <button type="button" className={cn(btn.quiet, 'h-8')} onClick={() => onDecide('pending')}>
              <IconUndo width={15} height={15} />
              撤销
            </button>
          </>
        )}
      </div>
    </li>
  );
}

/* ------------------------------------------------------------------ */
/* 主界面                                                                */
/* ------------------------------------------------------------------ */

export default function Review({ doc, plan, onBack }: Props) {
  const session = plan.session;

  const [dec, setDec] = useState<{ map: Record<number, Status> }>({ map: EMPTY });
  const map = dec.map;
  const statusOf = useCallback((id: number): Status => map[id] ?? 'pending', [map]);

  const review = session.review;
  const previews = useMemo(() => review.map((h) => hunkPreview(session, h)), [session, review]);
  const blocks = useMemo(() => buildBlocks(session, statusOf), [session, statusOf]);

  const [activeRaw, setActiveRaw] = useState<number | null>(null);
  const [tick, setTick] = useState(0);
  const active = activeRaw !== null && review.some((h) => h.id === activeRaw) ? activeRaw : (review[0]?.id ?? null);
  const activeIdx = review.findIndex((h) => h.id === active);

  let nPending = 0;
  let nAcc = 0;
  let nRej = 0;
  for (const h of review) {
    const st = statusOf(h.id);
    if (st === 'pending') nPending++;
    else if (st === 'accepted') nAcc++;
    else nRej++;
  }
  const { plus, minus } = useMemo(() => {
    let plus = 0;
    let minus = 0;
    for (const pv of previews) {
      plus += pv.ins.replace(/¶/g, '').length;
      minus += pv.del.replace(/¶/g, '').length;
    }
    return { plus, minus };
  }, [previews]);

  /* ---- 选择与滚动 ---- */
  const docRef = useRef<HTMLElement>(null);
  const listRef = useRef<HTMLOListElement>(null);
  const scrollDoc = useRef(true);
  const firstScroll = useRef(true);
  const select = useCallback((id: number, fromDoc = false) => {
    scrollDoc.current = !fromDoc;
    setActiveRaw(id);
    setTick((t) => t + 1);
  }, []);
  const pickFromDoc = useCallback((id: number) => select(id, true), [select]);

  useEffect(() => {
    if (active === null) return;
    const smooth = !firstScroll.current && !window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    firstScroll.current = false;
    const behavior: ScrollBehavior = smooth ? 'smooth' : 'auto';
    if (scrollDoc.current)
      docRef.current?.querySelector(`[data-hunk="${active}"]`)?.scrollIntoView({ block: 'center', behavior });
    scrollDoc.current = true;
    listRef.current?.querySelector(`[data-card="${active}"]`)?.scrollIntoView({ block: 'nearest', behavior });
  }, [active, tick, session]);

  /* ---- 操作 ---- */
  const apply = (ids: number[], st: Status) => {
    const next = { ...map };
    for (const id of ids) next[id] = st;
    setDec({ map: next });
  };
  const decide = (id: number, st: Status) => {
    apply([id], st);
    if (st === 'pending') return select(id);
    const idx = review.findIndex((h) => h.id === id);
    for (let k = 1; k < review.length; k++) {
      const cand = review[(idx + k) % review.length];
      if (statusOf(cand.id) === 'pending') return select(cand.id);
    }
    select(id);
  };
  const move = (delta: number) => {
    if (!review.length) return;
    const i = (Math.max(activeIdx, 0) + delta + review.length) % review.length;
    select(review[i].id);
  };
  const pendingIds = () => review.filter((h) => statusOf(h.id) === 'pending').map((h) => h.id);

  const keys = useRef({ move, decide, active });
  keys.current = { move, decide, active };
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.metaKey || e.ctrlKey || e.altKey || e.defaultPrevented) return;
      const t = e.target as HTMLElement | null;
      if (t?.closest('input, textarea, select, dialog, [contenteditable]')) return;
      const { move, decide, active } = keys.current;
      const k = e.key.toLowerCase();
      if (k === 'j') move(1);
      else if (k === 'k') move(-1);
      else if (active !== null && k === 'a') decide(active, 'accepted');
      else if (active !== null && k === 'r') decide(active, 'rejected');
      else if (active !== null && k === 'u') decide(active, 'pending');
      else return;
      e.preventDefault();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  /* ---- 导出 / 复制 ---- */
  const [toast, setToast] = useState<string | null>(null);
  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 2800);
    return () => clearTimeout(t);
  }, [toast]);
  const dlg = useRef<HTMLDialogElement>(null);
  const [exporting, setExporting] = useState(false);

  const doExport = async () => {
    setExporting(true);
    try {
      const bytes = await exportDocx(doc, session, resolve(session, statusOf));
      const name = doc.name.replace(/\.docx$/i, '') + '-合并.docx';
      const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: DOCX_MIME }));
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
      setToast(`已导出「${name}」`);
    } catch {
      setToast('导出失败，请重试');
    } finally {
      setExporting(false);
    }
  };
  const onExport = () => {
    if (nPending > 0) dlg.current?.showModal();
    else void doExport();
  };
  const copyAll = async () => {
    try {
      await navigator.clipboard.writeText(finalParagraphs(session, resolve(session, statusOf)).join('\n'));
      setToast(nPending > 0 ? `已复制全文（${nPending} 处未处理的按原文）` : '已复制合并后的全文');
    } catch {
      setToast('复制失败：浏览器没有允许访问剪贴板');
    }
  };

  /* ---- 多片段范围只读汇总 ---- */
  const rangeText = plan.usable.map((f) => f.insertOnly ? `第${f.insertAfter}段后` : `第${f.located!.us + 1}${f.located!.ue - f.located!.us > 1 ? `–${f.located!.ue}` : ''}段`).join('、');

  const before = blocks.filter((b) => !b.inRange && b.id.startsWith('p') && Number(b.id.slice(1)) < session.firstPara);
  const inside = blocks.filter((b) => b.inRange);
  const after = blocks.filter((b) => !b.inRange && Number(b.id.slice(1)) > session.lastPara);
  const infoOf = (b: Block) => (b.para >= 0 ? doc.paras[b.para] : undefined);

  const activeHunk = activeIdx >= 0 ? review[activeIdx] : null;
  const activePv = activeIdx >= 0 ? previews[activeIdx] : null;
  const activeStatus = activeHunk ? statusOf(activeHunk.id) : 'pending';

  const summary = (
    <div>
      <div className="flex items-baseline justify-between gap-3">
        <h2 className="text-base font-semibold">{review.length ? `${review.length} 处修改` : '没有发现差异'}</h2>
        {review.length > 0 && (
          <p className="font-mono text-sm" aria-label={`共新增 ${plus} 字，删除 ${minus} 字`}>
            <span className="text-pine-ink">+{plus}</span> <span className="text-seal-ink">−{minus}</span>
          </p>
        )}
      </div>
      {review.length > 0 ? (
        <>
          <div className="mt-2.5 flex h-1.5 overflow-hidden rounded-full bg-desk-2" aria-hidden="true">
            <span className="bg-pine transition-[width]" style={{ width: `${(nAcc / review.length) * 100}%` }} />
            <span className="bg-ink-3 transition-[width]" style={{ width: `${(nRej / review.length) * 100}%` }} />
          </div>
          <p className="mt-2 text-sm text-ink-2">
            {nPending === 0 ? '全部处理完毕，可以导出了。' : `待处理 ${nPending}`} · 已接受 {nAcc} · 已拒绝 {nRej}
          </p>
          <div className="mt-3 flex flex-wrap gap-2">
            <button type="button" className={btn.accept} disabled={!nPending} onClick={() => apply(pendingIds(), 'accepted')}>
              全部接受
            </button>
            <button type="button" className={btn.reject} disabled={!nPending} onClick={() => apply(pendingIds(), 'rejected')}>
              全部拒绝
            </button>
            <button type="button" className={btn.quiet} disabled={nAcc + nRej === 0} onClick={() => setDec({ map: EMPTY })}>
              <IconUndo width={15} height={15} />
              重置
            </button>
          </div>
        </>
      ) : (
        <p className="mt-2 text-sm leading-relaxed text-ink-2">
          这些片段和原文{rangeText}一致（已忽略空白差异）。
        </p>
      )}
    </div>
  );

  const controls = (
    <div>
      <p className="text-sm font-medium">合并范围：{rangeText || '全篇'}</p>
      <p className="mt-1 text-xs text-ink-3">已按主文件顺序汇总 {plan.usable.length} 份片段；未处理修改按保留原文导出。</p>
      {plan.fragments.some((f) => f.error) && (
        <div role="alert" className="mt-3 rounded-md border border-seal/40 bg-seal-bg p-2.5 text-xs leading-relaxed text-seal-ink">
          {plan.fragments.filter((f) => f.error).map((f) => <p key={f.id} className="break-all"><b>{f.name}</b>：{f.error}（该片段未参与合并）</p>)}
        </div>
      )}
    </div>
  );

  return (
    <div className="lg:flex lg:h-dvh lg:flex-col">
      <header className="sticky top-0 z-20 flex h-14 shrink-0 items-center gap-1.5 border-b border-line bg-paper px-2 sm:gap-2 sm:px-4 lg:static">
        <button type="button" className={btn.quiet} onClick={onBack} aria-label="返回，重新选择文档">
          <IconLeft />
          <span className="hidden sm:inline">重新选择</span>
        </button>
        <span className="mx-1 hidden h-5 w-px bg-line sm:block" />
        <Seal size={24} />
        <h1 className="min-w-0 flex-1 truncate text-sm font-medium">{doc.name}</h1>
        <button type="button" className={btn.quiet} onClick={copyAll} aria-label="复制合并后的全文">
          <IconCopy />
          <span className="hidden sm:inline">复制全文</span>
        </button>
        <button type="button" className={cn(btn.primary, 'h-9 px-3')} onClick={onExport} disabled={exporting}>
          <IconDownload />
          导出<span className="hidden sm:inline">&nbsp;Word</span>
        </button>
      </header>

      <div className="lg:flex lg:min-h-0 lg:flex-1">
        <main ref={docRef} className="thin-scroll min-w-0 px-3 pb-48 pt-3 sm:px-6 sm:pt-5 lg:flex-1 lg:overflow-y-auto lg:pb-16 lg:pt-8">
          <div className="mx-auto mb-3 max-w-[800px] rounded-xl border border-line bg-paper p-4 lg:hidden">
            {summary}
            <details className="mt-3 border-t border-line pt-3">
              <summary className="text-sm font-medium text-ink-2">合并范围与选项 · {rangeText}</summary>
              <div className="mt-3">{controls}</div>
            </details>
          </div>

          <article className="mx-auto max-w-[800px] rounded-sm bg-paper px-5 py-8 font-serif shadow-[0_1px_2px_rgb(31_28_24/0.06),0_16px_36px_-18px_rgb(31_28_24/0.28)] sm:px-14 sm:py-12">
            {before.map((b) => (
              <BlockView key={b.id} block={b} info={infoOf(b)} active={active} onPick={pickFromDoc} />
            ))}
            <section aria-label={`合并范围：${rangeText}`} className="relative my-7 border-y border-dashed border-seal/55 pb-3 pt-6 [&>:nth-child(2)]:mt-0">
              <p className="absolute -top-2.5 left-0 bg-paper pr-2.5 font-sans text-xs font-medium text-seal-ink">
                合并范围 · {rangeText}
              </p>
              {inside.map((b) => (
                <BlockView key={b.id} block={b} info={infoOf(b)} active={active} onPick={pickFromDoc} />
              ))}
            </section>
            {after.map((b) => (
              <BlockView key={b.id} block={b} info={infoOf(b)} active={active} onPick={pickFromDoc} />
            ))}
          </article>
          <p className="mx-auto mt-4 max-w-[800px] px-2 text-center text-xs leading-relaxed text-ink-3">
            这里只预览文字。导出的 Word 会保留原文档的样式、图片和表格。
          </p>
        </main>

        <aside aria-label="修改列表" className="hidden w-[400px] shrink-0 flex-col border-l border-line bg-paper lg:flex">
          <div className="border-b border-line p-4">{summary}</div>
          <ol ref={listRef} className="thin-scroll min-h-0 flex-1 space-y-2 overflow-y-auto bg-desk/40 p-3">
            {review.map((h, i) => (
              <ChangeCard
                key={h.id}
                h={h}
                pv={previews[i]}
                index={i}
                status={statusOf(h.id)}
                active={h.id === active}
                source={plan.fragments.find((f) => f.id === plan.sources.get(h.id))?.name ?? '未归属片段'}
                onSelect={() => select(h.id)}
                onDecide={(st) => decide(h.id, st)}
              />
            ))}
          </ol>
          <div className="border-t border-line p-4">
            {controls}
            <p className="mt-3 flex flex-wrap gap-x-3 gap-y-1 text-xs text-ink-3">
              {[
                ['J / K', '下一处 / 上一处'],
                ['A', '接受'],
                ['R', '拒绝'],
                ['U', '撤销'],
              ].map(([k, d]) => (
                <span key={k}>
                  <kbd className="rounded border border-line-2 bg-white px-1 font-mono text-[11px] text-ink-2">{k}</kbd> {d}
                </span>
              ))}
            </p>
          </div>
        </aside>
      </div>

      {/* 手机端：底部操作条 */}
      <div className="fixed inset-x-0 bottom-0 z-20 border-t border-line bg-paper px-3 pb-[max(env(safe-area-inset-bottom),0.75rem)] pt-2.5 shadow-[0_-8px_24px_-12px_rgb(31_28_24/0.25)] lg:hidden">
        {activeHunk && activePv ? (
          <>
            <p className="mb-2 flex items-center gap-2 text-[13px] leading-6">
              <span className={cn('shrink-0 rounded px-1.5 text-xs font-medium leading-5', kindTone[activeHunk.kind])}>
                {kindLabel(activeHunk, activePv)}
              </span>
              <span className="min-w-0 flex-1 truncate">
                {activePv.del && <del className="rounded-sm bg-seal-bg px-0.5 text-seal-ink">{activePv.del}</del>}
                {activePv.del && activePv.ins && ' '}
                {activePv.ins && <ins className="rounded-sm bg-pine-bg px-0.5 text-pine-ink">{activePv.ins}</ins>}
              </span>
            </p>
            <div className="flex items-center gap-2">
              <button type="button" className={cn(btn.icon, 'h-11 w-11')} aria-label="上一处修改" onClick={() => move(-1)}>
                <IconUp />
              </button>
              <button type="button" className={cn(btn.icon, 'h-11 w-11')} aria-label="下一处修改" onClick={() => move(1)}>
                <IconDown />
              </button>
              <span className="px-1 font-mono text-sm text-ink-2" aria-label={`第 ${activeIdx + 1} 处，共 ${review.length} 处`}>
                {activeIdx + 1}/{review.length}
              </span>
              <span className="flex-1" />
              {activeStatus === 'pending' ? (
                <>
                  <button type="button" className={cn(btn.reject, 'h-11 px-4')} onClick={() => decide(activeHunk.id, 'rejected')}>
                    拒绝
                  </button>
                  <button type="button" className={cn(btn.accept, 'h-11 px-5')} onClick={() => decide(activeHunk.id, 'accepted')}>
                    接受
                  </button>
                </>
              ) : (
                <>
                  <span className={cn('text-sm font-medium', activeStatus === 'accepted' ? 'text-pine-ink' : 'text-ink-2')}>
                    {activeStatus === 'accepted' ? '已接受' : '已拒绝'}
                  </span>
                  <button type="button" className={cn(btn.secondary, 'h-11')} onClick={() => decide(activeHunk.id, 'pending')}>
                    <IconUndo width={16} height={16} />
                    撤销
                  </button>
                </>
              )}
            </div>
          </>
        ) : (
          <p className="py-2 text-center text-sm text-ink-2">没有需要处理的修改</p>
        )}
      </div>

      <dialog
        ref={dlg}
        aria-labelledby="export-title"
        className="m-auto w-[min(92vw,26rem)] rounded-xl border border-line bg-paper p-6 text-ink shadow-2xl"
      >
        <h2 id="export-title" className="text-lg font-semibold">
          还有 {nPending} 处修改没有处理
        </h2>
        <p className="mt-2 text-sm leading-relaxed text-ink-2">导出时，这些地方会保留原文，相当于拒绝。</p>
        <div className="mt-6 flex flex-wrap justify-end gap-2">
          <button type="button" className={btn.secondary} onClick={() => dlg.current?.close()}>
            继续审阅
          </button>
          <button
            type="button"
            className={btn.primary}
            onClick={() => {
              dlg.current?.close();
              void doExport();
            }}
          >
            仍然导出
          </button>
        </div>
      </dialog>

      <div role="status" aria-live="polite" className="pointer-events-none fixed inset-x-0 bottom-36 z-30 flex justify-center px-4 lg:bottom-8">
        {toast && <span className="rounded-full bg-ink px-4 py-2 text-center text-sm text-paper shadow-lg">{toast}</span>}
      </div>
    </div>
  );
}
