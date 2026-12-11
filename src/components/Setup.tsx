import { useId, useRef, useState, type Dispatch, type DragEvent, type ReactNode, type SetStateAction } from 'react';
import { splitFragment } from '../lib/compare';
import { docToPlainText, loadDocx, type DocModel } from '../lib/docx';
import type { FragmentInput } from '../lib/multi';
import { cn } from '../utils/cn';
import { IconDoc, IconRight, IconUpload, IconX, Seal, btn } from './ui';

export interface SetupProps {
  origMode: 'file' | 'text';
  setOrigMode: (m: 'file' | 'text') => void;
  doc: DocModel | null;
  setDoc: (d: DocModel | null) => void;
  origText: string;
  setOrigText: (s: string) => void;
  fragments: FragmentInput[];
  setFragments: Dispatch<SetStateAction<FragmentInput[]>>;
  error: string | null;
  busy: boolean;
  onStart: () => void;
  onSample: () => void;
}

const countChars = (s: string) => s.replace(/\s/g, '').length;

async function readDocx(file: File): Promise<DocModel> {
  if (!/\.docx$/i.test(file.name)) {
    throw new Error(/\.doc$/i.test(file.name) ? '这是旧版 .doc 文件。请先在 Word 里「另存为」.docx 再放进来。' : '只支持 .docx 文件。');
  }
  return loadDocx(await file.arrayBuffer(), file.name);
}

function Card({ step, title, hint, children }: { step: string; title: string; hint: string; children: ReactNode }) {
  return (
    <section className="flex min-w-0 flex-col rounded-xl border border-line bg-paper p-5 sm:p-6">
      <div className="mb-4 flex flex-wrap items-baseline gap-x-3 gap-y-1">
        <span className="font-mono text-sm text-seal">{step}</span>
        <h2 className="text-lg font-semibold">{title}</h2>
        <p className="min-w-0 text-sm text-ink-3">{hint}</p>
      </div>
      {children}
    </section>
  );
}

const fieldCls = 'block w-full resize-y rounded-lg border border-line-2 bg-white px-3.5 py-3 font-serif text-[15px] leading-7 text-ink placeholder:font-sans placeholder:text-ink-3 focus:border-ink focus:outline-none focus:ring-2 focus:ring-ink/15';

export default function Setup(p: SetupProps) {
  const [fileError, setFileError] = useState<string | null>(null);
  const [fragError, setFragError] = useState<string | null>(null);
  const [dragging, setDragging] = useState(false);
  const [reading, setReading] = useState(false);
  const fileId = useId();
  const origId = useId();
  const fragId = useId();
  const fragFile = useRef<HTMLInputElement>(null);
  const readingRef = useRef(false);
  const nextId = useRef(Math.max(0, ...p.fragments.map((f) => f.id)) + 1);

  const takeOriginal = async (file: File | undefined) => {
    if (!file) return;
    setFileError(null);
    try { p.setDoc(await readDocx(file)); }
    catch (e) { setFileError(e instanceof Error ? e.message : '文件读取失败。'); }
  };
  const takeFragments = async (files: File[] | FileList) => {
    const list = Array.from(files);
    if (!list.length || readingRef.current) return;
    readingRef.current = true;
    setFragError(null);
    setReading(true);
    const added: FragmentInput[] = [];
    const errors: string[] = [];
    try {
      for (const file of list) {
        try {
          const text = docToPlainText(await readDocx(file));
          if (!text.trim()) throw new Error('文档里没有可比对的文字。');
          added.push({ id: nextId.current++, name: file.name, text });
        } catch (e) { errors.push(`${file.name}：${e instanceof Error ? e.message : '读取失败'}`); }
      }
      p.setFragments((prev) => [...prev, ...added]);
      setFragError(errors.join('\n'));
    } finally {
      readingRef.current = false;
      setReading(false);
    }
  };
  const onOriginalDrop = async (e: DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const files = e.dataTransfer.files;
    if (!files.length) return;
    await takeOriginal(files[0]);
    if (files.length > 1) await takeFragments(Array.from(files).slice(1));
  };
  const onFragmentDrop = async (e: DragEvent) => {
    e.preventDefault();
    setDragging(false);
    await takeFragments(e.dataTransfer.files);
  };
  const pasteText = p.fragments.find((f) => f.name === '粘贴的文字')?.text ?? '';
  const setPasteText = (text: string) => {
    p.setFragments((prev) => {
      const existing = prev.find((f) => f.name === '粘贴的文字');
      const rest = prev.filter((f) => f.name !== '粘贴的文字');
      return text.trim() ? [...rest, { id: existing?.id ?? nextId.current++, name: '粘贴的文字', text }] : rest;
    });
  };

  const hasOriginal = p.origMode === 'file' ? !!p.doc : p.origText.trim() !== '';
  const hasFragment = p.fragments.length > 0;
  const missing = !hasOriginal ? '先放入原文档' : !hasFragment ? '再添加改过的片段' : null;
  const docParas = p.doc ? p.doc.paras.filter((x) => x.text.trim() !== '').length : 0;
  const totalChars = p.fragments.reduce((n, f) => n + countChars(f.text), 0);

  return (
    <div className="min-h-dvh">
      <header className="mx-auto flex max-w-5xl items-center gap-3 px-5 pt-6 sm:px-8">
        <Seal /><span className="font-serif text-xl font-bold tracking-wide">合稿</span>
        <span className="hidden text-sm text-ink-3 sm:inline">多片段合并与修订审阅</span>
      </header>
      <main className="mx-auto max-w-5xl px-5 pb-20 sm:px-8">
        <div className="max-w-2xl pb-8 pt-10 sm:pb-10 sm:pt-14">
          <h1 className="text-balance font-serif text-[32px] font-bold leading-[1.25] tracking-tight sm:text-[44px]">多处改过的稿子，<br className="hidden sm:block" />一次并回原文档。</h1>
          <p className="mt-4 text-pretty text-base leading-relaxed text-ink-2 sm:text-lg">放入一份主文件，再把多人、多段改完的内容一起拖进来。自动定位、汇总比对，逐处接受或拒绝，最后导出保留原格式的 Word。</p>
        </div>

        <div className="grid gap-5 md:grid-cols-2">
          <Card step="01" title="主文件" hint="完整的那一份">
            <div className="mb-3 inline-flex self-start rounded-lg bg-desk p-1 text-sm" role="group" aria-label="主文件的提供方式">
              {([['file', 'Word 文件'], ['text', '粘贴文字']] as const).map(([mode, label]) => (
                <button key={mode} type="button" aria-pressed={p.origMode === mode} onClick={() => p.setOrigMode(mode)} className={cn('h-8 rounded-md px-3 font-medium transition-colors', p.origMode === mode ? 'bg-paper text-ink shadow-sm' : 'text-ink-3 hover:text-ink')}>{label}</button>
              ))}
            </div>
            {p.origMode === 'file' ? (
              <>
                <input id={fileId} type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" className="peer sr-only" onChange={(e) => { void takeOriginal(e.target.files?.[0]); e.target.value = ''; }} />
                <div
                  onDragOver={(e) => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={(e) => void onOriginalDrop(e)}
                  className={cn('flex min-h-44 flex-1 flex-col justify-center rounded-lg border-2 px-4 py-6 transition-colors peer-focus-visible:outline-2 peer-focus-visible:outline-offset-2 peer-focus-visible:outline-ink', dragging ? 'border-ink bg-desk' : 'border-dashed border-line-2 bg-white')}
                >
                  {p.doc ? (
                    <div className="flex items-start gap-3">
                      <span className="grid h-10 w-10 shrink-0 place-items-center rounded-md bg-desk text-ink-2"><IconDoc width={20} height={20} /></span>
                      <div className="min-w-0 flex-1"><p className="break-all font-medium leading-snug">{p.doc.name}</p><p className="mt-1 text-sm text-ink-3">共 {docParas} 段 · {p.doc.chars.toLocaleString('zh-CN')} 字</p></div>
                      <label htmlFor={fileId} className={cn(btn.quiet, 'shrink-0')}>更换</label>
                    </div>
                  ) : (
                    <label htmlFor={fileId} className="flex cursor-pointer flex-col items-center gap-2 text-center">
                      <span className="grid h-11 w-11 place-items-center rounded-full bg-desk text-ink-2"><IconUpload width={20} height={20} /></span>
                      <span className="font-medium">把主 .docx 拖到这里，或点击选择</span>
                      <span className="text-sm text-ink-3">未接受修订的文件会先提示处理，不会静默丢字</span>
                    </label>
                  )}
                </div>
                {fileError && <p role="alert" className="mt-3 whitespace-pre-wrap text-sm text-seal-ink">{fileError}</p>}
              </>
            ) : (
              <>
                <label htmlFor={origId} className="sr-only">主文件全文</label>
                <textarea id={origId} value={p.origText} onChange={(e) => p.setOrigText(e.target.value)} placeholder="把完整的原文粘贴到这里…" className={cn(fieldCls, 'min-h-44')} />
                <p className="mt-2 text-sm text-ink-3">粘贴的文字不带格式，导出的 Word 会是纯文本排版。想保留样式请用 Word 文件。</p>
              </>
            )}
          </Card>

          <Card step="02" title="改过的片段" hint="可一次加入多份">
            <label htmlFor={fragId} className="sr-only">粘贴修改后的片段</label>
            <textarea id={fragId} value={pasteText} onChange={(e) => setPasteText(e.target.value)} placeholder={'粘贴一段或多段改后的文字。\n各片段会自动在原文里找位置。'} className={cn(fieldCls, 'min-h-32')} />
            <input ref={fragFile} type="file" accept=".docx" multiple className="sr-only" tabIndex={-1} aria-hidden="true" onChange={(e) => { if (e.target.files) void takeFragments(e.target.files); e.target.value = ''; }} />
            <div
              onDragOver={(e) => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={(e) => void onFragmentDrop(e)}
              className={cn('mt-3 flex min-h-24 flex-col items-center justify-center gap-1 rounded-lg border-2 border-dashed px-3 py-4 text-center transition-colors', dragging ? 'border-ink bg-desk' : 'border-line-2 bg-white')}
            >
              <IconUpload width={18} height={18} />
              <p className="text-sm font-medium">把多份改稿拖到这里</p>
              <button type="button" disabled={reading} className={cn(btn.quiet, 'h-8')} onClick={() => fragFile.current?.click()}><IconDoc width={15} height={15} />{reading ? '正在读取…' : '选择一个或多个 .docx'}</button>
            </div>
            {p.fragments.length > 0 && (
              <ul className="mt-3 max-h-44 space-y-1.5 overflow-y-auto" aria-label="已添加的修改片段">
                {p.fragments.map((f) => (
                  <li key={f.id} className="flex items-center gap-2 rounded-md border border-line bg-white px-2.5 py-1.5 text-sm">
                    <IconDoc width={14} height={14} />
                    <span className="min-w-0 flex-1 truncate" title={f.name}>{f.name}</span>
                    <span className="shrink-0 text-xs text-ink-3">{splitFragment(f.text).length} 段</span>
                    <button type="button" className={cn(btn.icon, 'h-7 w-7 border-0')} aria-label={`移除 ${f.name}`} onClick={() => p.setFragments((prev) => prev.filter((x) => x.id !== f.id))}><IconX width={14} height={14} /></button>
                  </li>
                ))}
              </ul>
            )}
            <p className="mt-2 text-sm text-ink-3">{p.fragments.length ? `共 ${p.fragments.length} 份片段 · ${totalChars.toLocaleString('zh-CN')} 字` : '支持直接修改稿；含未接受修订的文件需先在 Word 中处理。'}</p>
            {fragError && <p role="alert" className="mt-1 whitespace-pre-wrap text-sm text-seal-ink">{fragError}</p>}
          </Card>
        </div>

        {p.error && <div role="alert" className="mt-5 rounded-lg border border-seal/40 bg-seal-bg px-4 py-3 text-sm leading-relaxed text-seal-ink">{p.error}</div>}
        <div className="mt-6 flex flex-wrap items-center gap-x-4 gap-y-3">
          <button type="button" className={cn(btn.primary, 'h-12 px-6 text-base')} disabled={!!missing || p.busy || reading} onClick={p.onStart}>{p.busy ? '正在比对…' : reading ? '正在读取文件…' : '一次比对全部片段'}{!p.busy && <IconRight />}</button>
          <button type="button" className={cn(btn.secondary, 'h-12 px-5 text-base')} disabled={p.busy} onClick={p.onSample}>用示例试一试</button>
          {missing && <p className="text-sm text-ink-3">{missing}</p>}
        </div>
        <p className="mt-4 text-sm text-ink-3">所有处理都在你的浏览器里完成，文档不会上传到任何服务器。</p>
        <dl className="mt-14 grid gap-x-8 gap-y-6 border-t border-line-2 pt-8 sm:grid-cols-3">
          {[['多片汇总', '多人、多段改稿一次拖入，自动按原文顺序汇总，不把未复制的部分误判为删除。'], ['冲突可见', '定位失败或两处修改落在同一段时明确提示，不静默覆盖。'], ['格式不丢', '只改写主文档中有变化的文字，样式、图片、表格和页眉页脚保留。']].map(([t, d]) => <div key={t}><dt className="font-serif text-lg font-bold">{t}</dt><dd className="mt-1.5 text-sm leading-relaxed text-ink-2">{d}</dd></div>)}
        </dl>
      </main>
    </div>
  );
}
