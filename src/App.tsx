import { useState, type Dispatch, type SetStateAction } from 'react';
import Review from './components/Review';
import Setup from './components/Setup';
import type { FragmentInput, MergePlan } from './lib/multi';
import { planMerge } from './lib/multi';
import { buildDocx, loadDocx, type DocModel } from './lib/docx';
import { SAMPLE_FRAGMENT, SAMPLE_NAME, SAMPLE_ORIGINAL } from './lib/sample';

interface Job {
  key: number;
  doc: DocModel;
  plan: MergePlan;
}

export default function App() {
  const [origMode, setOrigMode] = useState<'file' | 'text'>('file');
  const [doc, setDoc] = useState<DocModel | null>(null);
  const [origText, setOrigText] = useState('');
  const [fragments, setFragments] = useState<FragmentInput[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [job, setJob] = useState<Job | null>(null);

  const run = async (getDoc: () => Promise<DocModel>, frags: FragmentInput[]) => {
    setError(null);
    setBusy(true);
    try {
      const model = await getDoc();
      if (!model.paras.length) throw new Error('原文里没有找到文字内容。');
      if (!frags.some((f) => f.text.trim())) throw new Error('请至少添加一份改过的片段。');
      const plan = planMerge(model.paras, frags, true);
      if (!plan.usable.length) throw new Error(plan.fragments[0]?.error ?? '没有可合并的片段。');
      setJob({ key: Date.now(), doc: model, plan });
      window.scrollTo(0, 0);
    } catch (e) {
      setError(e instanceof Error ? e.message : '比对失败，请重试。');
    } finally {
      setBusy(false);
    }
  };

  const start = () => run(async () => {
    if (origMode === 'file' && doc) return doc;
    const lines = origText.replace(/\r\n?/g, '\n').split('\n');
    return loadDocx(await buildDocx(lines.map((text) => ({ text }))), '粘贴的文档.docx');
  }, fragments);

  const sample = () => {
    const parts = SAMPLE_FRAGMENT.split('\n');
    const frags = [
      { id: 1, name: '预算与活动室修改.docx', text: parts[0] },
      { id: 2, name: '儿童阅读区修改.docx', text: parts[1] },
      { id: 3, name: '新增自助借还区.docx', text: parts[2] },
      { id: 4, name: '开放时间修改.docx', text: parts[3] },
    ];
    setFragments(frags);
    return run(async () => {
      const model = await loadDocx(await buildDocx(SAMPLE_ORIGINAL), SAMPLE_NAME);
      setDoc(model);
      setOrigMode('file');
      return model;
    }, frags);
  };

  if (job) return <Review key={job.key} doc={job.doc} plan={job.plan} onBack={() => { setJob(null); window.scrollTo(0, 0); }} />;

  const clearing = <T,>(set: Dispatch<SetStateAction<T>>) => (v: T | SetStateAction<T>) => { setError(null); set(v); };
  return <Setup origMode={origMode} setOrigMode={clearing(setOrigMode)} doc={doc} setDoc={clearing(setDoc)} origText={origText} setOrigText={clearing(setOrigText)} fragments={fragments} setFragments={clearing(setFragments)} error={error} busy={busy} onStart={start} onSample={sample} />;
}
