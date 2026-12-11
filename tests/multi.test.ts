import assert from 'node:assert/strict';
import { planMerge } from '../src/lib/multi';
import { finalParagraphs, locate, prepare, resolve, type SrcPara, type Status } from '../src/lib/compare';

const paras: SrcPara[] = [
  { text: '第一章 总则\r', cellEnd: false, hasObject: false },
  { text: '项目预算为100万元。\r', cellEnd: false, hasObject: false },
  { text: '项目周期为六个月。\r', cellEnd: false, hasObject: false },
  { text: '第二章 实施\r', cellEnd: false, hasObject: false },
  { text: '先验收再上线。\r', cellEnd: false, hasObject: false },
  { text: '末尾保持不变。\r', cellEnd: false, hasObject: false },
];
const fragments = [
  { id: 1, name: '预算.docx', text: '项目预算为120万元。' },
  { id: 2, name: '周期.docx', text: '项目周期为八个月。' },
  { id: 3, name: '实施.docx', text: '先试运行再验收上线。' },
];
const plan = planMerge(paras, fragments, true);
assert.equal(plan.usable.length, 3, '三个独立片段都应定位成功');
assert.equal(plan.fragments.some((f) => f.error), false);
assert.ok(plan.candidate.includes('项目预算为120万元。'));
assert.ok(plan.candidate.includes('项目预算为120万元。\n项目周期为八个月。'), '不同片段的输出段落不能粘连');
assert.ok(plan.candidate.includes('项目周期为八个月。'));
assert.ok(plan.candidate.includes('先试运行再验收上线。'));
assert.ok(plan.candidate.includes('末尾保持不变。'), '片段之外的原文必须保留');

const all = (st: Status): Record<number, Status> => Object.fromEntries(plan.session.review.map((h) => [h.id, st]));
const accepted = finalParagraphs(plan.session, resolve(plan.session, () => 'accepted')).join('').replace(/\r/g, '');
const rejected = finalParagraphs(plan.session, resolve(plan.session, () => 'rejected')).join('').replace(/\r/g, '');
assert.ok(accepted.includes('120万元') && accepted.includes('八个月') && accepted.includes('试运行'), '接受全部应应用三处修改');
assert.equal(accepted.includes('100万元'), false);
assert.equal(rejected, paras.map((p) => p.text.replace(/\r/g, '')).join(''), '拒绝全部必须还原原文');
assert.ok(plan.sources.size >= 3, '修改应能归属到来源片段');

const overlap = planMerge(paras, [fragments[0], { id: 9, name: '同段另一版.docx', text: '项目预算改为130万元。' }], true);
assert.equal(overlap.usable.length, 1, '同段重叠只能采用一处');
assert.equal(overlap.fragments.some((f) => f.conflict), true, '重叠必须显式报告');

const missing = planMerge(paras, [{ id: 10, name: '无关.docx', text: '火星移民基地的施工方案完全不同。' }], true);
assert.equal(missing.usable.length, 0);
assert.ok(missing.fragments[0].error);

const withInsert = planMerge(paras, [fragments[0], { id: 11, name: '新增说明.docx', text: '这里是一段全新的说明。' }, fragments[1]], true);
assert.equal(withInsert.usable.length, 3, '有前后锚点的新增片段应能归位');
assert.equal(withInsert.fragments[1].insertOnly, true);
assert.ok(withInsert.candidate.indexOf('这里是一段全新的说明。') > withInsert.candidate.indexOf('项目预算为120万元。'));
assert.ok(withInsert.candidate.indexOf('这里是一段全新的说明。') < withInsert.candidate.indexOf('项目周期为八个月。'));
assert.ok(withInsert.candidate.includes('项目预算为120万元。'), '新增片段不能覆盖锚点原文');
assert.equal(withInsert.candidate.includes('项目预算为100万元。'), false);

const multiAnchor = planMerge(paras, [
  { id: 20, name: '两段修改.docx', text: '项目预算为120万元。\n项目周期为八个月。' },
  { id: 21, name: '新增说明.docx', text: '这是两段修改之后的新增说明。' },
  fragments[2],
], true);
assert.equal(multiAnchor.usable.length, 3, '多段锚点后的新增片段也应参与合并');
assert.equal(multiAnchor.fragments[1].insertOnly, true);
assert.equal(multiAnchor.fragments[1].insertAfter, 3, '新增段落应位于两段修改范围之后');
assert.ok(multiAnchor.candidate.indexOf('这是两段修改之后的新增说明。') > multiAnchor.candidate.indexOf('项目周期为八个月。'));
assert.ok(multiAnchor.candidate.indexOf('这是两段修改之后的新增说明。') < multiAnchor.candidate.indexOf('先试运行再验收上线。'));

const orderedInserts = planMerge(paras, [
  fragments[0],
  { id: 30, name: '新增一.docx', text: '新增第一段。' },
  { id: 31, name: '新增二.docx', text: '新增第二段。' },
  fragments[1],
], true);
assert.ok(orderedInserts.candidate.indexOf('新增第一段。') < orderedInserts.candidate.indexOf('新增第二段。'), '同一锚点的多个新增片段必须保持添加顺序');

const empty = planMerge(paras, [{ id: 40, name: '空白.docx', text: '   \n  ' }], true);
assert.equal(empty.usable.length, 0, '空白片段不能参与合并');
assert.ok(empty.fragments[0].error);

const repeated = locate(prepare([{ text: '的的得得。', cellEnd: false, hasObject: false }], '的的', true));
assert.ok(repeated && repeated.confidence <= 1, '短片段置信度不能因重复单字而超过 1');

console.log('multi tests passed: independent merge, accept/reject, overlap, missing fragment, ordered insertion, multi-paragraph anchor, empty and short fragments');
