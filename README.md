# 合稿 · DocWeave

> 一份主 Word，若干份别人改过的碎片，一次并回去。

主文件 + 多个改稿片段 → 自动在原文里定位 → 汇总成一份候选稿 → 逐处接受 / 拒绝 → 导出**保留原格式**的 `.docx`。

纯前端，所有处理都在浏览器内存里完成，文档不上传服务器。

![license](https://img.shields.io/badge/license-MIT-b3321f)
![ci](https://github.com/wangshangdian/docweave/actions/workflows/ci.yml/badge.svg)
![runtime](https://img.shields.io/badge/runtime-browser%20only-1f6f5c)
![build](https://img.shields.io/badge/build-single%20file-4a4a4a)

<p align="center">
  <img src="docs/review.png" width="640" alt="审阅界面：正文里红绿标出改动，右下逐处接受或拒绝">
</p>

---

## 它解决什么问题

一份正式文档（方案、报告、标书）发出去分头修改，收回来是一堆「只改了自己那一段」的碎片。Word 自带的比较功能一次只能比一份：三个人改，就要比三次，再手工把结果叠起来；而且比完只有一份带修订的文档，谁改的、改到哪一段，全得自己认。

合稿把这件事压成一次操作：

1. 主文件和所有碎片一起拖进来；
2. 它在原文里给每一片找到位置，按原文顺序拼成完整候选稿；
3. 全篇只做一次差异，逐条列出改动并标注来源文件；
4. 人逐处签字，按当前决定写回原 docx。

## 特性

- **一次汇总多份片段**：多选、拖放或粘贴，每处修改都标注来源文件名。
- **逐处审阅**：接受 / 拒绝 / 撤销，支持全部接受、全部拒绝、重置，快捷键 `J / K / A / R / U`。
- **格式不重建**：导出是在原 `word/document.xml` 上打补丁，只改写变化的文字节点。字体、颜色、标题样式、表格、图片、页眉页脚、超链接、书签都留在原处。
- **冲突可见**：两片改到同一段时保留高置信度的一处，另一处显式报冲突；定位失败、无锚点新增都给出具体原因，不静默覆盖。
- **不当删字凶手**：某一片没复制的正文不会被判成删除，这是候选稿拼接顺序带来的效果。
- **危险输入直接拒绝**：含未接受修订（`w:ins` / `w:del` / 格式修订 / 移动）的文件会被拦下，提示先去 Word 里接受全部修订。

## 快速开始

### 直接用（不需要 Node）

双击 `dist/index.html`，用 Edge / Chrome 打开。已构建成单个 HTML，离线可用。

### 开发

```bash
git clone https://github.com/wangshangdian/docweave.git
cd docweave
npm install
npm run dev      # 默认 http://localhost:5173
npm run build    # 类型检查 + 打包成 dist/index.html
npm test         # 文本合并 + DOCX 导出回归测试
```

## 使用

<p align="center">
  <img src="docs/setup.png" width="560" alt="输入页：一份主文件加多份改稿片段">
</p>

1. 选主文件：拖入完整原文 `.docx`，或切换成「粘贴文字」。
2. 把改稿拖进片段区，或点「选择一个或多个 .docx」，也可以直接粘贴。
3. 点「一次比对全部片段」。
4. 左侧看正文痕迹，右侧按来源逐条接受 / 拒绝；未处理的修改导出时按保留原文处理，会二次确认。
5. 点「导出 Word」，得到 `<原名>-合并.docx`。

## 工作原理

```mermaid
flowchart LR
  A["主文件 docx"] --> B["逐片定位"]
  F["多个片段"] --> B
  B --> C["按原文顺序拼候选稿"]
  C --> D["全篇差异"]
  D --> E["逐处接受 / 拒绝"]
  E --> G["原 document.xml 打补丁"]
  G --> H["导出 docx"]
```

三段式流水线，每一段都刻意选了低风险做法：

**1. 逐片定位。** 把原文和片段都切成词元（中文按字、英文按词、数字整体），用 3-gram 指纹做匹配，再用「最大子段和」找命中密集的连续段落区间——命中加正分、无关段落扣分，天然会切掉两头的噪声。区间重叠时按置信度认领，输的那片不参与合并。整片都命不中时退化到短片段兜底：按单字集合覆盖率和命中密度打分，要求 0.65 以上才算定位，宁可报失败也不硬塞。

**2. 拼候选稿。** 按原文段落顺序把每片内容放回它的位置，片段之外的原样搬运；没有锚点但前后都有锚点的新增片段，按添加顺序插在两个锚点之间。这一步是关键：**候选稿永远是「完整文档」的形状**，所以后面对全篇做一次 diff 时，片段里没复制的段落仍然是「相同」，不会变成成片的删除。

**3. 只比一次、只写一处。** 全篇 diff 走「段落级对齐（相同 → 相似 → 拆分/合并 → 顺序配对）+ 组内词元级 diff」，得到统一编号的修改块。导出时不再生成文档，而是打开原 docx，克隆被改动段落的原始 XML，只替换其中的 `w:t` 文本节点：

- 替换进来的新文字沿用**被替换文字所在 run** 的 `rPr`，字体字号颜色跟着原位置走；
- 新增段落克隆相邻段落的 `pPr`，标题后面跟着的仍是正文格式；
- 图片、书签、域代码等不占字符位置的节点，按所属片段范围决定去留；
- 整段删除时若段落里含 `sectPr`，或它是表格单元格里唯一的段落，则保留段落壳子只清内容，避免破坏分节和表格结构。

### 为什么不直接做多区间 OOXML 写回

多区间写回是"正确"做法，但要把多个片段的区间映射到同一个 XML 树上、处理跨 run 的边界、处理表格与分节，边界条件极多，一旦算错就是静默丢内容。第一版选了「全篇候选稿 + 差异 + 单点补丁」这条链：慢一点、要多一次 diff，但每一步都能被人看见和复核，出错也只会是"这处没识别"而不是"这段没了"。

**这是有意的取舍，不是没做完。** 代价写在下面的边界里。更细的推导、踩过的坑和每个阈值的来历见 [docs/design-notes.md](docs/design-notes.md)。

## 格式保真怎么验证

`tests/docx.test.ts` 用 `.tmp/fixtures/format.docx` 走完整导出链路，然后断言：

- 被修改文字所在的 run 仍是斜体；
- 未改标题的段落样式 `Heading1` 与字体颜色 `FF0000` 保留；
- `[Content_Types].xml`、`_rels/.rels`、`word/document.xml` 均在；
- 附加部件 `word/media/logo.txt` 原样保留；
- 导出内容不含 `w:ins` / `w:del`。

```bash
python -I tests/make-fixtures.py   # 生成 .tmp/fixtures/*.docx
npm test
```

## 能力边界

诚实列出，用之前请对照：

- **导出的是干净稿，不是 Word 原生修订稿**。界面里的红绿痕迹只用于审阅，不会写进 `w:ins` / `w:del`。
- 定位是启发式的。重复标题、模板句、过短片段都可能误定位，**必须人工核对合并范围和来源**。
- 重叠片段只按置信度自动取舍，目前没有让用户手工改派区间的 UI。
- 无可靠前后锚点的纯新增片段会被拒绝，这是有意的保守处理。
- 不读批注；不更新目录、域、交叉引用，导出的目录可能要在 Word 里手动更新（F9）。
- 含未接受修订的文件直接拒绝，没有自动「接受全部修订」功能。
- 不支持旧版 `.doc`，请先另存为 `.docx`。
- 自动化测试覆盖文本模型与 OOXML 导出，**不覆盖真实浏览器拖放**；也没有在真实 10MB 级长报告上做过性能验证。

## 项目结构

```
src/
  lib/compare.ts   分词、定位、段落对齐、词元 diff、按审阅结果重建
  lib/multi.ts     多片段规划：认领区间、冲突检测、新增归位、来源归属
  lib/docx.ts      docx 读取、修订检测、纯文本建包、导出补丁
  components/      输入页与审阅页
tests/
  multi.test.ts    多片汇总、接受/拒绝还原、冲突、新增归位、空片段
  docx.test.ts     导出后的文字、run 格式、段落样式、包部件
  make-fixtures.py 生成回归用 docx 样本
```

## 路线图

- [ ] 用真实长报告跑定位与导出的回归语料
- [ ] 冲突片段的手工改派
- [ ] 批注读取与保留
- [ ] 目录 / 域更新
- [ ] 可选导出 Word 原生修订（`w:ins` / `w:del`）

## 许可

[MIT](LICENSE)

---

<sub>英文简版：DocWeave merges a master Word document with several separately edited fragments in the browser. It locates each fragment in the original, builds a full candidate draft, diffs once, lets you accept or reject each change, and patches the original `document.xml` so styles, tables, images and headers survive. Everything stays local.</sub>
