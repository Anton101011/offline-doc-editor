# 离线文档编辑器：Word 支持 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 把现有单文件 PDF 编辑器拆成可维护的仓库，加入 .docx 打开/标注/存回 Word/转 PDF、日期工具，修现有 bug，公开发布到 GitHub。

**Architecture:** `src/` 放页面、样式、`app.js`（现有逻辑）和新增的 `docx.js`；`vendor/` 放第三方库；`build.py` 把它们内联成 `dist/文档编辑器.html`。页面对象增加 `kind`（`'pdf'` 或 `'html'`），标注模型（`items`，pt 坐标）对两种页通用；只有"显示"和"保存"按类型分开。

**Tech Stack:** 纯浏览器 JS（无打包器）、pdf.js 3.x 和 pdf-lib（从原文件抽出，版本不变）、fflate、docx-preview 0.4.1、JSZip 3.10.2、Python 3.12 标准库（build）、@playwright/test 1.66（channel `chrome`）、PowerShell + Word COM（验证 docx）。

**Spec:** `docs/superpowers/specs/2026-12-28-word-support-design.md`

## Global Constraints

- 产物是一个 html 文件，运行时不联网、不发任何请求；文件只在本机处理。
- 只支持 Chrome / Edge 新版。
- 原文件 `~\Downloads\PDF浏览器.html` 只读，不修改。
- pdf.js、pdf-lib、fflate、worker、cmaps、标准字体从原文件原样抽出，不升级。
- 新增库：docx-preview 0.4.1（Apache-2.0）、JSZip 3.10.2（按 MIT 使用），各自 LICENSE 放进 `vendor/`。仓库许可 MIT。
- docx-preview 选项：`inWrapper: false, ignoreLastRenderedPageBreak: false, breakPages: true, experimental: true, useBase64URL: true`。
- Word 模式置灰的功能，提示文字统一为：`转成 PDF 后可用`。
- 不支持的格式（.doc/.wps/.odt）提示：`不支持这种格式，请先在 Word/WPS 里另存为 .docx`。
- Word 预览提示条文字：`Word 预览是近似效果，存回 Word 后以 Word 里显示为准`。
- 存回文件名：`<原名去后缀>-已编辑.docx` / `-已编辑.pdf`；原文件不动。
- 日期格式选项（顺序即菜单顺序，第一项默认）：`YYYY年M月D日`、`YYYY-MM-DD`、`YYYY/MM/DD`、`DD/MM/YYYY`；选择记在 `localStorage.dateFmt`。
- 写进 docx 的媒体文件名 `word/media/odeN.png`，尺寸换算 1pt = 12700 EMU。
- Word 模式不提供安全涂黑。
- 仓库里不得有真实个人文件；测试样例全部由 `tests/fixtures.mjs` 生成。
- 界面文字、README 用简体中文。

## Review Focus

1. docx 里本身带图片或表格：转 PDF 时 canvas 不能被污染、表格要画出来。→ Task 6 用带图片和表格的样例测试。
2. 第 2 页顶部、上方没有段落的位置放签名：要锚到本页第一个段落，存回 Word 后仍在第 2 页。→ Task 5 测试。
3. 没有分页标记的长 docx：预览是一个长页；转 PDF 时按 A4 高度切成多页。→ Task 6 测试。
4. 文件名带多个点或中文（`情况承诺书.v2.docx`）：导出名应为 `情况承诺书.v2-已编辑.docx`。→ Task 2 测试 `stem`。
5. 同时开着 PDF 和 Word 两个标签来回切换：各自的标注、撤销记录、按钮置灰状态不串。→ Task 4 测试。

---

### Task 1: 拆出源码、能重新打包

**Files:**
- Create: `tools/extract.py`（一次性，把原 html 拆成 src/ 和 vendor/）
- Create: `build.py`, `src/index.html`, `src/style.css`, `src/app.js`, `vendor/*`, `.gitignore`, `package.json`, `playwright.config.mjs`
- Test: `tests/build.test.mjs`

**Interfaces:**
- Produces: `python build.py` → 写 `dist/文档编辑器.html`；`python build.py --check-original` → 不加新库、不改源码时，产物和原文件逐字节相同（退出码 0），否则打印第一处差异位置并退出 1。
- Produces: `src/index.html` 里用占位行 `<!--inline:vendor/xxx-->`、`<!--inline:src/style.css-->` 等标出内联位置，`build.py` 按占位顺序替换；worker 和 assets（cmaps、字体）分别以 `<!--inline-b64:vendor/pdf.worker.min.js#worker-->`、`<!--inline-json:vendor/assets.json#assets-->` 形式内联。

- [ ] **Step 1:** 写 `tools/extract.py <原html> <仓库根>`：按 `<style>`/`<script>` 块切出各部分，第三方块存到 `vendor/`（`pdf-lib.min.js`、`pdf.min.js`、`fflate.min.js`、`pdf.worker.min.js`（base64 解码后存原文）、`assets.json`），自写部分存到 `src/`。运行它。
- [ ] **Step 2:** 写 `build.py`，运行 `python build.py --check-original "~/Downloads/PDF浏览器.html"`。期望：退出码 0、输出 `identical`。
- [ ] **Step 3:** `npm init -y`，安装 `@playwright/test@1.66.1`、`pdf-lib`、`jszip@3.10.2`（测试用）；`playwright.config.mjs` 用 `use: {channel: 'chrome', acceptDownloads: true}`，`testDir: 'tests'`。`.gitignore`：`node_modules/ test-results/ tests/out/ playwright-report/`。
- [ ] **Step 4:** 写测试 `tests/build.test.mjs` 中的 `test('打包产物能打开 PDF')`：用 `tests/fixtures.mjs` 的 `makePdf(3)`（pdf-lib 生成 3 页、每页文字 `第N页`）通过 `#file` setInputFiles 打开 `dist/文档编辑器.html`，断言 `#pageAll` 文字为 `/ 3`。
- [ ] **Step 5:** 运行 `npx playwright test tests/build.test.mjs`，期望 PASS。
- [ ] **Step 6:** `git init`，提交 `chore: extract sources from single-file editor`。

### Task 2: 现有 PDF 功能冒烟测试 + 已知 bug

**Files:**
- Modify: `src/app.js`（`stem`、`openFiles`）
- Test: `tests/pdf.test.mjs`；Create: `tests/helpers.mjs`

**Interfaces:**
- Produces（helpers）：`openApp(page)`、`openFiles(page, files: {name, buffer}[])`、`saveAndGet(page, menuText): Promise<Buffer>`（点保存，等 download，返回内容）、`pdfPageCount(buf): Promise<number>`。
- Produces（app.js）：`stem()` 去掉最后一个扩展名（任意后缀）。

- [ ] **Step 1: 写失败测试：**
  - `test('打开不支持的格式给出提示')`：打开 `a.doc`，断言 `#toast` 含 `另存为 .docx`。
  - `test('文件名多个点只去掉最后一个后缀')`：打开 `情况承诺书.v2.pdf`，保存，断言下载名 `情况承诺书.v2-已编辑.pdf`。
  - `test('加文字、签名后保存，页数不变')`：预置 `localStorage.sign` 为一张 20×10 PNG，点 `#bSign`→`#sLast`，用文字工具点页面输入 `测试`，保存，断言 `pdfPageCount === 3`，并且用 pdf-lib 读第一页 XObject 数 ≥ 2。
  - `test('撤销重做')`：加一个矩形，Ctrl+Z 后 `.it` 数为 0，Ctrl+Shift+Z 后为 1。
- [ ] **Step 2:** 运行，期望前两个 FAIL（提示不对、文件名不对），后两个 PASS（证明现有功能完好）。
- [ ] **Step 3:** 修 `stem()`；`openFiles` 遇到 `.doc/.wps/.odt` 显示 Global Constraints 里的提示（`.docx` 的打开在 Task 4 接入，这里先也只提示不支持）。
- [ ] **Step 4:** `python build.py && npx playwright test tests/pdf.test.mjs`，期望全部 PASS。
- [ ] **Step 5:** 提交 `fix: export filename and unsupported-format message; add PDF smoke tests`。

### Task 3: 日期工具

**Files:**
- Modify: `src/index.html`（工具栏"签名"后加 `<button id="bDate">日期</button>` 和格式菜单 `<details class="menu" id="mDate">`）、`src/app.js`
- Test: `tests/date.test.mjs`

**Interfaces:**
- Produces: `formatDate(d: Date, fmt: string): string`（fmt 为四种格式字符串之一）；`addDate()`：在当前页中心放一个 `t:'txt'` 标注（size 14，颜色取 `#color`），进入选中状态。

- [ ] **Step 1: 写失败测试：** `formatDate(new Date(2026, 11, 28), fmt)` 四种格式分别为 `2026年12月28日`、`2026-12-28`、`2026/12/28`、`28/12/2026`；`test('点日期按钮放今天日期')`：打开 PDF，固定时钟 `page.clock.setFixedTime('2026-12-28T10:00:00')`，点 `#bDate`，断言出现 `.txt` 文本 `2026年12月28日`；在 `#mDate` 选 `DD/MM/YYYY` 后再点，出现 `28/12/2026`，重新加载页面后默认格式仍是 `DD/MM/YYYY`。
- [ ] **Step 2:** 运行，期望 FAIL。
- [ ] **Step 3:** 实现 `formatDate`、`addDate`、菜单（样式沿用 `.menu`）。
- [ ] **Step 4:** 构建并运行，期望 PASS；同时跑 Task 2 的测试确认没回归。
- [ ] **Step 5:** 提交 `feat: date stamp tool`。

### Task 4: 打开并显示 .docx

**Files:**
- Create: `src/docx.js`；`vendor/docx-preview.min.js`、`vendor/jszip.min.js`、各自 LICENSE
- Modify: `src/index.html`（内联新库和 docx.js，加提示条 `<div id="docxNote" hidden>`）、`src/app.js`（`openFiles`、`paint`、`drop`、`refresh`、`place`、搜索、按钮置灰）
- Test: `tests/docx-open.test.mjs`；Modify: `tests/fixtures.mjs`

**Interfaces:**
- Produces（docx.js）：`async openDocx(bytes: Uint8Array, name: string): Promise<{pages, docx}>`。`pages[i] = {id, kind:'html', node: HTMLElement(section 克隆), w, h (pt), rot: 0, items: [], paras: [{n: number, top: number}]}`，`n` 为 body 直属段落序号，`top` 为 pt；`docx = {bytes, style: string(docx-preview 生成的 CSS 文本), paraCount: number, mapped: boolean}`（`mapped` = 预览段落数与 document.xml body 直属 `w:p` 数一致）。
- Produces（app.js）：文档对象新增 `type: 'pdf' | 'docx'`；`addDoc` 接受 docx 结果；`isDocx(file)`。PDF 页对象新增 `kind: 'pdf'`。HTML 页的 `paint` 把 `node` 放进 sheet，用 `transform: scale(scale*0.75)`；不生成 canvas。
- Produces（fixtures）：`makeDocx({pages: 2, image: false, table: false, pageBreakMarks: true}): Promise<Buffer>`，正文每页含 3 段 `第N页 第K段`，页间用 `w:lastRenderedPageBreak`（`pageBreakMarks:false` 时不放，生成一个 3 页长度的长文档）。

- [ ] **Step 1: 写失败测试：**
  - `test('打开 docx 显示 2 页')`：`#pageAll` 为 `/ 2`，页面里能找到文字 `第2页 第1段`，`#docxNote` 可见且含 `近似效果`。
  - `test('Word 模式置灰的功能')`：安全涂黑、拆分、水印/页码、旋转/删除/提取/插入/空白页、每页转图片、导出 TXT 都是 disabled，`title` 为 `转成 PDF 后可用`；签名、日期、图片、文字可用。
  - `test('搜索 docx 文字')`：搜 `第2页`，`#qn` 显示 `1 / 3`。
  - `test('PDF 和 Word 标签切换互不影响')`（Review Focus 5）：先开 PDF 加矩形，再开 docx 加日期，切回 PDF：`.it` 数为 1，拆分按钮可用；切回 docx：`.it` 数为 1，拆分置灰；在 docx 撤销不影响 PDF。
- [ ] **Step 2:** 运行，期望 FAIL。
- [ ] **Step 3:** 下载 docx-preview 0.4.1 和 jszip 3.10.2 的 min.js 与 LICENSE 到 `vendor/`，在 index.html 内联。
- [ ] **Step 4:** 实现 `openDocx`：在一个离屏容器（`position:fixed; left:-99999px`，宽度不限）里 `docx.renderAsync`，读每个 `section.docx` 的尺寸（px→pt ×0.75）和其中 body 直属 `<p>` 的位置；用 JSZip 读 `word/document.xml` 数 body 直属 `w:p` 得到 `mapped`。
- [ ] **Step 5:** 接入 app.js：按 `kind` 分支 `paint/drop`；缩略图用 `node.cloneNode(true)`；搜索对 HTML 页用 TreeWalker 建同样的 `{s, map}` 索引；`showDoc` 根据 `D.type` 设置置灰和提示条。
- [ ] **Step 6:** 构建并运行 `tests/docx-open.test.mjs` 和前面全部测试，期望 PASS。
- [ ] **Step 7:** 提交 `feat: open and annotate .docx`。

### Task 5: 存为 Word

**Files:**
- Modify: `src/docx.js`、`src/app.js`（保存菜单：docx 时 `#bSave` 变成菜单，含 `存为 Word`、`存为 PDF`）
- Create: `tests/word-open.ps1`
- Test: `tests/docx-save.test.mjs`

**Interfaces:**
- Consumes: Task 4 的页对象和 `docx`。
- Produces: `async itemPng(it): Promise<{data: ArrayBuffer, w: number, h: number}>`（所有标注类型 → 透明 PNG，3 倍清晰度；图片标注直接用原图并处理旋转）；`async saveDocx(d): Promise<Uint8Array>`。
- Produces: `tests/word-open.ps1 <path>`：用 Word COM（`Visible=false, DisplayAlerts=0`）以只读、`OpenAndRepair=$false` 打开，成功输出 `OK` 退出 0，抛错则输出错误并退出 1；结束时关闭 Word 进程（只关自己启动的实例）。

锚点算法（规格 5.5）：对标注所在页 `p`，取 `p.paras` 中 `top <= it.y` 的最后一个；没有则取 `p.paras[0]`；本页没有段落则取前面最近一页的最后一个段落。`mapped` 为 false 时一律锚到本页第一个段落、纵向相对 `page`。在该 `w:p` 的第一个 `w:pPr` 之后插入 `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`，`positionH relativeFrom="page"`、`positionV relativeFrom="paragraph"`（偏移 = `it.y - para.top`），`wp:wrapNone`，`docPr id` 从文档里现有最大 id 往上加。

- [ ] **Step 1: 写失败测试：**
  - `test('存为 Word：签名和日期写进去')`：打开 2 页 docx，在第 1 页第 2 段附近放签名、加日期，选 `存为 Word`；断言下载名以 `-已编辑.docx` 结尾；用 JSZip 读：`word/media/ode1.png`、`ode2.png` 存在，`[Content_Types].xml` 含 png Default，rels 有两条指向 media 的 image 关系，`document.xml` 中有 2 个 `wp:anchor`，其中签名所在的 `w:p` 文字是 `第1页 第2段`；原有其他 zip 条目内容逐字节不变。
  - `test('第 2 页顶部的标注锚到第 2 页第 1 段')`（Review Focus 2）：在第 2 页 y=5 放文字，断言它所在 `w:p` 文字为 `第2页 第1段`，`positionV` 偏移为负数或 0。
  - `test('Word 能正常打开存出的文件')`：把上面输出写到 `tests/out/signed.docx`，`execFileSync('powershell', ['-File', 'tests/word-open.ps1', path])` 输出 `OK`。
- [ ] **Step 2:** 运行，期望 FAIL。
- [ ] **Step 3:** 实现 `itemPng`、`saveDocx`、保存菜单。
- [ ] **Step 4:** 构建并运行全部测试，期望 PASS。另手动在 Word 里打开 `tests/out/signed.docx` 看一眼签名位置，截图对比预览，偏差在 1 行以内。
- [ ] **Step 5:** 提交 `feat: save annotated .docx`。

### Task 6: 存为 PDF / 转成 PDF 继续编辑

**Files:**
- Modify: `src/docx.js`、`src/app.js`
- Test: `tests/docx-pdf.test.mjs`

**Interfaces:**
- Consumes: Task 4 的页对象；app.js 现有的 `openSource(bytes)`、`addDoc(name, size, src)`、`finish(build(d))`。
- Produces: `async rasterPage(p, dpi = 200): Promise<Blob>`（SVG foreignObject，样式用 `docx.style`，JPEG 0.92）；`async docxToPdf(d): Promise<Uint8Array>`（每页一张图；页高超过 `w × 297/210` 时按 A4 比例切成多页）；`async convertToPdf(d)`：生成 PDF 并以 `<stem>.pdf` 新标签打开，把每页 `items` 复制过去（切页时按纵向偏移分配到对应页，跨切线的标注放在其顶部所在页）；"存为 PDF" = `convertToPdf` 后立刻对新文档执行现有保存。Word 模式下的"打印"：用 `docxToPdf` 加上标注生成的 PDF 走现有 `print` 流程（不新开标签）。

- [ ] **Step 1: 写失败测试：**
  - `test('存为 PDF：页数、标注带过去')`：2 页 docx 加签名，选 `存为 PDF`；断言多出一个标签名 `xxx.pdf`，`#pageAll` 为 `/ 2`，`.it` 数为 1，安全涂黑按钮可用；下载文件页数为 2。
  - `test('带图片和表格的 docx 能转 PDF')`（Review Focus 1）：`makeDocx({pages:1, image:true, table:true})` 转 PDF 不报错；下载 PDF 第一页用 pdf.js 渲染后，图片区域像素不是全白。
  - `test('Word 模式打印不报错')`：stub `window.print`，点 `#bPrint`，断言 stub 被调用一次、`#print` 里有 2 张 img。
  - `test('没有分页标记的长文档转成多页')`（Review Focus 3）：`makeDocx({pages:3, pageBreakMarks:false})`，预览 `#pageAll` 为 `/ 1`，转 PDF 后为 `/ 3`。
- [ ] **Step 2:** 运行，期望 FAIL。
- [ ] **Step 3:** 实现 `rasterPage`、`docxToPdf`、`convertToPdf`，接到保存菜单的 `存为 PDF`。
- [ ] **Step 4:** 构建并运行全部测试，期望 PASS。
- [ ] **Step 5:** 提交 `feat: convert .docx to PDF for full editing`。

### Task 7: 文档、真实场景验证、发布

**Files:**
- Create: `README.md`、`LICENSE`（MIT）；提交 `dist/文档编辑器.html`

- [ ] **Step 1:** 写 README：一句话介绍；功能列表（PDF / Word 分开写）；隐私说明（不联网、不上传）；Word 模式的限制（近似预览、签名是图片、无安全涂黑、转出的 PDF 文字不可选，需要时用打印另存）；怎么用（下载 `dist/文档编辑器.html` 双击）；开发（`python build.py`、`npm test`）；第三方许可列表。
- [ ] **Step 2:** 真实场景手测：用自己生成的"承诺书"样式 docx（含表格、标题），放一张示例图、签名、日期，存为 Word 用 Word 打开、存为 PDF，各截一张图给用户看。
- [ ] **Step 3:** 运行 `python build.py && npx playwright test`，全部 PASS；`git status` 和 `git ls-files` 检查没有真实个人文件、没有 `node_modules`。
- [ ] **Step 4:** 提交 `docs: README and license; build dist`。
- [ ] **Step 5:** 请用户在 GitHub 新建空的公开仓库 `Anton101011/offline-doc-editor`（不勾 README），然后 `git remote add origin https://github.com/Anton101011/offline-doc-editor.git && git push -u origin main`。
- [ ] **Step 6:** 把 `dist/文档编辑器.html` 复制一份到 `~\Downloads\`，告诉用户仓库链接和文件位置。
