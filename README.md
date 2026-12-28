# 离线文档编辑器

一个 html 文件，双击就能用的 PDF / Word 编辑器。**不联网，文件只在你自己的电脑上处理，不会上传到任何地方。**

适合这类事情：在承诺书、申请表里放上身份证照片，手写签名，写上日期，然后保存交出去。

## 下载和使用

1. 下载 [`dist/文档编辑器.html`](dist/文档编辑器.html)（点进去后点右上角的下载按钮）。
2. 用 Chrome 或 Edge 打开它。
3. 把 PDF、Word（.docx）或图片拖进窗口，或者点“打开”。

保存的文件会放到浏览器的下载文件夹，原文件不会被改动。

## 能做什么

**PDF**

- 阅读、搜索、目录、缩略图、夜间模式、缩放
- 文字、画笔、矩形、椭圆、箭头、白色遮盖
- **安全涂黑**：保存后底下的内容彻底删除（该页会变成图片）
- 图片、手写签名（会记住上次的签名）、日期、水印、页码
- 选中文字后高亮、下划线、删除线
- 旋转、删除、提取、插入/合并、空白页、拖动调整页序
- 拆分 PDF、每页转成图片、导出文字
- 打印；拖入图片直接转成 PDF；有密码的 PDF 也能打开阅读

**Word（.docx）**

- 分页显示、搜索、缩略图
- 放图片（比如身份证照片）、手写签名、日期、文字、画笔、形状、白色遮盖
- **存为 Word**：原文内容不动，放上去的东西作为浮动图片写进 docx，钉在附近的段落上，用 Word / WPS 打开位置基本不变
- **存为 PDF**：转成 PDF 并在新标签页打开，之后 PDF 的全部功能都能用

**日期**：点“日期”放今天的日期；旁边的 ▾ 可以选格式（2026年12月28日、2026-12-28、2026/12/28、28/12/2026），会记住你的选择。

## Word 的限制

- 浏览器显示 Word 是**近似效果**：复杂表格、特殊字体、文本框可能和 Word 里略有不同。存回 Word 后，以 Word 里看到的为准。
- 写进 Word 的签名、日期、文字是**图片**，在 Word 里不能改字。
- Word 模式下没有安全涂黑：在 docx 里盖住的文字其实还在。需要涂黑时，先“存为 PDF”，再在 PDF 里涂黑。
- 拆分、水印/页码、旋转/删除页等页面操作，也要转成 PDF 后才能用。
- “存为 PDF” 得到的是图片版 PDF，里面的文字不能选、不能搜。需要文字可选的 PDF，可以用“打印”，打印机选“另存为 PDF”。
- 不支持旧的 .doc、.wps、.odt：请先在 Word / WPS 里另存为 .docx。
- PDF 里添加的文字也是图片（不能选、不能搜）。

## 开发

不需要打包工具，源码就是普通的 HTML / CSS / JS：

```
src/index.html   页面结构
src/style.css    样式
src/app.js       主逻辑（PDF、标注、页面管理、保存）
src/docx.js      Word：打开、显示、存回 docx、转 PDF
vendor/          第三方库（版本固定）和它们的许可证
build.py         把上面所有文件内联成 dist/文档编辑器.html
tests/           自动化测试（Playwright，用本机的 Chrome）
```

```
python build.py      # 生成 dist/文档编辑器.html（只需要 Python 3）
npm install          # 只有跑测试才需要
npm test             # 打包并运行全部测试
```

`tests/word-open.ps1` 会用本机的 Microsoft Word 打开存出的 docx，确认 Word 不会提示“需要修复”。没装 Word 的电脑上这一个测试会失败，其余不受影响。

测试用的 PDF 和 Word 样例都由 `tests/fixtures.mjs` 现场生成，仓库里没有任何真实文件。

## 第三方库

| 库 | 用途 | 许可证 |
|---|---|---|
| [pdf.js](https://github.com/mozilla/pdf.js) 3.11.174 | 显示 PDF | Apache-2.0 |
| [pdf-lib](https://github.com/Hopding/pdf-lib) | 生成和修改 PDF | MIT |
| [fflate](https://github.com/101arrowz/fflate) | 打包 zip | MIT |
| [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) 0.4.1 | 显示 Word | Apache-2.0 |
| [JSZip](https://github.com/Stuk/jszip) 3.10.2 | 读写 docx | MIT（双许可，这里按 MIT 使用） |

许可证原文在 [`vendor/licenses/`](vendor/licenses/)。

本项目使用 [MIT](LICENSE) 许可证。
