# 图片裁剪 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans. Steps use checkbox (`- [ ]`) syntax.

**Goal:** 选中的图片标注可以在弹窗里裁剪。
**Architecture:** `src/index.html` 加 `#dCrop` 弹窗和工具条按钮 `data-i="crop"`；`src/app.js` 加 `cropImage` 和 `cropItem`；导出代码不动（用的就是 `it.im`）。
**Tech Stack:** 同主项目。
**Spec:** `docs/superpowers/specs/2026-12-28-image-crop-design.md`

## Global Constraints
- 按钮文字 `裁剪`；弹窗标题 `裁剪图片`；按钮 `还原`、`取消`、`确定`。
- 只对 `t === 'img'` 且非水印（`!it.bg`）的标注显示裁剪按钮。
- 裁剪后图片像素只含框内部分。

## Review Focus
1. 图片转过 90° 后裁剪：留下的部分仍在原位置。→ 测试覆盖。
2. 取消：标注不变。→ 测试覆盖。
3. JPEG 照片裁剪后仍是 JPEG（文件不变大很多）。→ 测试覆盖。
4. 裁剪框拖到图片外：限制在图片范围内。
5. Word 模式下裁剪后存 Word：媒体文件是裁剪后的尺寸。→ 测试覆盖。

### Task 1: 裁剪功能

**Files:** Modify `src/index.html`, `src/style.css`, `src/app.js`; Modify `tests/fixtures.mjs`（`twoColorPng(w, h)`：左半红右半蓝）；Create `tests/crop.test.mjs`

**Interfaces:**
- `async cropImage(im, [x, y, w, h]): Promise<im>`（像素坐标，返回和 `loadImage` 同结构的新对象）
- `function cropBox(it, im, rect): {x, y, w, h}`（裁剪后标注在页面上的框，pt）
- `async cropItem(it)`：打开弹窗，确定后 `mutate` 替换 `it.im` 和框

- [ ] 写失败测试：左半裁剪后宽度减半、x 不变、像素无蓝色；撤销恢复；取消不变；转 90° 后裁左半 → 留下上半（x、y、w 不变，h 减半）；JPEG 仍为 JPEG；Word 存出的 media 宽 100px。
- [ ] 运行，确认失败。
- [ ] 实现。
- [ ] `npm test` 全部通过。
- [ ] 提交 `feat: crop images`，推送。
