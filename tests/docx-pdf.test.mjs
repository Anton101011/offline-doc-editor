import {test, expect} from '@playwright/test';
import {openApp, openFiles, file, download, pdfPageCount} from './helpers.mjs';
import {makeDocx, tinyPngDataUrl} from './fixtures.mjs';

async function openDocx(page, opts, pages) {
  const errors = await openApp(page);
  await openFiles(page, [file('承诺书.docx', await makeDocx(opts))]);
  await expect(page.locator('#pageAll')).toHaveText(`/ ${pages}`);
  return errors;
}
const savePdf = page => download(page, async () => { await page.locator('#mSave summary').click(); await page.locator('#mSave [data-sv=pdf]').click(); });

test('存为 PDF：页数、标注带过去', async ({page}) => {
  const errors = await openDocx(page, {pages: 2}, 2);
  await page.evaluate(s => localStorage.sign = s, await tinyPngDataUrl(page));
  await page.locator('#bSign').click(); await page.locator('#sLast').click();
  const d = await savePdf(page);
  expect(d.name).toBe('承诺书-已编辑.pdf');
  expect(await pdfPageCount(d.buffer)).toBe(2);
  await expect(page.locator('#tabs .tab span')).toHaveText(['承诺书.docx', '承诺书.pdf']);
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  await expect(page.locator('#pages .it')).toHaveCount(1);
  await expect(page.locator('[data-tool=redact]')).toBeEnabled();
  expect(errors).toEqual([]);
});

test('带图片和表格的 docx 能转成图片，图片画出来了', async ({page}) => {
  await openDocx(page, {pages: 1, image: true, table: true}, 1);
  const red = await page.evaluate(async () => {
    const blob = await rasterSegment(D, docxSegments(D)[0]), bm = await createImageBitmap(blob), c = new OffscreenCanvas(bm.width, bm.height), g = c.getContext('2d'); g.drawImage(bm, 0, 0);
    const px = g.getImageData(0, 0, bm.width, bm.height).data; let n = 0; for (let i = 0; i < px.length; i += 4) if (px[i] > 180 && px[i + 1] < 80 && px[i + 2] < 80) n++; return n;
  });
  expect(red).toBeGreaterThan(1000);
  const d = await savePdf(page);
  expect(await pdfPageCount(d.buffer)).toBe(1);
});

test('Word 模式打印', async ({page}) => {
  await openDocx(page, {pages: 2}, 2);
  await page.evaluate(() => { window.__printed = []; window.print = () => window.__printed.push(document.querySelectorAll('#print img').length); });
  await page.locator('#bPrint').click();
  await expect.poll(() => page.evaluate(() => window.__printed)).toEqual([2]);
});

test('没有分页标记的长文档转成多页', async ({page}) => {
  await openDocx(page, {pageBreakMarks: false}, 1);
  const d = await savePdf(page);
  expect(await pdfPageCount(d.buffer)).toBe(3);
  await expect(page.locator('#pageAll')).toHaveText('/ 3');
});
