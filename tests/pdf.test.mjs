import {test, expect} from '@playwright/test';
import {PDFDocument, PDFName} from 'pdf-lib';
import {openApp, openFiles, file, download, pdfPageCount} from './helpers.mjs';
import {makePdf, tinyPngDataUrl} from './fixtures.mjs';

async function openPdf(page, name = 'a.pdf', pages = 3) {
  const errors = await openApp(page);
  await openFiles(page, [file(name, await makePdf(pages))]);
  await expect(page.locator('#pageAll')).toHaveText(`/ ${pages}`);
  return errors;
}
const pageBox = page => page.locator('#pages .page').first().boundingBox();

test('打开不支持的格式给出提示', async ({page}) => {
  await openApp(page);
  await openFiles(page, [file('a.doc', Buffer.from('not a real doc'))]);
  await expect(page.locator('#toast')).toContainText('另存为 .docx');
});

test('文件名多个点只去掉最后一个后缀', async ({page}) => {
  await openPdf(page, '情况承诺书.v2.pdf');
  const d = await download(page, () => page.locator('#bSave').click());
  expect(d.name).toBe('情况承诺书.v2-已编辑.pdf');
});

test('加文字、签名后保存，页数不变', async ({page}) => {
  const errors = await openPdf(page);
  const sign = await tinyPngDataUrl(page);
  await page.evaluate(s => localStorage.sign = s, sign);
  await page.locator('#bSign').click();
  await page.locator('#sLast').click();
  await page.locator('[data-tool=text]').click();
  const b = await pageBox(page);
  await page.mouse.click(b.x + 100, b.y + 100);
  await page.keyboard.type('测试');
  await page.locator('#main').click({position: {x: 5, y: 5}});
  await expect(page.locator('#pages .it')).toHaveCount(2);
  const d = await download(page, () => page.locator('#bSave').click());
  expect(await pdfPageCount(d.buffer)).toBe(3);
  const first = (await PDFDocument.load(d.buffer)).getPage(0);
  const xobjects = first.node.Resources().lookup(PDFName.of('XObject'));
  expect(xobjects.keys().length).toBeGreaterThanOrEqual(2);
  expect(errors).toEqual([]);
});

test('撤销重做', async ({page}) => {
  await openPdf(page);
  await page.locator('[data-tool=rect]').click();
  const b = await pageBox(page);
  await page.mouse.move(b.x + 100, b.y + 100); await page.mouse.down(); await page.mouse.move(b.x + 200, b.y + 180, {steps: 4}); await page.mouse.up();
  await expect(page.locator('#pages .it')).toHaveCount(1);
  await page.keyboard.press('Control+z');
  await expect(page.locator('#pages .it')).toHaveCount(0);
  await page.keyboard.press('Control+Shift+z');
  await expect(page.locator('#pages .it')).toHaveCount(1);
});
