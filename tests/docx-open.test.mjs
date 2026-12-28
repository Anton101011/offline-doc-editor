import {test, expect} from '@playwright/test';
import {openApp, openFiles, file} from './helpers.mjs';
import {makeDocx, makePdf} from './fixtures.mjs';

const WORD_OFF = ['[data-tool=redact]', '[data-x=split]', '[data-x=images]', '[data-x=text]', '#bMark', '[data-p=rot]', '[data-p=del]', '[data-p=extract]', '[data-p=insert]', '[data-p=blank]'];
const WORD_ON = ['#bSign', '#bDate', '#bImg', '[data-tool=text]', '[data-tool=ink]', '[data-tool=white]'];

async function openDocx(page, opts) {
  const errors = await openApp(page);
  await openFiles(page, [file('承诺书.docx', await makeDocx(opts))]);
  return errors;
}

test('打开 docx 显示 2 页', async ({page}) => {
  const errors = await openDocx(page, {pages: 2});
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  await expect(page.locator('#pages').getByText('第2页 第1段')).toBeVisible();
  await expect(page.locator('#docxNote')).toBeVisible();
  await expect(page.locator('#docxNote')).toContainText('近似效果');
  expect(errors).toEqual([]);
});

test('Word 模式置灰的功能', async ({page}) => {
  await openDocx(page, {pages: 2});
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  for (const s of WORD_OFF) { await expect(page.locator(s)).toBeDisabled(); await expect(page.locator(s)).toHaveAttribute('title', '转成 PDF 后可用'); }
  for (const s of WORD_ON) await expect(page.locator(s)).toBeEnabled();
});

test('搜索 docx 文字', async ({page}) => {
  await openDocx(page, {pages: 2});
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  await page.keyboard.press('Control+f');
  await page.locator('#q').fill('第2页');
  await expect(page.locator('#qn')).toHaveText('1 / 3');
});

test('PDF 和 Word 标签切换互不影响', async ({page}) => {
  await openApp(page);
  await openFiles(page, [file('a.pdf', await makePdf(2))]);
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  await page.locator('[data-tool=rect]').click();
  const b = await page.locator('#pages .page').first().boundingBox();
  await page.mouse.move(b.x + 100, b.y + 100); await page.mouse.down(); await page.mouse.move(b.x + 200, b.y + 180, {steps: 4}); await page.mouse.up();
  await openFiles(page, [file('b.docx', await makeDocx({pages: 2}))]);
  await expect(page.locator('#pages').getByText('第1页 第1段')).toBeVisible();
  await page.locator('#bDate').click();
  const tab = n => page.locator('#tabs .tab span').nth(n);
  await tab(0).click();
  await expect(page.locator('#pages .it')).toHaveCount(1);
  await expect(page.locator('[data-x=split]')).toBeEnabled();
  await tab(1).click();
  await expect(page.locator('#pages .it')).toHaveCount(1);
  await expect(page.locator('[data-x=split]')).toBeDisabled();
  await page.keyboard.press('Control+z');
  await expect(page.locator('#pages .it')).toHaveCount(0);
  await tab(0).click();
  await expect(page.locator('#pages .it')).toHaveCount(1);
});

for (const breaks of ['hard', 'rendered']) test(`段落和页的对应：分页段落算在新的一页（${breaks}）`, async ({page}) => {
  await openDocx(page, {pages: 2, breaks});
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  const paras = await page.evaluate(() => D.pages.map(p => p.paras.map(q => q.n)));
  expect(paras).toEqual([[0, 1, 2], [3, 4, 5]]);
  expect(await page.evaluate(() => D.docx.mapped)).toBe(true);
});

test('空段落和 Word 一样占一行高度', async ({page}) => {
  await openDocx(page, {pages: 1, emptyLines: 3});
  await expect(page.locator('#pageAll')).toHaveText('/ 1');
  const tops = await page.evaluate(() => D.pages[0].paras.map(q => q.top));
  const line = tops[1] - tops[0]; // 空行之前 → 第一个空段落
  expect(line).toBeGreaterThan(8);
  expect(tops[4] - tops[1]).toBeGreaterThan(line * 2.5); // 三个空段落各占约一行
});
