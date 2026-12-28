import {test, expect} from '@playwright/test';
import fs from 'node:fs';
import {execFileSync} from 'node:child_process';
import {openApp, openFiles, file, download, pdfPageCount} from './helpers.mjs';
import {makeDocx} from './fixtures.mjs';

const wordCheck = path => { try { return execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', 'tests/word-open.ps1', path], {encoding: 'utf8', timeout: 90000}); } catch (e) { return e.stdout; } };
const saveAs = (page, v) => download(page, async () => { await page.locator('#mSave summary').click(); await page.locator(`#mSave [data-sv=${v}]`).click(); });
async function open(page, opts, pages) {
  const errors = await openApp(page);
  await openFiles(page, [file('t.docx', await makeDocx(opts))]);
  await expect(page.locator('#pageAll')).toHaveText(`/ ${pages}`);
  return errors;
}
async function textAt(page, pageNo, x, y, text) {
  await page.locator('#pageNo').fill(String(pageNo)); await page.locator('#pageNo').press('Enter');
  const b = await page.locator('#pages .page').nth(pageNo - 1).boundingBox();
  await page.locator('[data-tool=text]').click(); await page.mouse.click(b.x + x, b.y + y);
  await page.keyboard.type(text); await page.locator('#main').click({position: {x: 5, y: 5}});
}

test('Word 检查脚本能识别损坏的文件', async () => {
  fs.mkdirSync('tests/out', {recursive: true});
  const good = await makeDocx({pages: 1});
  fs.writeFileSync('tests/out/broken.docx', good.subarray(0, Math.floor(good.length / 2)));
  expect(wordCheck('tests/out/broken.docx')).toMatch(/^FAIL/m);
});

test('Ctrl+Enter 分页：第 2 页顶部的签名在 Word 里仍在第 2 页', async ({page}) => {
  await open(page, {pages: 2, breaks: 'br'}, 2);
  await textAt(page, 2, 150, 30, '顶部');
  fs.writeFileSync('tests/out/br-top.docx', (await saveAs(page, 'docx')).buffer);
  expect(wordCheck('tests/out/br-top.docx')).toMatch(/^OK shapes=1 pages=2 anchors=2 /m);
});

test('分页后只有表格的一页：标注在 Word 里仍在这一页', async ({page}) => {
  await open(page, {pages: 1, tableAfterBreak: true}, 2);
  await textAt(page, 2, 150, 400, '表格页');
  fs.writeFileSync('tests/out/table-page.docx', (await saveAs(page, 'docx')).buffer);
  expect(wordCheck('tests/out/table-page.docx')).toMatch(/^OK shapes=1 pages=2 anchors=2 /m);
});

test('只有分页符的段落不在下一页预览里多出一行', async ({page}) => {
  await open(page, {pages: 2, breaks: 'br'}, 2);
  const tops = await page.evaluate(() => [D.pages[0].paras[0].top, D.pages[1].paras.find(q => q.n === 4).top]);
  expect(Math.abs(tops[1] - tops[0])).toBeLessThan(2); // 第2页第1段和第1页第1段一样从页边距开始
});

test('Word 里的链接：javascript 不执行，外部链接新开窗口', async ({page}) => {
  await open(page, {pages: 1, links: true}, 1);
  const url = page.url();
  await page.locator('#pages').getByText('危险链接').click();
  await page.waitForTimeout(300);
  expect(await page.evaluate(() => window.__pwn)).toBeUndefined();
  expect(page.url()).toBe(url);
  const a = page.locator('#pages a', {hasText: '官网链接'});
  await expect(a).toHaveAttribute('target', '_blank');
  await expect(a).toHaveAttribute('rel', 'noopener noreferrer');
  expect(await page.locator('#thumbs a[href^="javascript:"]').count()).toBe(0);
});

test('比 A4 高的纸（Legal）转 PDF 不会多切页', async ({page}) => {
  await open(page, {pages: 2, pgSize: [12240, 20160]}, 2);
  expect(await pdfPageCount((await saveAs(page, 'pdf')).buffer)).toBe(2);
});

test('加密或损坏的 docx 给出中文提示', async ({page}) => {
  await openApp(page);
  const cfb = Buffer.concat([Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]), Buffer.alloc(512)]);
  await openFiles(page, [file('加密.docx', cfb)]);
  await expect(page.locator('#toast')).toContainText('已加密或已损坏');
});
