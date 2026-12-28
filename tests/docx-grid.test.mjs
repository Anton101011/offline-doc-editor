import fs from 'node:fs';
import {test, expect} from '@playwright/test';
import {execFileSync} from 'node:child_process';
import {openApp, openFiles, file, download} from './helpers.mjs';
import {makeDocx, tinyPngDataUrl} from './fixtures.mjs';

// 中文 Word 常见的"文字对齐网格"（15.6pt 一格）。期望行高是在 Word 里实测的。
async function open(page, opts) {
  const errors = await openApp(page);
  await openFiles(page, [file('网格.docx', await makeDocx({pages: 1, ...opts}))]);
  await expect(page.locator('#pageAll')).toHaveText('/ 1');
  return errors;
}
const heights = page => page.evaluate(() => { const t = D.pages[0].paras.map(q => q.top); return t.slice(1).map((y, i) => +(y - t[i]).toFixed(1)); });

test('网格：每段的行高和 Word 一样', async ({page}) => {
  const errors = await open(page, {grid: [[14, ''], [12, ''], [10.5, 'auto:360'], [14, 'exact:400'], [12, 'atLeast:300'], [26, ''], [10.5, 'auto:480'], [14, 'nosnap'], [12, '']]});
  const h = await heights(page);
  for (const [got, want] of h.slice(0, 7).map((v, i) => [v, [31.2, 15.6, 23.4, 20, 15.6, 46.8, 31.2][i]])) expect(Math.abs(got - want)).toBeLessThanOrEqual(0.6);
  expect(h[7]).toBeLessThan(25); // 关掉了对齐网格：不撑高
  expect(errors).toEqual([]);
});

test('没有网格的文档：行高不变', async ({page}) => {
  await open(page, {grid: [[14, ''], [14, ''], [14, '']], gridType: ''});
  for (const v of await heights(page)) expect(v).toBeLessThan(25);
});

test('网格文档存为 Word：签名在 Word 里还在原来那行', async ({page}) => {
  await open(page, {grid: Array.from({length: 10}, () => [14, ''])});
  await page.evaluate(s => localStorage.sign = s, await tinyPngDataUrl(page));
  await page.locator('#bSign').click(); await page.locator('#sLast').click();
  const it = await page.locator('#pages .it.sel').boundingBox(), target = await page.locator('#pages').getByText('第8段').boundingBox();
  await page.mouse.move(it.x + it.width / 2, it.y + it.height / 2); await page.mouse.down();
  await page.mouse.move(target.x + 200 + it.width / 2, target.y + it.height / 2, {steps: 6}); await page.mouse.up();
  const {y, para} = await page.evaluate(() => ({y: D.pages[0].items[0].y, para: D.pages[0].paras[7].top}));
  fs.mkdirSync('tests/out', {recursive: true}); fs.writeFileSync('tests/out/grid.docx', (await download(page, async () => { await page.locator('#mSave summary').click(); await page.locator('#mSave [data-sv=docx]').click(); })).buffer);
  const out = execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', 'tests/word-open.ps1', 'tests/out/grid.docx'], {encoding: 'utf8', timeout: 90000});
  const top = +/tops=([\d.]+)/.exec(out)[1], paras = /paras=([\d.,]+)/.exec(out)[1].split(',').map(Number);
  expect(Math.abs(paras[7] - para)).toBeLessThanOrEqual(3); // Word 里这一行的顶部和编辑器里一样
  expect(Math.abs(top - y)).toBeLessThanOrEqual(3);
});
