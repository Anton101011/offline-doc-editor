import {test, expect} from '@playwright/test';
import {openApp, openFiles, file} from './helpers.mjs';
import {makeDocx} from './fixtures.mjs';

async function open(page, opts) {
  const errors = await openApp(page);
  await openFiles(page, [file('承诺书.docx', await makeDocx({pages: 1, ...opts}))]);
  await expect(page.locator('#pageAll')).toHaveText('/ 1');
  return errors;
}

test('正文样式里的主题字体：西文用主题里的字体（Word 也是这样）', async ({page}) => {
  const errors = await open(page, {cnLetter: true});
  const ff = await page.evaluate(() => { const s = [...D.pages[0].node.querySelectorAll('span')].find(e => e.textContent === 'Latin ABC'); return getComputedStyle(s).fontFamily; });
  expect(ff).toMatch(/^"?Arial/);
  expect(errors).toEqual([]);
});

test('hint=eastAsia 的空格按中文字体算宽度：签字行的位置和 Word 一样', async ({page}) => {
  await open(page, {cnLetter: true});
  const x = await page.evaluate(() => {
    const sec = D.pages[0].node, w = document.createTreeWalker(sec, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode()) && !n.data.includes('签字'));
    const r = document.createRange(), i = n.data.indexOf('签'); r.setStart(n, i); r.setEnd(n, i + 1);
    return (r.getBoundingClientRect().left - sec.getBoundingClientRect().left) / (sec.getBoundingClientRect().width / D.pages[0].w);
  });
  expect(Math.abs(x - (72 + 20 * 7))).toBeLessThanOrEqual(3); // 左边距 72pt + 20 个 7pt（四号宋体半角空格）
});

test('标注按它的竖直中心找段落：顶边略高出一点也锚在旁边那一段', async ({page}) => {
  await open(page, {pages: 1});
  const r = await page.evaluate(() => { const q = D.pages[0].paras[2]; return [anchorFor(D.pages, 0, q.top - 2, 20).n, q.n]; });
  expect(r[0]).toBe(r[1]);
});
