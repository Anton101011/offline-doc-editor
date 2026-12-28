import {test, expect} from '@playwright/test';
import {openApp, openFiles, file} from './helpers.mjs';
import {makePdf} from './fixtures.mjs';

test('formatDate 四种格式', async ({page}) => {
  await openApp(page);
  const out = await page.evaluate(() => ['YYYY年M月D日', 'YYYY-MM-DD', 'YYYY/MM/DD', 'DD/MM/YYYY'].map(f => formatDate(new Date(2026, 11, 28), f)));
  expect(out).toEqual(['2026年12月28日', '2026-12-28', '2026/12/28', '28/12/2026']);
  expect(await page.evaluate(() => formatDate(new Date(2027, 0, 5), 'YYYY年M月D日'))).toBe('2027年1月5日');
  expect(await page.evaluate(() => formatDate(new Date(2027, 0, 5), 'DD/MM/YYYY'))).toBe('05/01/2027');
});

test('点日期按钮放今天日期，并记住格式', async ({page}) => {
  await page.clock.setFixedTime(new Date('2026-12-28T10:00:00'));
  await openApp(page);
  await openFiles(page, [file('a.pdf', await makePdf(1))]);
  await page.locator('#bDate').click();
  await expect(page.locator('#pages .txt')).toHaveText(['2026年12月28日']);
  await page.locator('#mDate summary').click();
  await page.locator('#mDate [data-f="DD/MM/YYYY"]').click();
  await page.locator('#bDate').click();
  await expect(page.locator('#pages .txt')).toHaveText(['2026年12月28日', '28/12/2026']);
  await page.reload();
  await openFiles(page, [file('a.pdf', await makePdf(1))]);
  await page.locator('#bDate').click();
  await expect(page.locator('#pages .txt')).toHaveText(['28/12/2026']);
});
