import {test, expect} from '@playwright/test';
import {openApp, openFiles, file} from './helpers.mjs';
import {makePdf} from './fixtures.mjs';

test('打包产物能打开 PDF', async ({page}) => {
  const errors = await openApp(page);
  await openFiles(page, [file('a.pdf', await makePdf(3))]);
  await expect(page.locator('#pageAll')).toHaveText('/ 3');
  expect(errors).toEqual([]);
});
