import {test, expect} from '@playwright/test';
import JSZip from 'jszip';
import {openApp, openFiles, file, download} from './helpers.mjs';
import {makePdf, makeDocx, twoColorPng} from './fixtures.mjs';

const item = page => page.evaluate(() => { const it = D.pages.flatMap(p => p.items).find(i => i.t === 'img'); return {x: it.x, y: it.y, w: it.w, h: it.h, a: it.a, iw: it.im.w, ih: it.im.h, jpg: it.im.jpg}; });
// colours present in the item's current image: [hasRed, hasBlue]
const colours = page => page.evaluate(async () => { const it = D.pages.flatMap(p => p.items).find(i => i.t === 'img'), bm = await createImageBitmap(new Blob([it.im.data])), c = new OffscreenCanvas(bm.width, bm.height), g = c.getContext('2d'); g.drawImage(bm, 0, 0); const d = g.getImageData(0, 0, bm.width, bm.height).data; let r = 0, b = 0; for (let i = 0; i < d.length; i += 4) { if (d[i] > 150 && d[i + 2] < 100) r++; if (d[i + 2] > 150 && d[i] < 100) b++; } return [r > 0, b > 0]; });

async function withImage(page, {docx = false, jpeg = false} = {}) {
  await openApp(page);
  await openFiles(page, [docx ? file('a.docx', await makeDocx({pages: 1})) : file('a.pdf', await makePdf(1))]);
  await expect(page.locator('#pageAll')).toHaveText('/ 1');
  let img = file('two.png', twoColorPng(200, 100));
  if (jpeg) img = {name: 'two.jpg', mimeType: 'image/jpeg', buffer: Buffer.from(await page.evaluate(async b64 => { const bm = await createImageBitmap(new Blob([Uint8Array.from(atob(b64), c => c.charCodeAt(0))], {type: 'image/png'})), c = new OffscreenCanvas(bm.width, bm.height); c.getContext('2d').drawImage(bm, 0, 0); return [...new Uint8Array(await (await c.convertToBlob({type: 'image/jpeg', quality: .95})).arrayBuffer())]; }, img.buffer.toString('base64')))};
  await openFiles(page, [img], '#bImg');
  await expect(page.locator('#pages .it.sel')).toHaveCount(1);
}
// crop to the left half by dragging the right-hand corners of the crop frame to the middle
async function cropLeftHalf(page, confirm = '#cOk') {
  const n = await page.evaluate(() => D.undo.length);
  await page.locator('#itembar [data-i=crop]').click();
  await expect(page.locator('#dCrop')).toBeVisible();
  const img = await page.locator('#cropImg').boundingBox(), ne = await page.locator('#cropRect i.ne').boundingBox();
  await page.mouse.move(ne.x + ne.width / 2, ne.y + ne.height / 2); await page.mouse.down();
  await page.mouse.move(ne.x + ne.width / 2 - img.width / 2, ne.y + ne.height / 2, {steps: 6}); await page.mouse.up(); // 角从右边拖到中线
  await page.locator(confirm).click();
  await expect(page.locator('#dCrop')).toBeHidden();
  if (confirm === '#cOk') await expect.poll(() => page.evaluate(() => D.undo.length)).toBe(n + 1); // 裁剪是异步生成新图片
}

test('裁剪左半：宽度减半、位置不变、只剩红色，可以撤销', async ({page}) => {
  await withImage(page);
  const before = await item(page);
  await cropLeftHalf(page);
  const after = await item(page);
  expect(after.iw).toBe(100); expect(after.ih).toBe(100);
  expect(after.w).toBeCloseTo(before.w / 2, 0); expect(after.h).toBeCloseTo(before.h, 1);
  expect(after.x).toBeCloseTo(before.x, 1); expect(after.y).toBeCloseTo(before.y, 1);
  expect(await colours(page)).toEqual([true, false]);
  await page.keyboard.press('Control+z');
  expect((await item(page)).iw).toBe(200);
});

test('取消裁剪：图片不变', async ({page}) => {
  await withImage(page);
  const before = await item(page);
  await cropLeftHalf(page, '#cNo');
  expect(await item(page)).toEqual(before);
});

test('转过 90° 的图片裁左半：留下的部分在原位置', async ({page}) => {
  await withImage(page);
  await page.locator('#itembar [data-i=rot]').click();
  const before = await item(page);
  expect(before.a).toBe(90);
  await cropLeftHalf(page);
  const after = await item(page); // 图片左半转 90° 后在上面
  expect(after.x).toBeCloseTo(before.x, 1); expect(after.y).toBeCloseTo(before.y, 1);
  expect(after.w).toBeCloseTo(before.w, 1); expect(after.h).toBeCloseTo(before.h / 2, 0);
});

test('JPEG 照片裁剪后仍是 JPEG', async ({page}) => {
  await withImage(page, {jpeg: true});
  await cropLeftHalf(page);
  const after = await item(page);
  expect(after.jpg).toBe(true); expect(after.iw).toBe(100);
});

test('Word 模式裁剪后存 Word：图片是裁剪后的尺寸', async ({page}) => {
  await withImage(page, {docx: true});
  await cropLeftHalf(page);
  const d = await download(page, async () => { await page.locator('#mSave summary').click(); await page.locator('#mSave [data-sv=docx]').click(); });
  const png = await (await JSZip.loadAsync(d.buffer)).file('word/media/ode1.png').async('nodebuffer');
  expect(png.readUInt32BE(16)).toBe(100); expect(png.readUInt32BE(20)).toBe(100);
});

test('一打开就在图上拖：直接框出新的裁剪范围', async ({page}) => {
  await withImage(page);
  const n = await page.evaluate(() => D.undo.length);
  await page.locator('#itembar [data-i=crop]').click();
  const img = await page.locator('#cropImg').boundingBox(); // 200×100，显示也是 200×100
  await page.mouse.move(img.x + 20, img.y + 10); await page.mouse.down();
  await page.mouse.move(img.x + 80, img.y + 60, {steps: 5}); await page.mouse.up();
  await page.locator('#cOk').click();
  await expect.poll(() => page.evaluate(() => D.undo.length)).toBe(n + 1);
  const after = await item(page);
  expect([after.iw, after.ih]).toEqual([60, 50]);
});

test('画好框按回车：等于点确定', async ({page}) => {
  await withImage(page);
  const n = await page.evaluate(() => D.undo.length);
  await page.locator('#itembar [data-i=crop]').click();
  const img = await page.locator('#cropImg').boundingBox();
  await page.mouse.move(img.x + 20, img.y + 10); await page.mouse.down();
  await page.mouse.move(img.x + 80, img.y + 60, {steps: 5}); await page.mouse.up();
  await page.keyboard.press('Enter');
  await expect(page.locator('#dCrop')).toBeHidden();
  await expect.poll(() => page.evaluate(() => D.undo.length)).toBe(n + 1);
  expect([(await item(page)).iw, (await item(page)).ih]).toEqual([60, 50]);
});
