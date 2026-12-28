import {test, expect} from '@playwright/test';
import fs from 'node:fs';
import {execFileSync} from 'node:child_process';
import JSZip from 'jszip';
import {openApp, openFiles, file, download} from './helpers.mjs';
import {makeDocx, tinyPngDataUrl} from './fixtures.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// text of the body-level <w:p> that contains each <wp:anchor>, in document order
function anchorParas(xml) {
  const out = [];
  for (const m of xml.matchAll(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gs)) if (m[0].includes('wp:anchor')) out.push([...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map(t => t[1]).join(''));
  return out;
}
async function openSample(page) {
  const errors = await openApp(page), original = await makeDocx({pages: 2});
  await openFiles(page, [file('情况承诺书.docx', original)]);
  await expect(page.locator('#pageAll')).toHaveText('/ 2');
  return {errors, original};
}
const saveWord = page => download(page, async () => { await page.locator('#mSave summary').click(); await page.locator('#mSave [data-sv=docx]').click(); });

async function signNear(page, text) {
  await page.evaluate(s => localStorage.sign = s, await tinyPngDataUrl(page));
  await page.locator('#bSign').click(); await page.locator('#sLast').click();
  const it = await page.locator('#pages .it.sel').boundingBox(), target = await page.locator('#pages').getByText(text).boundingBox();
  await page.mouse.move(it.x + it.width / 2, it.y + it.height / 2); await page.mouse.down();
  await page.mouse.move(target.x + 200 + it.width / 2, target.y + 3 + it.height / 2, {steps: 6}); await page.mouse.up();
}

test('存为 Word：签名和日期写进去', async ({page}) => {
  const {errors, original} = await openSample(page);
  await signNear(page, '第1页 第2段');
  await page.locator('#bDate').click();
  const d = await saveWord(page);
  expect(d.name).toBe('情况承诺书-已编辑.docx');
  const zip = await JSZip.loadAsync(d.buffer), orig = await JSZip.loadAsync(original);
  expect(zip.file('word/media/ode1.png')).toBeTruthy();
  expect(zip.file('word/media/ode2.png')).toBeTruthy();
  expect(await zip.file('[Content_Types].xml').async('string')).toMatch(/Extension="png"/i);
  const rels = await zip.file('word/_rels/document.xml.rels').async('string');
  expect([...rels.matchAll(/Type="[^"]*\/image" Target="media\/ode\d+\.png"/g)].length).toBe(2);
  const xml = await zip.file('word/document.xml').async('string');
  expect((xml.match(/<wp:anchor /g) || []).length).toBe(2);
  expect(anchorParas(xml)[0]).toBe('第1页 第2段');
  const changed = new Set(['word/document.xml', 'word/_rels/document.xml.rels', '[Content_Types].xml']);
  for (const [name, f] of Object.entries(orig.files)) if (!f.dir && !changed.has(name)) expect(Buffer.compare(await zip.file(name).async('nodebuffer'), await orig.file(name).async('nodebuffer'))).toBe(0);
  fs.mkdirSync('tests/out', {recursive: true}); fs.writeFileSync('tests/out/signed.docx', d.buffer);
  expect(errors).toEqual([]);
});

test('第 2 页顶部的标注锚到第 2 页第 1 段', async ({page}) => {
  await openSample(page);
  await page.locator('#pageNo').fill('2'); await page.locator('#pageNo').press('Enter');
  const b = await page.locator('#pages .page').nth(1).boundingBox();
  await page.locator('[data-tool=text]').click();
  await page.mouse.click(b.x + 150, b.y + 5);
  await page.keyboard.type('顶部');
  await page.locator('#main').click({position: {x: 5, y: 5}});
  const xml = await (await JSZip.loadAsync((await saveWord(page)).buffer)).file('word/document.xml').async('string');
  expect(anchorParas(xml)).toEqual(['第2页 第1段']);
  expect(Number(/<wp:positionV relativeFrom="paragraph"><wp:posOffset>(-?\d+)</.exec(xml)[1])).toBeLessThanOrEqual(0);
});

test('Word 能正常打开存出的文件', async ({page}) => {
  await openSample(page);
  await signNear(page, '第1页 第2段');
  await page.locator('#bDate').click();
  fs.mkdirSync('tests/out', {recursive: true}); fs.writeFileSync('tests/out/word-check.docx', (await saveWord(page)).buffer);
  const out = execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', 'tests/word-open.ps1', 'tests/out/word-check.docx'], {encoding: 'utf8', timeout: 90000});
  expect(out).toMatch(/^OK shapes=2 pages=2/m);
});
