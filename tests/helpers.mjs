import path from 'node:path';
import {pathToFileURL} from 'node:url';
import {PDFDocument} from 'pdf-lib';

export const APP = pathToFileURL(path.resolve('dist/文档编辑器.html')).href;
const MIME = {pdf: 'application/pdf', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', png: 'image/png', doc: 'application/msword'};
export const file = (name, buffer) => ({name, buffer, mimeType: MIME[name.split('.').pop()] || 'application/octet-stream'});

export async function openApp(page) {
  const errors = [];
  page.on('pageerror', e => errors.push(e));
  await page.goto(APP);
  return errors;
}
// Goes through the real UI: click a button that opens the file chooser, then pick files.
export async function openFiles(page, files, trigger = '#bOpen') {
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.locator(trigger).click()]);
  await chooser.setFiles(files);
}
export async function download(page, action) {
  const [d] = await Promise.all([page.waitForEvent('download'), action()]);
  return {name: d.suggestedFilename(), buffer: Buffer.from(await (await d.createReadStream()).toArray().then(c => Buffer.concat(c)))};
}
export const pdfPageCount = async buf => (await PDFDocument.load(buf)).getPageCount();
