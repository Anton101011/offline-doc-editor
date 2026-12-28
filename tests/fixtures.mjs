// Synthetic test documents. Never put real personal files in this repo.
import {PDFDocument, StandardFonts} from 'pdf-lib';

export async function makePdf(pages = 3) {
  const doc = await PDFDocument.create(), font = await doc.embedFont(StandardFonts.Helvetica);
  for (let i = 1; i <= pages; i++) doc.addPage([595, 842]).drawText(`Page ${i}`, {x: 72, y: 760, size: 24, font});
  return Buffer.from(await doc.save());
}

// 20x10 black PNG, used as a saved signature.
export async function tinyPngDataUrl(page) {
  return page.evaluate(() => { const c = document.createElement('canvas'); c.width = 20; c.height = 10; c.getContext('2d').fillRect(0, 0, 20, 10); return c.toDataURL(); });
}
