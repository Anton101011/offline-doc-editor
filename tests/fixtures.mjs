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

// ---------- minimal synthetic .docx ----------
import JSZip from 'jszip';
import zlib from 'node:zlib';

export function solidPng(w, h, [r, g, b]) {
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const crc = Buffer.alloc(4); crc.writeUInt32BE(zlib.crc32(td)); return Buffer.concat([len, td, crc]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({length: w}, () => [r, g, b]).flat())]);
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array(h).fill(row)))), chunk('IEND', Buffer.alloc(0))]);
}

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
// brk: 'hard' = real page break (pageBreakBefore, Word paginates the same way); 'rendered' = only Word's cached lastRenderedPageBreak marker
const para = (text, brk = '') => `<w:p>${brk === 'hard' ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r>${brk === 'rendered' ? '<w:lastRenderedPageBreak/>' : ''}<w:t>${text}</w:t></w:r></w:p>`;
const exact = text => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const imagePara = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="762000" cy="762000"/><wp:docPr id="1" name="red"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="red.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const table = '<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="8" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
  + ['姓名', '身份证号'].map((a, i) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(a)}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('单元格' + i)}</w:tc></w:tr>`).join('') + '</w:tbl>';

/** pages: number of pages; breaks: 'hard' | 'rendered'; pageBreakMarks=false makes one long flowing document of about 3 A4 pages. */
const BR = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
/** breaks: 'hard' (pageBreakBefore) | 'rendered' (cached marker only) | 'br' (Ctrl+Enter: a paragraph holding only <w:br w:type="page"/>).
 *  tableAfterBreak: append a page break and a page holding only a table. links: add a javascript: and an https hyperlink.
 *  pgSize: [w, h] in twentieths of a point (default A4). */
export async function makeDocx({pages = 2, image = false, table: withTable = false, pageBreakMarks = true, breaks = 'hard', emptyLines = 0, tableAfterBreak = false, links = false, pgSize = [11906, 16838], grid = null, gridType = 'lines', cnLetter = false} = {}) {
  let body = emptyLines ? para('空行之前') + '<w:p/>'.repeat(emptyLines) + para('空行之后') : '';
  if (links) body += '<w:p><w:hyperlink r:id="rIdL1"><w:r><w:t>危险链接</w:t></w:r></w:hyperlink></w:p><w:p><w:hyperlink r:id="rIdL2"><w:r><w:t>官网链接</w:t></w:r></w:hyperlink></w:p>';
  // grid: [[字号pt, 行距], ...]，行距 '' | 'auto:360' | 'exact:400' | 'atLeast:300' | 'nosnap'；每段一行字，节里加 15.6pt 的行网格
  if (grid) body += grid.map(([sz, sp], i) => { const [r, v] = sp.split(':'), ppr = sp === 'nosnap' ? '<w:snapToGrid w:val="0"/>' : sp ? `<w:spacing w:line="${v}" w:lineRule="${r}"/>` : ''; return `<w:p><w:pPr>${ppr}</w:pPr><w:r><w:rPr><w:sz w:val="${sz * 2}"/></w:rPr><w:t>第${i + 1}段</w:t></w:r></w:p>`; }).join('');
  // cnLetter：像 WPS/Word 中文模板那样，正文样式用主题字体（西文 Arial），签字行用 hint=eastAsia 的空格往右推
  else if (cnLetter) body += '<w:p><w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>Latin ABC</w:t></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:hint="eastAsia"/><w:sz w:val="28"/></w:rPr><w:t xml:space="preserve">' + ' '.repeat(20) + '签字：</w:t></w:r></w:p>' + para('第3段');
  else if (pageBreakMarks) for (let n = 1; n <= pages; n++) { if (n > 1 && breaks === 'br') body += BR; for (let k = 1; k <= 3; k++) body += para(`第${n}页 第${k}段`, n > 1 && k === 1 && breaks !== 'br' ? breaks : ''); }
  else for (let i = 1; i <= 100; i++) body += exact(`长文档 第${i}行`);
  if (tableAfterBreak) body += BR + table;
  if (withTable) body += table;
  if (image) body += imagePara;
  body += `<w:sectPr><w:pgSz w:w="${pgSize[0]}" w:h="${pgSize[1]}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${grid ? `<w:docGrid${gridType ? ` w:type="${gridType}"` : ''} w:linePitch="312" w:charSpace="0"/>` : ''}</w:sectPr>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + (image ? '<Default Extension="png" ContentType="image/png"/>' : '') + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + (image ? '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' : '') + (links ? '<Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="javascript:window.__pwn=1" TargetMode="External"/><Relationship Id="rIdL2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>' : '') + '</Relationships>');
  if (image) zip.file('word/media/image1.png', solidPng(40, 40, [220, 30, 30]));
  // 网格文档带一个 styles.xml：没有它 Word 会套自己的默认段后 8pt，和真实的中文文档不一样
  if (grid) { zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults></w:styles>`); zip.file('word/_rels/document.xml.rels', (await zip.file('word/_rels/document.xml.rels').async('string')).replace('</Relationships>', '<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')); zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml').async('string')).replace('</Types>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')); }
  if (cnLetter) {
    zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="1"><w:name w:val="Normal"/><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/><w:sz w:val="21"/></w:rPr></w:style></w:styles>`);
    zip.file('word/theme/theme1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t"><a:themeElements><a:fontScheme name="t"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="宋体"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="宋体"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>');
    zip.file('word/_rels/document.xml.rels', (await zip.file('word/_rels/document.xml.rels').async('string')).replace('</Relationships>', '<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdTh" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>'));
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml').async('string')).replace('</Types>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'));
  }
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({type: 'nodebuffer'});
}

/** w×h PNG, left half red, right half blue. */
export function twoColorPng(w, h) {
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const crc = Buffer.alloc(4); crc.writeUInt32BE(zlib.crc32(td)); return Buffer.concat([len, td, crc]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({length: w}, (_, x) => x < w / 2 ? [220, 30, 30] : [30, 30, 220]).flat())]);
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array(h).fill(row)))), chunk('IEND', Buffer.alloc(0))]);
}
