/* ---------- Word (.docx) ---------- */
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const isDocx = f => /\.docx$/i.test(f.name) || f.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
let docxSeq = 0;
const BAD_DOCX = '这个 Word 文件已加密或已损坏，请在 Word 里另存为普通 .docx';
async function loadDocx(bytes) { let zip; try { zip = await JSZip.loadAsync(bytes); } catch { throw Error(BAD_DOCX); } const f = zip.file('word/document.xml'); if (!f) throw Error(BAD_DOCX); const xml = new DOMParser().parseFromString(await f.async('string'), 'application/xml'); if (!xml.getElementsByTagNameNS(W_NS, 'body')[0]) throw Error(BAD_DOCX); return {zip, xml}; }
// 可作锚点的段落：正文里的所有段落，包括表格单元格里的；文本框、图形里的除外
const ancestors = (p, body) => { const out = []; for (let e = p.parentElement; e && e !== body; e = e.parentElement) out.push(e.localName); return out; };
function bodyParas(xml) { const body = xml.getElementsByTagNameNS(W_NS, 'body')[0]; return [...body.getElementsByTagNameNS(W_NS, 'p')].filter(p => !ancestors(p, body).some(a => ['txbxContent', 'drawing', 'pict', 'object'].includes(a))); }
const inCell = (p, xml) => ancestors(p, xml.getElementsByTagNameNS(W_NS, 'body')[0]).includes('tc');
// 段落开头（任何文字之前）就是 Word 的分页缓存标记：这个段落真正从新的一页开始。
// 注意 <w:br w:type="page"/> 不一样：Word 把含分页符的段落算在分页符之前那一页。
function startsNewPage(p) { for (const e of p.getElementsByTagName('*')) { if (e.localName === 't' && e.textContent) return false; if (e.localName === 'lastRenderedPageBreak') return true; } return false; }

// 文字对齐网格（中文 Word 常见，一格通常 15.6pt）。每段返回 {pitch: 所在节的行网格 pt（0=没有）, rule, line, snap}；
// 行距按 段落 → 样式链 → 默认 的顺序取第一个写了的值。
const kid = (e, name) => e && [...e.children].find(c => c.localName === name), at = (e, a) => e?.getAttributeNS(W_NS, a) || null;
// 段落用到的样式，从近到远：段落样式（没写就是默认段落样式）→ basedOn …
function styleChain(styles) {
  const byId = new Map([...(styles?.getElementsByTagNameNS(W_NS, 'style') || [])].map(e => [at(e, 'styleId'), e]));
  const normal = [...byId.values()].find(e => at(e, 'type') === 'paragraph' && ['1', 'true'].includes(at(e, 'default')));
  return p => { const out = [], id = at(kid(kid(p, 'pPr'), 'pStyle'), 'val'); for (let st = id ? byId.get(id) : normal, i = 0; st && i < 20; i++) { out.push(st); st = byId.get(at(kid(st, 'basedOn'), 'val')); } return out; };
}
function gridRules(xml, styles, paras) {
  const chainOf = styleChain(styles), defPPr = kid(kid(kid(styles?.documentElement, 'docDefaults'), 'pPrDefault'), 'pPr');
  const sects = [...xml.getElementsByTagNameNS(W_NS, 'sectPr')].filter(e => ['pPr', 'body'].includes(e.parentElement.localName));
  const pitchOf = sp => { const g = kid(sp, 'docGrid'); return ['lines', 'linesAndChars', 'snapToChars'].includes(at(g, 'type')) ? (+at(g, 'linePitch') || 0) / 20 : 0; };
  return paras.map(p => {
    const sp = sects.find(e => p.contains(e) || p.compareDocumentPosition(e) & Node.DOCUMENT_POSITION_FOLLOWING), chain = [kid(p, 'pPr'), ...chainOf(p).map(st => kid(st, 'pPr')), defPPr];
    const first = (name, a) => { for (const pp of chain) { const v = at(kid(pp, name), a); if (v != null) return v; } return null; };
    return {pitch: pitchOf(sp), rule: first('spacing', 'lineRule') || 'auto', line: +(first('spacing', 'line') || 240), snap: !['0', 'false', 'off'].includes(first('snapToGrid', 'val'))};
  });
}
// 按 Word 的规则（在 Word 里实测）把对齐网格的段落撑到整格：单倍/多倍取 max(倍数×格, 自然行高向上取整到整格)，
// 最小值取 max(设定值, 同上)，固定值就是设定值。自然行高按 1.3×字号（宋体在 Word 里的单倍行高）。
// 浏览器里一行混着不同字号会比行高更高：段落字号设成最大的那个（各段文字先固定住自己的字号），里面的文字不再撑行高。
function snapToGrid(p, g) {
  if (!g?.pitch || (!g.snap && g.rule !== 'exact')) return;
  const kids = [...p.querySelectorAll('*')], f = Math.max(...[p, ...kids.filter(e => e.localName === 'span' && e.textContent)].map(e => parseFloat(getComputedStyle(e).fontSize) * .75));
  const one = Math.ceil(1.3 * f / g.pitch - .01) * g.pitch, L = g.rule === 'exact' ? g.line / 20 : Math.max(g.rule === 'atLeast' ? g.line / 20 : g.line / 240 * g.pitch, one);
  for (const e of kids) { if (!e.style.fontSize) e.style.fontSize = getComputedStyle(e).fontSize; e.style.lineHeight = '0'; }
  p.style.fontSize = f + 'pt'; p.style.lineHeight = L + 'pt';
}

// 只改显示用的副本，让字体和 Word 一样：
// 1. 没写段落样式的段落补上默认段落样式：docx-preview 只把默认样式的字体给段落本身、不给里面的文字，文字会退回文档默认字体（字宽不同、折行就不同）。
// 2. 写了 hint=eastAsia 的文字里，空格用中文字体（Word 这样排：四号宋体的空格 7pt，Times 只有 3.5pt）。
async function fixFonts(zip, xml, styles, paras) {
  // 主题里的中文字体：ea 常常是空的，这时 Word 用简体中文（Hans）那一项
  const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main', th = await zip.file('word/theme/theme1.xml')?.async('string'), themeEa = {};
  if (th) { const t = new DOMParser().parseFromString(th, 'application/xml'); for (const k of ['minor', 'major']) { const f = t.getElementsByTagNameNS(A_NS, k + 'Font')[0]; if (f) themeEa[k + 'EastAsia'] = f.getElementsByTagNameNS(A_NS, 'ea')[0]?.getAttribute('typeface') || [...f.getElementsByTagNameNS(A_NS, 'font')].find(e => e.getAttribute('script') === 'Hans')?.getAttribute('typeface') || ''; } }
  const normal = [...(styles?.getElementsByTagNameNS(W_NS, 'style') || [])].find(e => at(e, 'type') === 'paragraph' && ['1', 'true'].includes(at(e, 'default')));
  if (normal) for (const p of paras) if (!at(kid(kid(p, 'pPr'), 'pStyle'), 'val')) {
    let pPr = kid(p, 'pPr'); if (!pPr) { pPr = xml.createElementNS(W_NS, 'w:pPr'); p.prepend(pPr); }
    const ps = kid(pPr, 'pStyle') || pPr.insertBefore(xml.createElementNS(W_NS, 'w:pStyle'), pPr.firstChild); ps.setAttributeNS(W_NS, 'w:val', at(normal, 'styleId'));
  }
  const chainOf = styleChain(styles), defR = kid(kid(kid(styles?.documentElement, 'docDefaults'), 'rPrDefault'), 'rPr');
  for (const p of paras) for (const r of [...p.getElementsByTagNameNS(W_NS, 'r')]) {
    const rPr = kid(r, 'rPr'), rf = kid(rPr, 'rFonts'), ts = [...r.children].filter(c => c !== rPr);
    if (at(rf, 'hint') !== 'eastAsia' || !ts.length || ts.some(c => c.localName !== 't')) continue;
    const text = ts.map(t => t.textContent).join(''), parts = text.split(/( +)/).filter(Boolean); if (!/ /.test(text)) continue;
    // 中文字体：最近一处写的 eastAsia（主题字体按主题换成具体字体名）
    const ea = [rPr, ...chainOf(p).map(st => kid(st, 'rPr')), defR].map(e => kid(e, 'rFonts')).map(f => themeEa[at(f, 'eastAsiaTheme')] || at(f, 'eastAsia')).find(Boolean); if (!ea) continue;
    r.replaceWith(...parts.map(t => { const n = xml.createElementNS(W_NS, 'w:r'), np = rPr.cloneNode(true), e = xml.createElementNS(W_NS, 'w:t'); if (t[0] === ' ') { const f = kid(np, 'rFonts'); for (const a of ['asciiTheme', 'hAnsiTheme']) f.removeAttributeNS(W_NS, a); f.setAttributeNS(W_NS, 'w:ascii', ea); f.setAttributeNS(W_NS, 'w:hAnsi', ea); } e.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); e.textContent = t; n.append(np, e); return n; }));
  }
}

// Copy of the docx where every paragraph (see bodyParas) starts with a bookmark "<tag>_<n>".
// docx-preview renders a bookmark as <span id=name>, which tells us where paragraph n landed on screen.
async function taggedCopy(bytes, tag) {
  const {zip, xml} = await loadDocx(bytes), paras = bodyParas(xml), stylesXml = await zip.file('word/styles.xml')?.async('string'), styles = stylesXml && new DOMParser().parseFromString(stylesXml, 'application/xml');
  const grid = gridRules(xml, styles, paras); await fixFonts(zip, xml, styles, paras);
  paras.forEach((p, n) => {
    // 空段落：docx-preview 几乎不给高度，Word 会留一行。补一个零宽字符（用段落标记的字号），只影响预览。
    if (![...p.getElementsByTagName('*')].some(e => (e.localName === 't' && e.textContent) || ['drawing', 'pict', 'object', 'br', 'tab', 'sym', 'lastRenderedPageBreak'].includes(e.localName))) { const r = xml.createElementNS(W_NS, 'w:r'), mark = [...p.children].find(c => c.localName === 'pPr')?.getElementsByTagNameNS(W_NS, 'rPr')[0], t = xml.createElementNS(W_NS, 'w:t'); if (mark) r.append(mark.cloneNode(true)); t.textContent = '​'; r.append(t); p.append(r); }
    const b = xml.createElementNS(W_NS, 'w:bookmarkStart'); b.setAttributeNS(W_NS, 'w:id', String(900000 + n)); b.setAttributeNS(W_NS, 'w:name', `${tag}_${n}`); const pPr = [...p.children].find(c => c.localName === 'pPr'); p.insertBefore(b, pPr ? pPr.nextSibling : p.firstChild); });
  zip.file('word/document.xml', new XMLSerializer().serializeToString(xml));
  const pick = f => new Set(paras.flatMap((p, n) => f(p) ? [n] : []));
  return {bytes: await zip.generateAsync({type: 'uint8array'}), paraCount: paras.length, starts: pick(startsNewPage), cells: pick(p => inCell(p, xml)), grid};
}

// 文档里的链接：只留站内跳转和 http/https/mailto（新窗口打开），其余（javascript: 等）一律去掉
function safeLinks(root) { for (const a of root.querySelectorAll('a[href]')) { const h = a.getAttribute('href').trim(); if (h.startsWith('#')) continue; if (/^(https?|mailto):/i.test(h)) { a.target = '_blank'; a.rel = 'noopener noreferrer'; } else a.removeAttribute('href'); } }

// Word 页面的基础字体：屏幕、测量、导出 PDF 三处用同一套，免得界面样式（13px/1.5 行高）漏进来，导致导出后文字和标注错位
const DOCX_BASE = 'font:400 16px/normal "Times New Roman",serif;font-feature-settings:normal;letter-spacing:normal;color:#000';
async function openDocx(bytes) {
  const tag = `_ode${++docxSeq}`, cls = `dx${docxSeq}`, {bytes: tagged, paraCount, starts, cells, grid} = await taggedCopy(bytes, tag);
  const host = el('div'), styleHost = el('div'); host.style.cssText = 'position:fixed;left:-99999px;top:0;' + DOCX_BASE; document.body.append(host);
  try {
    await docx.renderAsync(tagged, host, styleHost, {className: cls, inWrapper: false, ignoreLastRenderedPageBreak: false, breakPages: true, experimental: true, useBase64URL: true});
    const style = [...styleHost.querySelectorAll('style')].map(s => s.textContent).join('\n'), styleEl = el('style'); styleEl.textContent = style; document.head.append(styleEl);
    await document.fonts?.ready;
    for (const m of host.querySelectorAll(`span[id^="${tag}_"]`)) { const p = m.closest('p'); if (p) snapToGrid(p, grid[+m.id.slice(tag.length + 1)]); }
    const sections = [...host.children].filter(n => n.localName === 'section');
    if (!sections.length) throw Error('这个 Word 文件里没有可显示的内容');
    const top = (n, s) => (n.getBoundingClientRect().top - s.getBoundingClientRect().top) * .75, first = s => s.querySelector(':scope > article > *');
    const pages = sections.map((s, i) => {
      const R = s.getBoundingClientRect(), paras = [];
      for (const m of s.querySelectorAll(`span[id^="${tag}_"]`)) {
        const p = m.closest('p') || m, n = +m.id.slice(tag.length + 1); if (paras.some(q => q.n === n)) continue;
        // 段落开头是分页缓存标记：docx-preview 在本页留一个空片段，正文在下一页开头
        const head = sections[i + 1] && first(sections[i + 1]);
        if (starts.has(n) && !p.textContent.trim() && !p.nextElementSibling && head) { (head._moved ??= []).push(n); continue; }
        paras.push({n, top: top(p, s), cell: cells.has(n)});
      }
      const c = first(s); if (c?._moved) paras.unshift(...c._moved.map(n => ({n, top: top(c, s), cell: false})));
      safeLinks(s);
      return {id: uid++, kind: 'html', node: s, w: R.width * .75, h: R.height * .75, ph: parseFloat(s.style.minHeight) || 0, rot: 0, items: [], paras};
    });
    const seen = new Set(pages.flatMap(p => p.paras.map(q => q.n)));
    pages.forEach(p => p.node.remove());
    return {pages, docx: {bytes, style, styleEl, paraCount, mapped: seen.size === paraCount}};
  } finally { host.remove(); }
}

/* 标注 → 图片。返回图片数据和它在页面上的框（pt）。线条类会向外留出线宽一半的边距，免得被裁掉。 */
const PX_PER_PT = 3;
async function itemPng(it) {
  if (it.t === 'img' && !it.a) return {data: it.im.data, ext: it.im.jpg ? 'jpeg' : 'png', x: it.x, y: it.y, w: it.w, h: it.h};
  const pad = isBox(it) ? 0 : (it.width || 1.2) / 2 + 1, x = it.x - pad, y = it.y - pad, w = it.w + pad * 2, h = it.h + pad * 2, c = el('canvas');
  c.width = Math.max(1, Math.round(w * PX_PER_PT)); c.height = Math.max(1, Math.round(h * PX_PER_PT)); const g = c.getContext('2d'); g.scale(c.width / w, c.height / h);
  if (isBox(it)) { // 图片或文字：按旋转角度画进框里
    const src = it.t === 'img' ? await loadBitmap(it.im.url) : await createImageBitmap(new Blob([await textPng(it)], {type: 'image/png'})), [iw, ih] = it.a % 180 ? [it.h, it.w] : [it.w, it.h];
    g.translate(w / 2, h / 2); g.rotate(it.a * Math.PI / 180); g.drawImage(src, -iw / 2, -ih / 2, iw, ih);
  } else {
    g.translate(-x, -y); g.lineCap = g.lineJoin = 'round';
    for (const s of shapes(it)) { const path = new Path2D(toD(s.ops)); if (s.fill) { g.fillStyle = s.fill; g.fill(path); } if (s.stroke) { g.strokeStyle = s.stroke; g.lineWidth = s.lw; g.stroke(path); } }
  }
  const data = await (await toBlob(c)).arrayBuffer(); c.width = 0; return {data, ext: 'png', x, y, w, h};
}
const loadBitmap = async url => { const i = new Image(); i.src = url; await i.decode(); return i; };

/* 锚点：标注竖直中心所在的正文段落（中心上方最近的一段）；没有就用本页第一段；本页没有段落就往前找。dy 是标注顶边相对段落顶部的纵向偏移（pt），可以是负数。
   按中心而不是顶边找：签名顶边常常略高出旁边那行，按顶边会锚到上一段，而上一段在 Word 里折行不同就会跑偏。 */
function anchorFor(pages, pi, y, h = 0) {
  const p = pages[pi], q = p.paras.filter(q => q.top <= y + h / 2).at(-1) || p.paras[0];
  if (q) return q.cell ? {n: q.n, dy: y, page: true} : {n: q.n, dy: y - q.top}; // 表格里的段落：相对页面定位，不受单元格限制
  let off = y; for (let i = pi - 1; i >= 0; i--) { const r = pages[i]; if (r.paras.length) { const last = r.paras.at(-1); return {n: last.n, dy: off + r.h - last.top}; } off += r.h; }
  return null;
}

const EMU = 12700, NS_DECL = `xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`;
const anchorRun = ({rid, id, name, x, dy, w, h, z, page}) => `<w:r ${NS_DECL}><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${z}" behindDoc="0" locked="0" layoutInCell="${page ? 0 : 1}" allowOverlap="1"><wp:simplePos x="0" y="0"/>`
  + `<wp:positionH relativeFrom="page"><wp:posOffset>${Math.round(x * EMU)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${page ? 'page' : 'paragraph'}"><wp:posOffset>${Math.round(dy * EMU)}</wp:posOffset></wp:positionV>`
  + `<wp:extent cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="${name}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`
  + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
  + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

async function saveDocx(d) {
  const {zip, xml} = await loadDocx(d.docx.bytes), parse = s => new DOMParser().parseFromString(s, 'application/xml'), text = async n => zip.file(n)?.async('string'), paras = bodyParas(xml);
  const RELS = 'word/_rels/document.xml.rels', rels = parse(await text(RELS) || '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'), ct = parse(await text('[Content_Types].xml'));
  const ctTypes = {png: 'image/png', jpeg: 'image/jpeg'}, addDefault = ext => { if ([...ct.documentElement.children].some(e => e.localName === 'Default' && e.getAttribute('Extension').toLowerCase() === ext)) return; const e = ct.createElementNS(ct.documentElement.namespaceURI, 'Default'); e.setAttribute('Extension', ext); e.setAttribute('ContentType', ctTypes[ext]); ct.documentElement.prepend(e); };
  let docPr = Math.max(0, ...[...xml.getElementsByTagName('*')].filter(e => e.localName === 'docPr').map(e => +e.getAttribute('id') || 0)), n = 0, z = 251659264;
  for (const [pi, p] of d.pages.entries()) for (const it of p.items) {
    const png = await itemPng(it), a = anchorFor(d.pages, pi, png.y, png.h); if (!a) continue; // 整个文档没有段落：放不了
    while (zip.file(new RegExp(`^word/media/ode${n + 1}\\.`)).length || rels.querySelector(`[Id="rIdOde${n + 1}"]`)) n++;
    const name = `ode${++n}.${png.ext}`, rid = `rIdOde${n}`; zip.file(`word/media/${name}`, png.data); addDefault(png.ext);
    const r = rels.createElementNS(rels.documentElement.namespaceURI, 'Relationship'); r.setAttribute('Id', rid); r.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'); r.setAttribute('Target', `media/${name}`); rels.documentElement.append(r);
    const run = xml.importNode(parse(anchorRun({rid, id: ++docPr, name, x: png.x, dy: a.dy, w: png.w, h: png.h, z: z++, page: a.page})).documentElement, true), para = paras[a.n], pPr = [...para.children].find(c => c.localName === 'pPr');
    para.insertBefore(run, pPr ? pPr.nextSibling : para.firstChild);
  }
  const ser = x => new XMLSerializer().serializeToString(x).replace(/^(?!<\?xml)/, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n');
  zip.file('word/document.xml', ser(xml)); zip.file(RELS, ser(rels)); zip.file('[Content_Types].xml', ser(ct));
  return zip.generateAsync({type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}

/* ---------- Word → PDF（图片版） ---------- */
// 每个 Word 页切成若干段：正常页就是一段；没有分页标记的长页按 A4 比例切开。top/h 是 pt。
function docxSegments(d) {
  const out = [];
  d.pages.forEach((p, pi) => { const H = p.ph || p.w * 297 / 210, n = p.h > H + 1 ? Math.ceil(p.h / H - .01) : 1, h = n > 1 ? H : p.h; for (let i = 0; i < n; i++) out.push({p, pi, top: i * h, h}); });
  return out;
}
// 用 SVG foreignObject 把 docx-preview 的 HTML 画到 canvas 上。图片已是 base64，不会污染 canvas。
async function rasterSegment(d, seg, dpi = 200) {
  const s = dpi / 96, w = seg.p.w / .75, h = seg.h / .75, box = document.createElement('div');
  box.setAttribute('style', `${DOCX_BASE};width:${w}px;height:${h}px;overflow:hidden;background:#fff;transform:scale(${s});transform-origin:0 0`);
  const inner = document.createElement('div'); inner.setAttribute('style', `position:relative;top:${-seg.top / .75}px`); const st = document.createElement('style'); st.textContent = d.docx.style;
  const node = seg.p.node.cloneNode(true); node.style.margin = '0'; node.style.boxShadow = 'none'; inner.append(node); box.append(st, inner);
  const html = new XMLSerializer().serializeToString(box), W = Math.ceil(w * s), H = Math.ceil(h * s);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}"><foreignObject x="0" y="0" width="100%" height="100%">${html}</foreignObject></svg>`;
  const img = new Image(); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); await img.decode();
  const c = el('canvas'); c.width = W; c.height = H; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.drawImage(img, 0, 0);
  const blob = await toBlob(c, 'image/jpeg', .92); c.width = 0; return blob;
}
async function docxToPdf(d) {
  const out = await L.PDFDocument.create();
  for (const seg of docxSegments(d)) { const jpg = await out.embedJpg(await (await rasterSegment(d, seg)).arrayBuffer()); out.addPage([seg.p.w, seg.h]).drawImage(jpg, {x: 0, y: 0, width: seg.p.w, height: seg.h}); }
  return out.save();
}
// 生成图片版 PDF，并把标注按段分到对应页上（跨切线的放在它顶部所在的那页）
async function docxAsPdfDoc(d) {
  const segs = docxSegments(d), src = await openSource(await docxToPdf(d));
  src.pages.forEach((q, j) => { const s = segs[j]; const first = !s.top, last = segs[j + 1]?.p !== s.p; q.items = s.p.items.filter(it => (first || it.y >= s.top) && (last || it.y < s.top + s.h)).map(it => ({...it, id: uid++, y: it.y - s.top})); });
  return {name: d.name.replace(/\.[^.]+$/, '') + '.pdf', base: src, pages: src.pages, srcs: [src]};
}
async function convertToPdf(d) { const t = await docxAsPdfDoc(d); addDoc(t.name, 0, t.base); D.dirty = true; }
