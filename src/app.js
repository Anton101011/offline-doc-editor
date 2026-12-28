
/* ---------- 基础 ---------- */
const $ = id => document.getElementById(id), $$ = s => [...document.querySelectorAll(s)];
const b64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const el = (tag, cls = '') => Object.assign(document.createElement(tag), {className: cls});
const clamp = (v, a, b) => Math.max(a, Math.min(v, b));
const L = PDFLib, N = s => L.PDFName.of(s);
const ASSETS = JSON.parse($('assets').textContent);
const workerUrl = URL.createObjectURL(new Blob([b64($('worker').textContent)], {type: 'text/javascript'}));
pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;
class CMapReaderFactory { async fetch({name}) { return {cMapData: b64(ASSETS.cmaps[name]), compressionType: 1}; } }
class StandardFontDataFactory { async fetch({filename}) { return b64(ASSETS.fonts[filename]); } }
const IS_MAC = /Mac/.test(navigator.platform);
const main = $('main');
let docs = [], D = null, uid = 1, scale = 1, tool = 'select', sel = null, mouse = null, toastTimer;
let els = new Map(), thumbs = new Map(), picked = new Set();

function toast(msg, ms = 3500) { $('toast').textContent = msg; $('toast').hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => $('toast').hidden = true, ms); }
async function busy(msg, fn) {
  toast(msg, 600000); await new Promise(r => setTimeout(r, 30));
  try { const done = await fn(); done ? toast(done) : $('toast').hidden = true; } catch (e) { console.error(e); toast('操作失败：' + e.message, 8000); }
}
function download(data, name, type = 'application/pdf') {
  const a = el('a'); a.href = URL.createObjectURL(new Blob([data], {type})); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
const stem = () => D.name.replace(/\.[^.]+$/, '');

/* ---------- 打开 ---------- */
async function openSource(bytes) {
  const port = new Worker(workerUrl), worker = new pdfjsLib.PDFWorker({port});
  const task = pdfjsLib.getDocument({data: bytes.slice(), worker, CMapReaderFactory, StandardFontDataFactory, useWorkerFetch: false, isEvalSupported: false});
  task.onPassword = (update, why) => { const p = prompt(why === 2 ? '密码不对，请重新输入' : '这个 PDF 需要密码'); p === null ? task.destroy() : update(p); };
  const src = {bytes, port, lock: ''};
  try { src.doc = await task.promise; } catch (e) { port.terminate(); throw e; }
  try { await L.PDFDocument.load(bytes, {updateMetadata: false}); }
  catch (e) { src.lock = /encrypt/i.test(e.message) ? '这个 PDF 已加密，只能阅读和搜索' : '这个 PDF 结构特殊，只能阅读和搜索'; }
  src.pages = await Promise.all(Array.from({length: src.doc.numPages}, async (_, idx) => {
    const page = await src.doc.getPage(idx + 1), view = page.getViewport({scale: 1});
    return {id: uid++, kind: 'pdf', src, idx, page, view, w: view.width, h: view.height, rot: 0, items: []};
  }));
  src.doc.annotationStorage.onSetModified = () => { const d = docs.find(d => d.pages.some(p => p.src === src)); if (d) d.dirty = true; };
  return src;
}
const isPdf = f => f.type === 'application/pdf' || /\.pdf$/i.test(f.name), isImg = f => f.type.startsWith('image/');
async function imagesToPdf(files) {
  const out = await L.PDFDocument.create();
  for (const f of files) { const im = await loadImage(f), w = 595, h = w * im.h / im.w; out.addPage([w, h]).drawImage(await embed(out, im), {x: 0, y: 0, width: w, height: h}); }
  return out.save();
}
async function openFiles(files) {
  const pdfs = files.filter(isPdf), imgs = files.filter(isImg), words = files.filter(isDocx);
  if (!pdfs.length && !imgs.length && !words.length) return toast(files.some(f => /\.(doc|wps|odt)$/i.test(f.name)) ? '不支持这种格式，请先在 Word/WPS 里另存为 .docx' : '只支持 PDF 和图片');
  await busy('正在打开…', async () => {
    for (const f of pdfs) addDoc(f.name, f.size, await openSource(new Uint8Array(await f.arrayBuffer())));
    for (const f of words) addWordDoc(f.name, f.size, await openDocx(new Uint8Array(await f.arrayBuffer())));
    if (imgs.length) { addDoc(imgs[0].name.replace(/\.\w+$/, '') + '.pdf', 0, await openSource(await imagesToPdf(imgs))); D.dirty = true; }
    return D.base?.lock;
  });
}
function addWordDoc(name, size, r) { const d = {name, key: 'pos:' + name + size, type: 'docx', base: null, docx: r.docx, pages: r.pages, srcs: [], undo: [], redo: [], dirty: false}; docs.push(d); showDoc(d); }
const WORD_OFF = '[data-tool=redact],[data-x=split],[data-x=images],[data-x=text],#bMark,#pageOps button';
function applyMode(d) { const w = d?.type === 'docx'; $('docxNote').hidden = !w; $('bSave').hidden = w; $('mSave').hidden = !w; $$(WORD_OFF).forEach(b => { b.dataset.t0 ??= b.title; b.disabled = w || (b.classList.contains('need') && !d); b.title = w ? '转成 PDF 后可用' : b.dataset.t0; }); }
function addDoc(name, size, src) { const d = {name, key: 'pos:' + name + size, type: 'pdf', base: src, pages: src.pages, srcs: [src], undo: [], redo: [], dirty: false}; docs.push(d); showDoc(d); }
function showDoc(d) {
  leaveDoc(); D = d; sel = null; picked.clear(); setTool('select'); closeFind();
  $('empty').hidden = !!d; $('side').hidden = !d || $('bSide').dataset.off === '1'; $('toolbar').hidden = !d; $$('.need').forEach(b => b.disabled = !d); applyMode(d);
  if (d) { if (!d.scale) d.scale = Math.min(fitScale(), 1.6); applyScale(d.scale); }
  refresh(); drawTabs(); drawOutline();
  if (d) { let pos = d.pos; try { pos ??= JSON.parse(localStorage[d.key] || 'null'); } catch {} const p = pos && d.pages[pos[0]]; p ? goTo(p, pos[1]) : main.scrollTop = 0; }
  onScroll();
}
function leaveDoc() {
  if (D) { const p = curPage(); if (p) { const r = els.get(p.id).el.getBoundingClientRect(); D.pos = [D.pages.indexOf(p), clamp((main.getBoundingClientRect().top - r.top) / r.height, 0, 1)]; try { localStorage[D.key] = JSON.stringify(D.pos); } catch {} } }
  for (const e of els.values()) drop(e); for (const t of thumbs.values()) drop(t);
  els.clear(); thumbs.clear(); $('pages').replaceChildren(); $('thumbs').replaceChildren();
}
function closeDoc(d) {
  if (d.dirty && !confirm(`「${d.name}」还没保存，确定关闭？`)) return;
  const i = docs.indexOf(d); if (d === D) leaveDoc(), D = null;
  docs.splice(i, 1); d.docx?.styleEl.remove(); d.srcs.forEach(s => { s.doc.destroy(); s.port.terminate(); });
  if (!D) showDoc(docs[Math.min(i, docs.length - 1)] || null); else drawTabs();
}
function drawTabs() {
  $('tabs').replaceChildren(...docs.map(d => {
    const t = el('div', 'tab' + (d === D ? ' on' : '')), s = el('span'), x = el('button');
    s.textContent = d.name; s.title = d.name; s.onclick = () => d !== D && showDoc(d); x.textContent = '✕'; x.title = '关闭'; x.onclick = () => closeDoc(d); t.append(s, x); return t;
  }));
}

/* ---------- 编辑历史 ---------- */
const snap = () => D.pages.map(p => ({...p, items: p.items.map(i => ({...i}))}));
function locked() { const s = D.pages.map(p => p.src).find(s => s?.lock); if (s) toast(s.lock); return !!s; }
function pushUndo(s) { D.undo.push(s); if (D.undo.length > 100) D.undo.shift(); D.redo = []; D.dirty = true; }
function mutate(fn) { if (locked()) return false; const s = snap(); fn(); pushUndo(s); refresh(); return true; }
function travel(from, to) { if (!D[from].length) return; D[to].push(snap()); D.pages = D[from].pop(); D.dirty = true; sel = null; refresh(); if (findState.q) runFind(); }
const pageOf = it => D.pages.find(p => p.items.some(i => i.id === it.id));
const selItem = () => { for (const p of D?.pages || []) for (const it of p.items) if (it.id === sel) return it; };

/* ---------- 页面渲染 ---------- */
const turned = p => p.rot % 180 !== 0, visW = p => turned(p) ? p.h : p.w, visH = p => turned(p) ? p.w : p.h;
const px = n => `calc(${n}px * var(--scale-factor))`;
function makeEl(p) { const e = {el: el('div', 'page'), sheet: el('div', 'sheet'), layer: el('div', 'layer'), id: p.id, gen: 0}; e.sheet.append(e.layer); e.el.append(e.sheet); e.el.dataset.id = p.id; return e; }
function place(e, p) {
  e.el.style.width = px(visW(p)); e.el.style.height = px(visH(p));
  Object.assign(e.sheet.style, {width: px(p.w), height: px(p.h), transform: `rotate(${p.rot}deg)`, left: px(p.rot === 90 ? p.h : p.rot === 180 ? p.w : 0), top: px(p.rot === 180 ? p.h : p.rot === 270 ? p.w : 0)});
  if (p.items.length || e.layer.childElementCount) e.layer.replaceChildren(...p.items.map(it => itemEl(it)));
}
const byId = id => D?.pages.find(p => p.id === id);
const watch = new IntersectionObserver(es => es.forEach(x => { const e = els.get(+x.target.dataset.id); if (!e) return; e.near = x.isIntersecting; e.near ? paint(e) : drop(e); }), {root: main, rootMargin: '800px'});
const watchT = new IntersectionObserver(es => es.forEach(x => { const e = thumbs.get(+x.target.dataset.id); if (!e) return; e.near = x.isIntersecting; e.near ? paint(e, true) : drop(e); }), {root: $('thumbs'), rootMargin: '400px'});
function drop(e) { e.gen++; e.task?.cancel(); e.task = null; if (e.canvas) { e.canvas.width = 0; e.canvas.remove(); e.canvas = null; } e.at = 0; e.text?.div.remove(); e.text = null; e.annot?.remove(); e.annot = null; e.html?.remove(); e.html = null; }
async function paint(e, thumb) {
  const p = byId(e.id); if (!p) return; if (p.kind === 'html') return paintHtml(e, p, thumb);
  let s = (thumb ? 120 / visW(p) : scale) * Math.max(devicePixelRatio, thumb ? 1 : 1.5);
  s = Math.min(s, Math.sqrt(24e6 / (p.w * p.h)), 8000 / Math.max(p.w, p.h));
  if (e.at === s) return;
  e.task?.cancel(); const gen = ++e.gen; e.at = s;
  const viewport = p.page.getViewport({scale: s}), c = el('canvas'); c.width = Math.ceil(viewport.width); c.height = Math.ceil(viewport.height);
  const task = e.task = p.page.render({canvasContext: c.getContext('2d'), viewport, annotationMode: thumb ? 1 : 2});
  try {
    await task.promise; if (gen !== e.gen) return;
    if (e.canvas) { e.canvas.width = 0; e.canvas.remove(); } e.canvas = c; e.sheet.prepend(c); e.task = null;
    if (!thumb && !e.text) await paintLayers(e, p, gen);
  } catch (err) { if (err.name !== 'RenderingCancelledException') { console.error(err); toast('页面渲染失败：' + err.message); } }
}
const textNodes = n => { const out = [], w = document.createTreeWalker(n, NodeFilter.SHOW_TEXT); while (w.nextNode()) out.push(w.currentNode); return out; };
function paintHtml(e, p, thumb) { // Word 页：直接放 docx-preview 生成的 HTML，按比例缩放
  if (e.html) return; const w = el('div', 'docxPage'); w.style.cssText = DOCX_BASE; w.style.width = p.w / .75 + 'px'; w.style.height = p.h / .75 + 'px'; w.append(thumb ? p.node.cloneNode(true) : p.node); e.html = w; e.sheet.prepend(w);
  if (!thumb) { e.text = {div: p.node, textDivs: textNodes(p.node).map(firstChild => ({firstChild}))}; paintFind(); }
}
async function paintLayers(e, p, gen) {
  const content = await p.page.getTextContent(), annots = await p.page.getAnnotations(); if (gen !== e.gen || e.text) return;
  const div = el('div', 'textLayer'), end = el('div', 'endOfContent'), textDivs = [];
  e.text = {div, textDivs}; e.sheet.insertBefore(div, e.layer);
  await pdfjsLib.renderTextLayer({textContentSource: content, container: div, viewport: p.page.getViewport({scale}), textDivs}).promise; div.append(end);
  div.onpointerdown = () => end.classList.add('active');
  if (gen !== e.gen) return;
  if (annots.length) {
    const a = e.annot = el('div', 'annotationLayer'); e.sheet.insertBefore(a, e.layer);
    await new pdfjsLib.AnnotationLayer({div: a, page: p.page, viewport: p.view.clone({dontFlip: true})}).render({annotations: annots, renderForms: !p.src.lock, linkService: linkService(p.src), annotationStorage: p.src.doc.annotationStorage, downloadManager: {openOrDownloadData: (_, d, n) => download(d, n, 'application/octet-stream')}});
  }
  paintFind();
}
addEventListener('pointerup', () => $$('.endOfContent.active').forEach(e => e.classList.remove('active')));
const linkService = src => ({externalLinkEnabled: true, getDestinationHash: () => '#', getAnchorUrl: () => '#', executeNamedAction: a => ({NextPage: () => step(1), PrevPage: () => step(-1), FirstPage: () => goTo(D.pages[0]), LastPage: () => goTo(D.pages.at(-1))})[a]?.(), executeSetOCGState() {},
  addLinkAttributes: (a, url) => { if (/^(https?|mailto|tel):/i.test(url)) { a.href = url; a.target = '_blank'; a.rel = 'noopener noreferrer'; } }, goToDestination: d => goDest(src, d)});
async function goDest(src, dest) {
  if (typeof dest === 'string') dest = await src.doc.getDestination(dest); if (!dest) return;
  const i = typeof dest[0] === 'object' ? await src.doc.getPageIndex(dest[0]) : dest[0];
  const p = D.pages.find(p => p.src === src && p.idx === i); if (!p) return toast('目标页已被删除');
  let f = 0; if (dest[1]?.name === 'XYZ' && dest[3] != null && !p.rot) f = clamp(p.view.convertToViewportPoint(dest[2] || 0, dest[3])[1] / p.h, 0, 1);
  goTo(p, f);
}
function refresh() {
  const pages = D?.pages || [], live = new Set(pages.map(p => p.id));
  for (const [map, w] of [[els, watch], [thumbs, watchT]]) for (const [id, e] of map) if (!live.has(id)) { w.unobserve(e.el); drop(e); (e.box || e.el).remove(); map.delete(id); }
  picked.forEach(id => live.has(id) || picked.delete(id));
  pages.forEach((p, i) => {
    let e = els.get(p.id); if (!e) { e = makeEl(p); els.set(p.id, e); watch.observe(e.el); } place(e, p);
    if ($('pages').children[i] !== e.el) $('pages').insertBefore(e.el, $('pages').children[i] || null);
    let t = thumbs.get(p.id); if (!t) { t = makeEl(p); t.box = el('div', 'thumb'); t.no = el('div'); t.box.append(t.el, t.no); t.box.draggable = true; t.box.dataset.id = p.id; thumbs.set(p.id, t); watchT.observe(t.el); }
    t.box.style.setProperty('--scale-factor', 120 / visW(p)); place(t, p); t.no.textContent = i + 1; t.box.classList.toggle('pick', picked.has(p.id));
    if ($('thumbs').children[i] !== t.box) $('thumbs').insertBefore(t.box, $('thumbs').children[i] || null);
  });
  $('pageAll').textContent = '/ ' + pages.length; $('bUndo').disabled = !D?.undo.length; $('bRedo').disabled = !D?.redo.length;
  showSel(); onScroll();
}

/* ---------- 导航与缩放 ---------- */
function curPage() {
  const mid = main.getBoundingClientRect().top + main.clientHeight * .4; let best, bd = 1e9;
  for (const p of D?.pages || []) { const r = els.get(p.id)?.el.getBoundingClientRect(); if (!r) continue; const d = Math.max(r.top - mid, mid - r.bottom, 0); if (d < bd) { bd = d; best = p; } if (r.top > mid) break; }
  return best;
}
function goTo(p, f = 0) { const r = els.get(p.id).el.getBoundingClientRect(); main.scrollTop += r.top - main.getBoundingClientRect().top - (f ? 0 : 12) + f * r.height; }
function step(n) { const i = D.pages.indexOf(curPage()) + n; if (D.pages[i]) goTo(D.pages[i]); }
let lastCur;
function onScroll() {
  const p = curPage(); if (!p) return; if (document.activeElement !== $('pageNo')) $('pageNo').value = D.pages.indexOf(p) + 1;
  if (p.id !== lastCur) { thumbs.get(lastCur)?.box.classList.remove('cur'); lastCur = p.id; const b = thumbs.get(p.id).box; b.classList.add('cur'); const t = $('thumbs'), r = b.getBoundingClientRect(), R = t.getBoundingClientRect(); if (r.top < R.top || r.bottom > R.bottom) t.scrollTop += r.top - R.top - 60; }
  $('selbar').hidden = true; placeItembar();
}
main.addEventListener('scroll', onScroll);
const fitScale = () => clamp((main.clientWidth - 40) / D.pages.reduce((m, p) => Math.max(m, visW(p)), 1), .1, 6);
let zt;
function applyScale(s) { scale = D.scale = s; $('pages').style.setProperty('--scale-factor', s); $('zoom').textContent = Math.round(s * 100) + '%'; clearTimeout(zt); zt = setTimeout(() => els.forEach(e => e.near && paint(e)), 180); }
function setScale(s, x, y) {
  const R = main.getBoundingClientRect(); x ??= R.left + R.width / 2; y ??= R.top + R.height / 2;
  const p = pageAt(x, y) || curPage(), e = els.get(p.id).el, a = e.getBoundingClientRect(), u = (x - a.left) / a.width, v = (y - a.top) / a.height;
  applyScale(clamp(s, .1, 6)); const b = e.getBoundingClientRect(); main.scrollTop += b.top + v * b.height - y; main.scrollLeft += b.left + u * b.width - x; placeItembar();
}
main.addEventListener('wheel', e => { if ((e.ctrlKey || e.metaKey) && D) { e.preventDefault(); setScale(scale * Math.exp(-clamp(e.deltaY, -50, 50) / 120), e.clientX, e.clientY); } }, {passive: false});
$('pageNo').onchange = e => { const p = D.pages[clamp(parseInt(e.target.value) || 1, 1, D.pages.length) - 1]; e.target.blur(); goTo(p); onScroll(); };
async function drawOutline() {
  const d = D; $('outline').replaceChildren(); if (!d) return; if (!d.base) return $('outline').textContent = '这个文件没有目录'; const tree = await d.base.doc.getOutline(); if (d !== D) return;
  const add = (list, depth) => list.forEach(n => { const b = el('button'); b.textContent = b.title = n.title; b.style.paddingLeft = 6 + depth * 12 + 'px'; b.onclick = () => n.dest && goDest(d.base, n.dest); $('outline').append(b); add(n.items, depth + 1); });
  tree?.length ? add(tree, 0) : $('outline').textContent = '这个 PDF 没有目录';
}

/* ---------- 坐标 ---------- */
const pageAt = (x, y) => { const id = document.elementsFromPoint(x, y).find(n => n.parentElement?.id === 'pages')?.dataset.id; return id && byId(+id); };
function toPage(p, cx, cy) { const r = els.get(p.id).el.getBoundingClientRect(), u = (cx - r.left) / scale, v = (cy - r.top) / scale; return p.rot === 90 ? [v, p.h - u] : p.rot === 180 ? [p.w - u, p.h - v] : p.rot === 270 ? [p.w - v, u] : [u, v]; }

/* ---------- 标注对象：所有对象都是页面坐标里的一个框 ---------- */
const isBox = it => it.t === 'img' || it.t === 'txt', isFlat = it => ['hl', 'ul', 'st'].includes(it.t) || it.bg;
const FONT = '"PingFang SC","Microsoft YaHei",Arial,sans-serif', mctx = el('canvas').getContext('2d');
function measure(it) { mctx.font = `400 ${it.size * 4}px ${FONT}`; const ls = it.text.split('\n'); const w = Math.max(it.size * .6, ...ls.map(l => mctx.measureText(l).width / 4)) + 1, h = ls.length * it.size * 1.3; [it.w, it.h] = it.a % 180 ? [h, w] : [w, h]; }
function shapes(it) { // 返回屏幕和导出共用的矢量描述
  const {x, y, w, h, color, width: lw} = it, X = u => x + u * w, Y = v => y + v * h, R = r => [['M', X(r[0]), Y(r[1])], ['L', X(r[2]), Y(r[1])], ['L', X(r[2]), Y(r[3])], ['L', X(r[0]), Y(r[3])], ['Z']];
  const poly = pts => pts.length === 1 ? [['M', X(pts[0][0]), Y(pts[0][1])], ['L', X(pts[0][0]) + .01, Y(pts[0][1])]] : pts.map((q, i) => [i ? 'L' : 'M', X(q[0]), Y(q[1])]);
  switch (it.t) {
    case 'ink': return [{ops: poly(it.pts), stroke: color, lw}];
    case 'rect': return [{ops: R([0, 0, 1, 1]), stroke: color, lw}];
    case 'white': return [{ops: R([0, 0, 1, 1]), fill: '#ffffff'}];
    case 'redact': return [{ops: R([0, 0, 1, 1]), fill: '#000000'}];
    case 'ellipse': { const k = .2761; return [{stroke: color, lw, ops: [['M', X(1), Y(.5)], ['C', X(1), Y(.5 + k), X(.5 + k), Y(1), X(.5), Y(1)], ['C', X(.5 - k), Y(1), X(0), Y(.5 + k), X(0), Y(.5)], ['C', X(0), Y(.5 - k), X(.5 - k), Y(0), X(.5), Y(0)], ['C', X(.5 + k), Y(0), X(1), Y(.5 - k), X(1), Y(.5)], ['Z']]}]; }
    case 'arrow': { const [a, b, c, d] = [X(it.fx ? 1 : 0), Y(it.fy ? 1 : 0), X(it.fx ? 0 : 1), Y(it.fy ? 0 : 1)], t = Math.atan2(d - b, c - a), n = 6 + lw * 3; return [{stroke: color, lw, ops: [['M', a, b], ['L', c, d], ['M', c - n * Math.cos(t - .5), d - n * Math.sin(t - .5)], ['L', c, d], ['L', c - n * Math.cos(t + .5), d - n * Math.sin(t + .5)]]}]; }
    case 'hl': return it.rects.map(r => ({ops: R(r), fill: color, mul: true}));
    case 'ul': case 'st': return it.rects.map(r => { const v = it.upright ? (it.t === 'ul' ? r[3] : (r[1] + r[3]) / 2) : 0; return {ops: [['M', X(r[0]), Y(v)], ['L', X(r[2]), Y(v)]], stroke: color, lw: 1.2}; });
  }
}
const toD = (ops, m = (x, y) => [x, y]) => ops.map(([c, ...a]) => { let s = c; for (let i = 0; i < a.length; i += 2) s += m(a[i], a[i + 1]).map(n => n.toFixed(3)).join(' ') + ' '; return s; }).join('');
function itemEl(it) {
  const e = el('div', 'it' + (isFlat(it) ? ' flat' : '') + (it.t === 'hl' ? ' mul' : '') + (it.id === sel ? ' sel' : '')); e.dataset.it = it.id;
  Object.assign(e.style, {left: px(it.x), top: px(it.y), width: px(it.w), height: px(it.h)});
  if (isBox(it)) {
    const n = it.t === 'img' ? el('img', 'in') : el('div', 'in txt'), [w, h] = it.a % 180 ? [it.h, it.w] : [it.w, it.h];
    Object.assign(n.style, {width: px(w), height: px(h), transform: `rotate(${it.a}deg) translate(-50%,-50%)`});
    if (it.t === 'img') { n.src = it.im.url; n.draggable = false; } else { n.textContent = it.text; n.style.fontSize = px(it.size); n.style.color = it.color; }
    e.append(n);
  } else {
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); svg.setAttribute('viewBox', `${it.x} ${it.y} ${it.w} ${it.h}`); svg.setAttribute('preserveAspectRatio', 'none');
    svg.innerHTML = shapes(it).map(s => `<path d="${toD(s.ops)}" fill="${s.fill || 'none'}" stroke="${s.stroke || 'none'}" stroke-width="${s.lw || 0}" stroke-linecap="round" stroke-linejoin="round"/>`).join(''); e.append(svg);
  }
  for (const c of ['nw', 'ne', 'sw', 'se']) e.append(el('i', c)); return e;
}
function redraw(p) { for (const m of [els, thumbs]) if (m.has(p.id)) place(m.get(p.id), p); }
const domOf = id => $('pages').querySelector(`[data-it="${id}"]`);
function showSel() { $$('#pages .it.sel').forEach(e => e.classList.remove('sel')); domOf(sel)?.classList.add('sel'); placeItembar(); }
function choose(id) { sel = id; showSel(); }
function placeItembar() {
  const it = sel && selItem(), e = it && domOf(sel), b = $('itembar'); b.hidden = !e || tool !== 'select' || !!e.querySelector('[contenteditable]'); if (b.hidden) return;
  b.querySelector('[data-i=rot]').hidden = !isBox(it); b.querySelector('[data-i=crop]').hidden = it.t !== 'img' || !!it.bg; b.querySelector('[data-i=edit]').hidden = it.t !== 'txt'; b.querySelector('[data-i=dup]').hidden = isFlat(it);
  const r = e.getBoundingClientRect(), top = main.getBoundingClientRect().top; b.style.left = clamp(r.left + r.width / 2 - b.offsetWidth / 2, 4, innerWidth - b.offsetWidth - 4) + 'px'; b.style.top = clamp(r.bottom + 12, top + 4, innerHeight - 44) + 'px';
}
$('itembar').onclick = e => {
  const act = e.target.dataset.i, it = selItem(); if (!act || !it) return;
  if (act === 'edit') return editText(it);
  if (act === 'crop') return cropItem(it);
  mutate(() => { const p = pageOf(it);
    if (act === 'del') { p.items = p.items.filter(i => i.id !== it.id); sel = null; }
    if (act === 'dup') { const n = {...it, id: uid++, x: clamp(it.x + 12, 0, Math.max(0, p.w - it.w)), y: clamp(it.y + 12, 0, Math.max(0, p.h - it.h))}; p.items.push(n); sel = n.id; }
    if (act === 'rot') { const cx = it.x + it.w / 2, cy = it.y + it.h / 2; it.a = (it.a + 90) % 360; const f = Math.min(1, p.w / it.h, p.h / it.w); [it.w, it.h] = [it.h * f, it.w * f]; if (it.size) it.size *= f; it.x = clamp(cx - it.w / 2, 0, p.w - it.w); it.y = clamp(cy - it.h / 2, 0, p.h - it.h); } });
};

/* 图片 */
async function loadImage(file) {
  const img = new Image(); img.src = URL.createObjectURL(file); await img.decode(); let blob = file;
  if (file.type !== 'image/png') { const c = el('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight; c.getContext('2d').drawImage(img, 0, 0); blob = await toBlob(c, file.type === 'image/jpeg' ? 'image/jpeg' : 'image/png', .95); }
  return {url: img.src, w: img.naturalWidth, h: img.naturalHeight, jpg: blob.type === 'image/jpeg', data: await blob.arrayBuffer()};
}
const toBlob = (c, type = 'image/png', q) => new Promise(r => c.toBlob(r, type, q));
const embed = (out, im) => im.jpg ? out.embedJpg(im.data) : out.embedPng(im.data);
function target(at) { let p = at && pageAt(at.x, at.y); if (p) return [p, ...toPage(p, at.x, at.y)]; p = curPage(); const R = main.getBoundingClientRect(), [x, y] = toPage(p, R.left + R.width / 2, R.top + R.height / 2); return [p, clamp(x, p.w * .1, p.w * .9), clamp(y, p.h * .1, p.h * .9)]; }
async function addImage(file, at, frac = .4) {
  if (locked()) return; let im; try { im = await loadImage(file); } catch { return toast('这张图片的格式无法识别'); }
  const [p, x, y] = target(at), a = (360 - p.rot) % 360, s = Math.min(visW(p) * frac / im.w, visH(p) * frac / im.h, .75); let w = im.w * s, h = im.h * s; if (a % 180) [w, h] = [h, w];
  mutate(() => { const it = {id: uid++, t: 'img', im, a, w, h, x: clamp(x - w / 2, 0, p.w - w), y: clamp(y - h / 2, 0, p.h - h)}; p.items.push(it); sel = it.id; });
}
/* 图片裁剪：在弹窗里按图片本来的方向选框，确定后只保留框内像素（裁掉的部分不进保存的文件） */
async function cropImage(im, [x, y, w, h]) {
  const img = new Image(); img.src = im.url; await img.decode(); const c = el('canvas'); c.width = w; c.height = h; c.getContext('2d').drawImage(img, x, y, w, h, 0, 0, w, h);
  const blob = await toBlob(c, im.jpg ? 'image/jpeg' : 'image/png', .95); c.width = 0;
  return {url: URL.createObjectURL(blob), w, h, jpg: im.jpg, data: await blob.arrayBuffer()};
}
function cropBox(it, im, [x, y, w, h]) { // 裁剪后标注的框：留下部分的中心和每 pt 像素比例不变，按旋转角度换算
  const [iw, ih] = it.a % 180 ? [it.h, it.w] : [it.w, it.h], kx = iw / im.w, ky = ih / im.h, dx = (x + w / 2 - im.w / 2) * kx, dy = (y + h / 2 - im.h / 2) * ky;
  const [rx, ry] = {0: [dx, dy], 90: [-dy, dx], 180: [-dx, -dy], 270: [dy, -dx]}[it.a], nw = w * kx, nh = h * ky, [bw, bh] = it.a % 180 ? [nh, nw] : [nw, nh];
  return {x: it.x + it.w / 2 + rx - bw / 2, y: it.y + it.h / 2 + ry - bh / 2, w: bw, h: bh};
}
let crop;
const drawCrop = () => Object.assign($('cropRect').style, {left: crop.x + 'px', top: crop.y + 'px', width: crop.w + 'px', height: crop.h + 'px'});
async function cropItem(it) {
  if (locked()) return; const img = $('cropImg'); img.src = it.im.url; await img.decode(); const done = ask('dCrop');
  crop = {x: 0, y: 0, w: img.clientWidth, h: img.clientHeight, W: img.clientWidth, H: img.clientHeight}; drawCrop();
  if (!await done) return; const kx = it.im.w / crop.W, ky = it.im.h / crop.H, x = clamp(Math.round(crop.x * kx), 0, it.im.w - 1), y = clamp(Math.round(crop.y * ky), 0, it.im.h - 1);
  const r = [x, y, clamp(Math.round(crop.w * kx), 1, it.im.w - x), clamp(Math.round(crop.h * ky), 1, it.im.h - y)]; if (r[2] === it.im.w && r[3] === it.im.h) return;
  const im = await cropImage(it.im, r), box = cropBox(it, it.im, r); mutate(() => Object.assign(selById(it.id), {im, ...box}));
}
$('cropBox').onpointerdown = e => {
  e.preventDefault(); const B = $('cropBox').getBoundingClientRect(), at = v => [clamp(v.clientX - B.left, 0, crop.W), clamp(v.clientY - B.top, 0, crop.H)], [sx, sy] = at(e), o = {...crop};
  const full = o.w >= crop.W - 1 && o.h >= crop.H - 1, h = e.target.tagName === 'I' ? e.target.className : e.target.id === 'cropRect' && !full ? 'move' : 'new'; // 拖角改大小、拖框内移动、在框外（或框还是整张图时）拖出新框
  const gx = h.length === 2 ? (h.includes('w') ? o.x : o.x + o.w) - sx : 0, gy = h.length === 2 ? (h.includes('n') ? o.y : o.y + o.h) - sy : 0; // 按住角时鼠标和角的距离，拖动时保持不变
  drag(v => { const [mx, my] = at(v).map((n, i) => clamp(n + (i ? gy : gx), 0, i ? crop.H : crop.W));
    if (h === 'move') { crop.x = clamp(o.x + mx - sx, 0, crop.W - o.w); crop.y = clamp(o.y + my - sy, 0, crop.H - o.h); }
    else { const ax = h === 'new' ? sx : h.includes('w') ? o.x + o.w : o.x, ay = h === 'new' ? sy : h.includes('n') ? o.y + o.h : o.y; crop.x = Math.min(ax, mx); crop.y = Math.min(ay, my); crop.w = Math.min(Math.max(8, Math.abs(mx - ax)), crop.W - crop.x); crop.h = Math.min(Math.max(8, Math.abs(my - ay)), crop.H - crop.y); }
    drawCrop(); }, () => {});
};
$('cOk').onclick = () => $('dCrop').close('ok'); $('cNo').onclick = () => $('dCrop').close(); $('cReset').onclick = () => { Object.assign(crop, {x: 0, y: 0, w: crop.W, h: crop.H}); drawCrop(); };
/* 文字 */
function editText(it, fresh) {
  const n = domOf(it.id).querySelector('.txt'), before = snap(); n.style.width = n.style.height = 'auto'; n.contentEditable = 'plaintext-only'; n.style.userSelect = 'text'; n.style.cursor = 'text'; n.focus(); getSelection().selectAllChildren(n); $('itembar').hidden = true;
  n.onpointerdown = e => e.stopPropagation();
  n.onblur = () => { const text = n.innerText.replace(/\n$/, ''), live = selById(it.id); n.onblur = null; if (!live) return; const p = pageOf(live), old = live.text;
    if (!text.trim()) { p.items = p.items.filter(i => i !== live); sel = null; } else { const cx = live.x, cy = live.y; live.text = text; measure(live); live.x = cx; live.y = cy; }
    if (fresh && !text.trim()) D.undo.pop(); else if (!fresh && old !== text) pushUndo(before); refresh(); };
}
const selById = id => { for (const p of D.pages) for (const i of p.items) if (i.id === id) return i; };

/* ---------- 指针操作 ---------- */
function setTool(t) { if (t !== 'select' && locked()) t = 'select'; tool = t; $$('[data-tool]').forEach(b => b.classList.toggle('on', b.dataset.tool === t)); main.classList.toggle('drawing', t !== 'select'); if (t !== 'select') { sel = null; getSelection().removeAllRanges(); } showSel(); }
$$('[data-tool]').forEach(b => b.onclick = () => setTool(b.dataset.tool));
function drag(move, end) { const done = e => { removeEventListener('pointermove', move); removeEventListener('pointerup', done); removeEventListener('pointercancel', done); end(e); }; addEventListener('pointermove', move); addEventListener('pointerup', done); addEventListener('pointercancel', done); }
main.addEventListener('pointerdown', e => {
  if (!D || e.button) return; if (tool !== 'select') return startDraw(e);
  const box = e.target.closest?.('.it'); if (box) return startMove(e, +box.dataset.it);
  if (sel) choose(null);
});
main.addEventListener('click', e => { // 点选高亮、水印这类不挡文字的对象
  if (!D || tool !== 'select' || e.target.closest('.it,a,input,select,textarea') || !getSelection().isCollapsed) return; const p = pageAt(e.clientX, e.clientY); if (!p) return; const [x, y] = toPage(p, e.clientX, e.clientY);
  const hit = p.items.findLast(i => isFlat(i) && (i.rects ? i.rects.some(r => x >= i.x + r[0] * i.w && x <= i.x + r[2] * i.w && y >= i.y + r[1] * i.h && y <= i.y + r[3] * i.h) : x >= i.x && x <= i.x + i.w && y >= i.y && y <= i.y + i.h)); if (hit) choose(hit.id);
});
main.addEventListener('dblclick', e => { const b = e.target.closest?.('.it'), it = b && selById(+b.dataset.it); if (it?.t === 'txt' && !locked()) editText(it); });
function startMove(e, id) {
  e.preventDefault(); document.activeElement?.blur?.(); const it = selById(id); if (!it) return; choose(id); if (locked()) return;
  let p = pageOf(it), moved = false; const before = snap(), corner = e.target.tagName === 'I' ? e.target.className : '', [sx, sy] = toPage(p, e.clientX, e.clientY), o = {...it}, left = corner.includes('w'), top = corner.includes('n'), ax = left ? o.x + o.w : o.x, ay = top ? o.y + o.h : o.y, dx = sx - o.x, dy = sy - o.y;
  drag(ev => {
    if (!moved && Math.hypot(ev.clientX - e.clientX, ev.clientY - e.clientY) < 3) return; moved = true;
    if (corner) {
      const [mx, my] = toPage(p, ev.clientX, ev.clientY); let w = Math.max(6, (mx - ax) * (left ? -1 : 1)), h = Math.max(6, (my - ay) * (top ? -1 : 1)); const mw = left ? ax : p.w - ax, mh = top ? ay : p.h - ay;
      if (isBox(it)) { const r = o.h / o.w; w = Math.min(Math.max(w, h / r), mw, mh / r); h = w * r; if (it.size) it.size = o.size * w / o.w; } else { w = Math.min(w, mw); h = Math.min(h, mh); }
      Object.assign(it, {w, h, x: left ? ax - w : ax, y: top ? ay - h : ay});
    } else {
      const q = pageAt(ev.clientX, ev.clientY); if (q && q !== p) { p.items = p.items.filter(i => i !== it); redraw(p); if (isBox(it)) it.a = (it.a + p.rot - q.rot + 360) % 360; if (isBox(it) && (p.rot - q.rot) % 180) [it.w, it.h] = [it.h, it.w]; p = q; p.items.push(it); }
      const [mx, my] = toPage(p, ev.clientX, ev.clientY); it.x = clamp(mx - dx, 0, Math.max(0, p.w - it.w)); it.y = clamp(my - dy, 0, Math.max(0, p.h - it.h));
    }
    redraw(p); placeItembar();
  }, () => { if (moved) { pushUndo(before); refresh(); } });
}
function startDraw(e) {
  const p = pageAt(e.clientX, e.clientY); if (!p) return; e.preventDefault(); document.activeElement?.blur?.(); const [x0, y0] = toPage(p, e.clientX, e.clientY), color = $('color').value, width = clamp(+$('width').value || 2, 1, 60), t = tool;
  if (t === 'text') { setTool('select'); const it = {id: uid++, t: 'txt', text: '文字', size: 16, color, a: (360 - p.rot) % 360, x: x0, y: y0 - 10}; measure(it); mutate(() => { p.items.push(it); sel = it.id; }); addEventListener('pointerup', () => setTimeout(() => editText(it, true)), {once: true}); return; }
  const before = snap(), it = {id: uid++, t, color, width, x: x0, y: y0, w: .01, h: .01}, raw = [[x0, y0]]; if (t === 'ink') it.pts = [[0, 0]]; p.items.push(it); redraw(p);
  drag(ev => {
    for (const c of t === 'ink' ? ev.getCoalescedEvents?.() || [ev] : [ev]) { const q = toPage(p, c.clientX, c.clientY); raw.push([clamp(q[0], 0, p.w), clamp(q[1], 0, p.h)]); }
    const pts = t === 'ink' ? raw : [raw[0], raw.at(-1)], xs = pts.map(q => q[0]), ys = pts.map(q => q[1]), fold = f => pts.reduce((m, q) => [f(m[0], q[0]), f(m[1], q[1])], pts[0]); const [a, b] = fold(Math.min), [c, d] = fold(Math.max);
    it.x = a; it.y = b; it.w = Math.max(.01, c - a); it.h = Math.max(.01, d - b); if (t === 'ink') it.pts = raw.map(q => [(q[0] - a) / it.w, (q[1] - b) / it.h]); if (t === 'arrow') { it.fx = xs[1] < xs[0]; it.fy = ys[1] < ys[0]; }
    redraw(p);
  }, () => {
    if (t !== 'ink' && it.w < 3 && it.h < 3) { p.items.pop(); return redraw(p); } pushUndo(before);
    if (['rect', 'ellipse', 'arrow'].includes(t)) { setTool('select'); sel = it.id; } refresh();
  });
}
$('color').onchange = e => { const it = selItem(); if (it && it.color) { const v = e.target.value; mutate(() => it.color = v); } };
$('width').onchange = e => { const it = selItem(); if (it?.width) { const v = clamp(+e.target.value || 2, 1, 60); mutate(() => it.width = v); } };

/* ---------- 选中文字：高亮 / 下划线 / 删除线 ---------- */
function selectionRects() {
  const s = getSelection(); if (!s.rangeCount || s.isCollapsed) return []; const R = s.getRangeAt(0), out = [];
  for (const p of D.pages) {
    const e = els.get(p.id); if (!e?.text || !R.intersectsNode(e.text.div)) continue; const rects = [], w = document.createTreeWalker(e.text.div, NodeFilter.SHOW_TEXT);
    while (w.nextNode()) { const n = w.currentNode; if (!R.intersectsNode(n) || !n.data.trim()) continue; const r = document.createRange(); r.setStart(n, n === R.startContainer ? R.startOffset : 0); r.setEnd(n, n === R.endContainer ? R.endOffset : n.length); if (r.collapsed) continue;
      for (const c of r.getClientRects()) { if (c.width < 1 || c.height < 1) continue; const a = toPage(p, c.left, c.top), b = toPage(p, c.right, c.bottom); rects.push([Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])]); } }
    const merged = []; for (const r of rects) { const m = merged.at(-1); if (m && Math.abs(m[1] - r[1]) < 2 && Math.abs(m[3] - r[3]) < 2 && r[0] - m[2] < 8 && r[0] >= m[0]) m[2] = Math.max(m[2], r[2]); else merged.push(r); } if (merged.length) out.push([p, merged]);
  } return out;
}
function markText(t, color) {
  const list = selectionRects(); if (!list.length) return;
  mutate(() => { for (const [p, rs] of list) { const x = Math.min(...rs.map(r => r[0])), y = Math.min(...rs.map(r => r[1])), w = Math.max(...rs.map(r => r[2])) - x, h = Math.max(...rs.map(r => r[3])) - y; p.items.push({id: uid++, t, color, upright: true, x, y, w, h, rects: rs.map(r => [(r[0] - x) / w, (r[1] - y) / h, (r[2] - x) / w, (r[3] - y) / h])}); } });
  getSelection().removeAllRanges(); $('selbar').hidden = true;
}
addEventListener('pointerup', e => { if (e.target.closest?.('#selbar')) return; setTimeout(() => {
  const s = getSelection(), b = $('selbar'); if (!D || tool !== 'select' || s.isCollapsed || !s.rangeCount || !s.anchorNode?.parentElement?.closest('#pages .textLayer')) return b.hidden = true;
  b.hidden = false; b.style.left = clamp(e.clientX - b.offsetWidth / 2, 4, innerWidth - b.offsetWidth - 4) + 'px'; b.style.top = clamp(e.clientY + 14, 60, innerHeight - 44) + 'px'; }); });
$('selbar').onpointerdown = e => e.preventDefault();
$('selbar').onclick = e => { const d = e.target.dataset; if (d.h) markText('hl', d.h); else if (d.l === 'copy') { document.execCommand('copy'); toast('已复制'); $('selbar').hidden = true; } else if (d.l) markText(d.l, $('color').value); };

/* ---------- 搜索（忽略大小写、空格和换行） ---------- */
let findState = {q: '', hits: [], cur: -1}, findRun = 0;
const fold = s => s.normalize('NFKC').toLowerCase().replace(/\s/g, '');
function textIndex(strs) { let s = ''; const map = []; strs.forEach((str, i) => { for (let k = 0; k < str.length; k++) { const f = fold(str[k]); s += f; for (let j = 0; j < f.length; j++) map.push([i, k]); } }); return {s, map}; }
async function pageIndex(p) {
  if (p.kind === 'html') return p.node._idx ??= textIndex(textNodes(p.node).map(n => n.data));
  if (p.page._idx) return p.page._idx; const c = await p.page.getTextContent(); return p.page._idx = textIndex(c.items.map(i => i.str));
}
async function runFind() {
  const run = ++findRun, q = fold($('q').value), hits = []; if (q) for (const p of D.pages) { const {s, map} = await pageIndex(p); if (run !== findRun) return; for (let i = s.indexOf(q); i >= 0; i = s.indexOf(q, i + q.length)) hits.push({id: p.id, from: map[i], to: map[i + q.length - 1]}); }
  const at = D && curPage() ? D.pages.indexOf(curPage()) : 0; findState = {q, hits, cur: hits.length ? Math.max(0, hits.findIndex(h => D.pages.findIndex(p => p.id === h.id) >= at)) : -1}; showHit();
}
function hitRange(h) { const t = els.get(h.id)?.text?.textDivs, a = t?.[h.from[0]]?.firstChild, b = t?.[h.to[0]]?.firstChild; if (!a || !b) return; const r = document.createRange(); r.setStart(a, h.from[1]); r.setEnd(b, h.to[1] + 1); return r; }
function paintFind() {
  if (!window.CSS?.highlights) return; const rs = findState.hits.filter(h => els.get(h.id)?.text).map(h => [h, hitRange(h)]).filter(x => x[1]); CSS.highlights.set('find', new Highlight(...rs.map(x => x[1]))); const c = rs.find(x => x[0] === findState.hits[findState.cur]); const H = new Highlight(...(c ? [c[1]] : [])); H.priority = 1; CSS.highlights.set('cur', H);
  if (c && findState.jump) { findState.jump = false; const r = c[1].getBoundingClientRect(), R = main.getBoundingClientRect(); if (r.top < R.top + 40 || r.bottom > R.bottom - 40) main.scrollTop += r.top - R.top - R.height / 3; if (r.left < R.left || r.right > R.right) main.scrollLeft += r.left - R.left - R.width / 3; }
}
function showHit(n = 0) { const f = findState; if (f.hits.length) { f.cur = (f.cur + n + f.hits.length) % f.hits.length; f.jump = true; const p = byId(f.hits[f.cur].id); if (p && !els.get(p.id).text) goTo(p); } $('qn').textContent = f.q ? f.hits.length ? `${f.cur + 1} / ${f.hits.length}` : '无结果' : ''; paintFind(); }
function openFind() { $('find').hidden = false; $('q').focus(); $('q').select(); }
function closeFind() { findRun++; $('find').hidden = true; $('q').value = ''; findState = {q: '', hits: [], cur: -1}; $('qn').textContent = ''; paintFind(); }
let ft; $('q').oninput = () => { clearTimeout(ft); ft = setTimeout(runFind, 200); };
$('q').onkeydown = e => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); showHit(e.shiftKey ? -1 : 1); } };
$('qx').onclick = () => showHit(1); $('qp').onclick = () => showHit(-1); $('qc').onclick = closeFind; $('bFind').onclick = openFind;

/* ---------- 页面管理 ---------- */
let anchor;
const chosen = () => { const l = D.pages.filter(p => picked.has(p.id)); return l.length ? l : [curPage()]; };
$('thumbs').onclick = e => {
  const id = +e.target.closest('.thumb')?.dataset.id; if (!id) return; const ids = D.pages.map(p => p.id);
  if (e.shiftKey && anchor) { const [a, b] = [ids.indexOf(anchor), ids.indexOf(id)].sort((x, y) => x - y); ids.slice(Math.max(0, a), b + 1).forEach(i => picked.add(i)); } else if (e.metaKey || e.ctrlKey) { picked.has(id) ? picked.delete(id) : picked.add(id); anchor = id; } else { picked = new Set([id]); anchor = id; goTo(byId(id)); }
  thumbs.forEach((t, i) => t.box.classList.toggle('pick', picked.has(i)));
};
$('thumbs').ondragstart = e => { const id = +e.target.closest('.thumb').dataset.id; if (!picked.has(id)) { picked = new Set([id]); thumbs.forEach((t, i) => t.box.classList.toggle('pick', i === id)); } e.dataTransfer.setData('x-pages', '1'); };
$('thumbs').ondragover = e => { $$('.thumb.over').forEach(t => t.classList.remove('over')); e.target.closest('.thumb')?.classList.add('over'); };
$('thumbs').ondrop = e => {
  e.preventDefault(); e.stopPropagation(); $$('.thumb.over').forEach(t => t.classList.remove('over')); const id = +e.target.closest('.thumb')?.dataset.id; let at = id ? D.pages.findIndex(p => p.id === id) : D.pages.length;
  if (e.dataTransfer.files.length) return insertFiles([...e.dataTransfer.files], at); movePages(at);
};
function movePages(at) { if (D.type === 'docx') return; const mv = D.pages.filter(p => picked.has(p.id)); if (!mv.length) return; mutate(() => { const before = D.pages.slice(0, at).filter(p => !picked.has(p.id)), after = D.pages.slice(at).filter(p => !picked.has(p.id)); D.pages = [...before, ...mv, ...after]; }); }
async function insertFiles(files, at) {
  if (locked() || D.type === 'docx') return; const d = D; await busy('正在插入…', async () => { const add = [];
    for (const f of files) { if (!isPdf(f) && !isImg(f)) continue; const s = await openSource(isPdf(f) ? new Uint8Array(await f.arrayBuffer()) : await imagesToPdf([f])); if (s.lock) { s.port.terminate(); throw Error(f.name + '：' + s.lock); } d.srcs.push(s); add.push(...s.pages); }
    if (D !== d || !add.length) return '没有可插入的文件'; mutate(() => { D.pages = D.pages.toSpliced(at, 0, ...add); }); goTo(add[0]); return `已插入 ${add.length} 页`; });
}
$('pageOps').onclick = async e => {
  const op = e.target.dataset.p; if (!op || locked()) return; const list = chosen(), end = D.pages.indexOf(list.at(-1)) + 1;
  if (op === 'rot') mutate(() => list.forEach(p => p.rot = (p.rot + 90) % 360));
  if (op === 'del') { if (list.length === D.pages.length) return toast('至少要保留一页'); mutate(() => D.pages = D.pages.filter(p => !list.includes(p))); toast(`已删除 ${list.length} 页，可撤销`); }
  if (op === 'extract') busy('正在提取…', async () => { const [f] = await parts([list.map(p => D.pages.indexOf(p))]); download(f, stem() + '-提取.pdf'); return `已导出 ${list.length} 页`; });
  if (op === 'insert') pick('.pdf,image/*', fs => insertFiles(fs, end));
  if (op === 'blank') { const d = D, o = await L.PDFDocument.create(); o.addPage([visW(list.at(-1)), visH(list.at(-1))]); const s = await openSource(await o.save()); d.srcs.push(s); if (D === d) mutate(() => D.pages = D.pages.toSpliced(end, 0, ...s.pages)); }
};

/* ---------- 生成 PDF ---------- */
const rgb = h => L.rgb(...[1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16) / 255));
async function textPng(it) { const c = el('canvas'), k = clamp(1600 / Math.max(it.w, it.h), 2, 6), [w, h] = it.a % 180 ? [it.h, it.w] : [it.w, it.h]; c.width = Math.ceil(w * k); c.height = Math.ceil(h * k); const g = c.getContext('2d'); g.scale(c.width / w, c.height / h); g.font = `400 ${it.size}px ${FONT}`; g.fillStyle = it.color; g.textBaseline = 'middle'; it.text.split('\n').forEach((l, i) => g.fillText(l, 0, (i + .5) * it.size * 1.3)); return (await toBlob(c)).arrayBuffer(); }
async function build(d = D) {
  const bytesOf = async s => s.doc.annotationStorage.size ? s.doc.saveDocument() : s.bytes;
  const opt = {updateMetadata: false}, out = await L.PDFDocument.load(await bytesOf(d.base), opt), own = out.getPages(), others = new Map(), imgs = new Map(), target = new Map();
  const dirtyPage = p => p.items.some(i => i.t === 'redact');
  for (const p of own) for (const k of ['Resources', 'MediaBox', 'CropBox', 'Rotate']) { const v = p.node.getInheritableAttribute(N(k)); if (v && !p.node.get(N(k))) p.node.set(N(k), v); }
  for (const p of d.pages) {
    if (dirtyPage(p)) { // 含涂黑：整页转图片，原内容不进入新文件
      const k = Math.min(200 / 72, Math.sqrt(24e6 / (p.w * p.h))), v = p.page.getViewport({scale: k}), c = el('canvas'); c.width = Math.ceil(v.width); c.height = Math.ceil(v.height); const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
      await p.page.render({canvasContext: g, viewport: v, annotationMode: 3}).promise; g.fillStyle = '#000'; for (const i of p.items) if (i.t === 'redact') g.fillRect(i.x * k, i.y * k, i.w * k, i.h * k);
      const pg = out.addPage([p.w, p.h]); pg.drawImage(await out.embedJpg(await (await toBlob(c, 'image/jpeg', .92)).arrayBuffer()), {x: 0, y: 0, width: p.w, height: p.h}); c.width = 0; target.set(p, {pg, m: (x, y) => [x, p.h - y], r: 0});
    } else {
      let pg = own[p.idx]; if (p.src !== d.base) { if (!others.has(p.src)) { const list = d.pages.filter(q => q.src === p.src && !dirtyPage(q)), cp = await out.copyPages(await L.PDFDocument.load(await bytesOf(p.src), opt), list.map(q => q.idx)); others.set(p.src, new Map(list.map((q, i) => [q.id, cp[i]]))); } pg = out.addPage(others.get(p.src).get(p.id)); }
      target.set(p, {pg, m: (x, y) => p.view.convertToPdfPoint(x, y), r: p.view.rotation});
    }
  }
  for (const p of d.pages) {
    const {pg, m, r} = target.get(p); if (p.items.length) pg.pushOperators(L.setLineJoin(1));
    for (const it of p.items) {
      if (isBox(it)) {
        const key = it.im || it; if (!imgs.has(key)) imgs.set(key, it.im ? await embed(out, it.im) : await out.embedPng(await textPng(it)));
        const a = it.a, [w, h] = a % 180 ? [it.h, it.w] : [it.w, it.h], [x, y] = m(it.x + (a === 180 || a === 270 ? it.w : 0), it.y + (a === 0 || a === 270 ? it.h : 0)); pg.drawImage(imgs.get(key), {x, y, width: w, height: h, rotate: L.degrees(r - a)});
      } else for (const s of shapes(it)) pg.drawSvgPath(toD(s.ops, (x, y) => { const q = m(x, y); return [q[0], -q[1]]; }), {x: 0, y: 0, ...(s.fill ? {color: rgb(s.fill)} : {borderColor: rgb(s.stroke), borderWidth: s.lw, borderLineCap: 1}), ...(s.mul ? {blendMode: 'Multiply'} : {})});
    }
    if (p.rot) pg.setRotation(L.degrees((r + p.rot) % 360));
  }
  await setPages(out, d.pages.map(p => target.get(p).pg), own, d.pages.some(dirtyPage)); return out;
}
async function setPages(out, list, own, redacted) { // 重排页面树，并清除被删页面的残留数据
  const c = out.context, root = out.catalog.Pages(), rootRef = out.catalog.get(N('Pages')), keep = new Set(list.map(p => p.ref)); await out.flush();
  for (const p of own) if (!keep.has(p.ref)) { const an = p.node.lookup(N('Annots')); if (an instanceof L.PDFArray) for (const ref of an.asArray()) { let o = c.lookup(ref); for (let i = 0; o instanceof L.PDFDict && i < 20; i++) { o.delete(N('V')); o.delete(N('DV')); o = o.lookup(N('Parent')); } if (ref instanceof L.PDFRef) c.delete(ref); } c.delete(p.ref); }
  list.forEach(p => p.node.set(N('Parent'), rootRef)); root.set(N('Kids'), c.obj(list.map(p => p.ref))); root.set(N('Count'), c.obj(list.length));
  if (redacted) for (const k of ['StructTreeRoot', 'MarkInfo']) out.catalog.delete(N(k)); gc(out, keep);
}
function gc(out, keep) {
  const c = out.context; for (const [ref, o] of c.enumerateIndirectObjects()) if (!keep.has(ref) && o instanceof L.PDFDict && o.get(N('Type')) === N('Page')) c.delete(ref);
  const seen = new Set(), todo = Object.values(c.trailerInfo).filter(Boolean);
  while (todo.length) { const o = todo.pop(); if (o instanceof L.PDFRef) { if (!seen.has(o)) { seen.add(o); const v = c.lookup(o); if (v) todo.push(v); } } else if (o instanceof L.PDFArray) todo.push(...o.asArray()); else if (o instanceof L.PDFDict) todo.push(...o.values()); else if (o?.dict) todo.push(...o.dict.values()); }
  for (const [ref] of c.enumerateIndirectObjects()) if (!seen.has(ref)) c.delete(ref);
}
const finish = out => out.save({updateFieldAppearances: false});
async function parts(groups) { const full = await L.PDFDocument.load(await finish(await build()), {updateMetadata: false}), res = []; for (const g of groups) { const o = await L.PDFDocument.create(), cp = await o.copyPages(full, g); cp.forEach(p => o.addPage(p)); await o.flush(); gc(o, new Set(cp.map(p => p.ref))); res.push(await finish(o)); } return res; }
async function rasterAll(bytes, dpi, type, q, cb) {
  const s = await openSource(bytes); try { for (const p of s.pages) { const k = Math.min(dpi / 72, Math.sqrt(24e6 / (p.w * p.h))), v = p.page.getViewport({scale: k}), c = el('canvas'); c.width = Math.ceil(v.width); c.height = Math.ceil(v.height); const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); await p.page.render({canvasContext: g, viewport: v, intent: 'print'}).promise; await cb(await toBlob(c, type, q), p); c.width = 0; p.page.cleanup(); } } finally { s.doc.destroy(); s.port.terminate(); }
}
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const saveWord = () => D && busy('正在保存…', async () => { const d = D; document.activeElement?.blur?.(); download(await saveDocx(d), stem() + '-已编辑.docx', DOCX_MIME); d.dirty = false; return '已保存到下载文件夹，原文件未改动'; });
const savePdfFromWord = () => D && busy('正在转换成 PDF…', async () => { await convertToPdf(D); const b = await finish(await build(D)); download(b, stem() + '-已编辑.pdf'); D.dirty = false; return '已转成 PDF 并保存到下载文件夹；可以在新标签页继续编辑'; });
async function printBytes() { if (D.type !== 'docx') return finish(await build()); const t = await docxAsPdfDoc(D); try { return await finish(await build(t)); } finally { t.srcs.forEach(s => { s.doc.destroy(); s.port.terminate(); }); } }
const save = () => D?.type === 'docx' ? saveWord() : D && !locked() && busy('正在保存…', async () => { const d = D; document.activeElement?.blur?.(); const b = await finish(await build(d)); download(b, stem() + '-已编辑.pdf'); d.dirty = false; return '已保存到下载文件夹，原文件未改动'; });
const print = () => D && !locked() && busy('正在准备打印…', async () => {
  const box = $('print'); box.replaceChildren(); let size; await rasterAll(await printBytes(), 200, 'image/jpeg', .92, async (b, p) => { size ??= [p.w, p.h]; const i = el('img'); i.src = URL.createObjectURL(b); await i.decode(); box.append(i); });
  const st = el('style'); st.textContent = `@page{size:${size[0]}pt ${size[1]}pt;margin:0}`; box.append(st); box.insertBefore(st, box.firstChild); $('toast').hidden = true; window.print(); box.querySelectorAll('img').forEach(i => URL.revokeObjectURL(i.src)); box.replaceChildren();
});
function parseRanges(s, n) { return s.split(/[,，;；\s]+/).filter(Boolean).map(t => { const m = /^(\d+)(?:[-–~](\d+))?$/.exec(t), a = +m?.[1], b = +(m?.[2] || a); if (!m || a < 1 || b > n || a > b) throw Error(`页码「${t}」不对，本文件共 ${n} 页`); return Array.from({length: b - a + 1}, (_, i) => a - 1 + i); }); }
const ask = id => new Promise(r => { const d = $(id); d.returnValue = ''; d.onclose = () => r(d.returnValue === 'ok'); d.showModal(); });
$$('dialog form').forEach(f => f.onkeydown = e => { if (e.key === 'Enter' && e.target.tagName === 'INPUT') { e.preventDefault(); f.parentElement.close('ok'); } });
const exporters = {
  async split() { if (locked() || !await ask('dSplit')) return; busy('正在拆分…', async () => {
    const n = D.pages.length, k = parseInt($('every').value), g = $('ranges').value.trim() ? parseRanges($('ranges').value, n) : k > 0 ? Array.from({length: Math.ceil(n / k)}, (_, i) => Array.from({length: Math.min(k, n - i * k)}, (_, j) => i * k + j)) : []; if (!g.length) throw Error('请填写页码范围或间隔页数');
    const fs = await parts(g), name = i => `${String(i + 1).padStart(3, '0')}-第${g[i][0] + 1}${g[i].length > 1 ? '-' + (g[i].at(-1) + 1) : ''}页.pdf`; if (fs.length === 1) download(fs[0], stem() + '-' + name(0)); else download(fflate.zipSync(Object.fromEntries(fs.map((f, i) => [name(i), f])), {level: 0}), stem() + '-拆分.zip', 'application/zip'); return `已拆成 ${fs.length} 个文件`; }); },
  images() { if (!locked()) busy('正在转换…', async () => { const z = {}; let i = 0; await rasterAll(await finish(await build()), 200, 'image/png', 1, async b => z[`${String(++i).padStart(3, '0')}.png`] = new Uint8Array(await b.arrayBuffer())); i === 1 ? download(z['001.png'], stem() + '.png', 'image/png') : download(fflate.zipSync(z, {level: 0}), stem() + '-图片.zip', 'application/zip'); return `已导出 ${i} 张图片`; }); },
  text() { busy('正在提取文字…', async () => { let s = ''; for (const p of D.pages) s += (await p.page.getTextContent()).items.map(i => i.str + (i.hasEOL ? '\n' : '')).join('') + '\n\n'; if (!s.trim()) return '没有可提取的文字，可能是扫描件'; download('﻿' + s, stem() + '.txt', 'text/plain'); return '已导出文字'; }); }
};
$('mSave').onclick = e => { const x = e.target.dataset.sv; if (!x) return; $('mSave').open = false; if (x === 'docx') saveWord(); if (x === 'pdf') savePdfFromWord(); };
$('mExport').onclick = e => { const x = e.target.dataset.x; if (x) { $('mExport').open = false; exporters[x](); } };
addEventListener('pointerdown', e => { if (!e.target.closest?.('.menu')) $$('.menu').forEach(m => m.open = false); });

/* ---------- 水印、页码、签名 ---------- */
$('bMark').onclick = async () => {
  if (locked() || !await ask('dMark')) return; const t = $('wm').value.trim(), pn = $('pn').checked; if (!t && !pn) return; let im;
  if (t) { const c = el('canvas'), g = c.getContext('2d'); g.font = `600 120px ${FONT}`; const w = g.measureText(t).width + 40, q = Math.SQRT1_2; c.width = c.height = Math.ceil((w + 160) * q); g.translate(c.width / 2, c.height / 2); g.rotate(-Math.PI / 4); g.font = `600 120px ${FONT}`; g.fillStyle = 'rgba(120,120,120,.28)'; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(t, 0, 0); im = await loadImage(new File([await toBlob(c)], 'w.png', {type: 'image/png'})); }
  mutate(() => D.pages.forEach((p, i) => { const a = (360 - p.rot) % 360;
    if (im) { const s = Math.min(p.w, p.h) * .8; p.items.push({id: uid++, t: 'img', bg: true, im, a, w: s, h: s, x: (p.w - s) / 2, y: (p.h - s) / 2}); }
    if (pn) { const it = {id: uid++, t: 'txt', bg: true, text: `${i + 1} / ${D.pages.length}`, size: 10, color: '#555555', a}; measure(it); const W = visW(p), H = visH(p), u = W / 2, v = H - 24, [cx, cy] = p.rot === 90 ? [v, p.h - u] : p.rot === 180 ? [p.w - u, p.h - v] : p.rot === 270 ? [p.w - v, u] : [u, v]; it.x = cx - it.w / 2; it.y = cy - it.h / 2; p.items.push(it); } })); toast('已添加到全部页面，可撤销');
};
const pad = $('pad'), pg2 = pad.getContext('2d'); let inked = false;
const clearPad = () => { pg2.clearRect(0, 0, pad.width, pad.height); inked = false; };
pad.onpointerdown = e => { pad.setPointerCapture(e.pointerId); const at = v => { const r = pad.getBoundingClientRect(); return [(v.clientX - r.left) * 2, (v.clientY - r.top) * 2]; }; let a = at(e); Object.assign(pg2, {lineWidth: 6, lineCap: 'round', strokeStyle: '#111'}); inked = true; pad.onpointermove = v => { const b = at(v); pg2.beginPath(); pg2.moveTo(...a); pg2.lineTo(...b); pg2.stroke(); a = b; }; pad.onpointerup = pad.onpointercancel = () => pad.onpointermove = null; };
$('bSign').onclick = () => { if (locked()) return; clearPad(); let has; try { has = localStorage.sign; } catch {} $('sLast').hidden = !has; $('dSign').showModal(); };
$('sClear').onclick = clearPad; $('sNo').onclick = () => $('dSign').close();
$('sLast').onclick = () => { $('dSign').close(); addImage(new File([b64(localStorage.sign.split(',')[1])], 's.png', {type: 'image/png'}), null, .3); };
$('sOk').onclick = async () => { if (!inked) return toast('请先写签名'); const d = pg2.getImageData(0, 0, pad.width, pad.height).data; let a = 1e9, b = 1e9, c = 0, f = 0; for (let i = 3; i < d.length; i += 4) if (d[i]) { const x = (i >> 2) % pad.width, y = (i >> 2) / pad.width | 0; a = Math.min(a, x); b = Math.min(b, y); c = Math.max(c, x); f = Math.max(f, y); } if (c < a) return toast('请先写签名'); const o = el('canvas'); o.width = c - a + 1; o.height = f - b + 1; o.getContext('2d').drawImage(pad, -a, -b); try { localStorage.sign = o.toDataURL(); } catch {} $('dSign').close(); addImage(new File([await toBlob(o)], 's.png', {type: 'image/png'}), null, .3); };

/* ---------- 日期 ---------- */
const DATE_FMTS = ['YYYY年M月D日', 'YYYY-MM-DD', 'YYYY/MM/DD', 'DD/MM/YYYY'];
function formatDate(d, fmt) { const two = n => String(n).padStart(2, '0'), y = d.getFullYear(), m = d.getMonth() + 1, day = d.getDate(); return {'YYYY年M月D日': `${y}年${m}月${day}日`, 'YYYY-MM-DD': `${y}-${two(m)}-${two(day)}`, 'YYYY/MM/DD': `${y}/${two(m)}/${two(day)}`, 'DD/MM/YYYY': `${two(day)}/${two(m)}/${y}`}[fmt]; }
const dateFmt = () => { let f; try { f = localStorage.dateFmt; } catch {} return DATE_FMTS.includes(f) ? f : DATE_FMTS[0]; };
function addDate() {
  if (!D || locked()) return; const [p, x, y] = target(null), it = {id: uid++, t: 'txt', text: formatDate(new Date(), dateFmt()), size: 14, color: $('color').value, a: (360 - p.rot) % 360}; measure(it);
  it.x = clamp(x - it.w / 2, 0, Math.max(0, p.w - it.w)); it.y = clamp(y - it.h / 2, 0, Math.max(0, p.h - it.h)); mutate(() => { p.items.push(it); sel = it.id; });
}
function drawDateMenu() { const now = new Date(); $('mDate').querySelector('div').replaceChildren(...DATE_FMTS.map(f => { const b = el('button', f === dateFmt() ? 'on' : ''); b.dataset.f = f; b.textContent = formatDate(now, f); return b; })); }
$('bDate').onclick = addDate;
$('mDate').ontoggle = () => $('mDate').open && drawDateMenu();
$('mDate').onclick = e => { const f = e.target.dataset.f; if (!f) return; try { localStorage.dateFmt = f; } catch {} $('mDate').open = false; toast('日期格式：' + formatDate(new Date(), f)); };

/* ---------- 按钮、快捷键、拖放 ---------- */
function pick(accept, fn) { const f = $('file'); f.accept = accept; f.value = ''; f.onchange = () => f.files.length && fn([...f.files]); f.click(); }
const open = () => pick('.pdf,.docx,image/*', openFiles);
$('bOpen').onclick = $('empty').onclick = open; $('bSave').onclick = save; $('bPrint').onclick = print; $('bUndo').onclick = () => travel('undo', 'redo'); $('bRedo').onclick = () => travel('redo', 'undo');
$('bImg').onclick = () => locked() || pick('image/*', async fs => { for (const f of fs) await addImage(f); }); $('bNight').onclick = () => $('bNight').classList.toggle('on', main.classList.toggle('night')); $('zoom').onclick = () => setScale(fitScale()); $$('[data-z]').forEach(b => b.onclick = () => setScale(scale * (b.dataset.z > 0 ? 1.2 : 1 / 1.2)));
$('bSide').onclick = () => { if (!D) return; $('side').hidden = !$('side').hidden; $('bSide').dataset.off = $('side').hidden ? '1' : ''; };
$$('[data-s]').forEach(b => b.onclick = () => { $$('[data-s]').forEach(x => x.classList.toggle('on', x === b)); for (const s of ['thumbs', 'outline']) $(s).hidden = s !== b.dataset.s; $('pageOps').hidden = b.dataset.s !== 'thumbs'; });
addEventListener('pointermove', e => mouse = {x: e.clientX, y: e.clientY});
const typing = t => t.closest?.('input,textarea,select,[contenteditable]');
addEventListener('paste', e => { if (typing(e.target)) return; e.preventDefault(); const fs = [...e.clipboardData.files], im = fs.filter(isImg); if (fs.some(isPdf)) return openFiles(fs.filter(isPdf)); if (!im.length) return toast('剪贴板里没有图片'); if (!D) return openFiles(im); (async () => { for (const f of im) await addImage(f, mouse); })(); });
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => { e.preventDefault(); const fs = [...e.dataTransfer.files]; if (!fs.length) return; if (D && !fs.some(f => isPdf(f) || isDocx(f))) (async () => { for (const f of fs.filter(isImg)) await addImage(f, {x: e.clientX, y: e.clientY}); })(); else openFiles(fs); });
addEventListener('keydown', e => {
  if (document.querySelector('dialog[open]')) return; const mod = IS_MAC ? e.metaKey : e.ctrlKey, k = e.key.toLowerCase(), t = typing(e.target);
  if (mod && {o: 1, s: 1, p: 1, f: 1, '=': 1, '+': 1, '-': 1, 0: 1}[k]) { e.preventDefault(); if (k === 'o') return open(); if (!D) return; ({s: save, p: print, f: openFind, '=': () => setScale(scale * 1.2), '+': () => setScale(scale * 1.2), '-': () => setScale(scale / 1.2), 0: () => setScale(fitScale())})[k](); return; }
  if (e.key === 'Escape') { if (t) e.target.blur(); if (!$('find').hidden) closeFind(); if (D) { choose(null); setTool('select'); } return; } if (!D || t) return;
  if (mod && k === 'z') { e.preventDefault(); e.shiftKey ? travel('redo', 'undo') : travel('undo', 'redo'); }
  if ((k === 'delete' || k === 'backspace') && sel) { e.preventDefault(); $('itembar').querySelector('[data-i=del]').click(); }
});
addEventListener('beforeunload', e => { if (docs.some(d => d.dirty)) e.preventDefault(); });
addEventListener('pagehide', () => { if (D) leaveDoc(); });
$$('.need').forEach(b => b.disabled = true);
