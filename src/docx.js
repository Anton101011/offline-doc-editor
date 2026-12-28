/* ---------- Word (.docx) ---------- */
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const isDocx = f => /\.docx$/i.test(f.name) || f.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
let docxSeq = 0;
const bodyParas = xml => [...xml.getElementsByTagNameNS(W_NS, 'body')[0].children].filter(n => n.namespaceURI === W_NS && n.localName === 'p');

// Copy of the docx where every body-level paragraph starts with a bookmark "<tag>_<n>".
// docx-preview renders a bookmark as <span id=name>, which tells us where paragraph n landed on screen.
async function taggedCopy(bytes, tag) {
  const zip = await JSZip.loadAsync(bytes), xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml'), paras = bodyParas(xml);
  paras.forEach((p, n) => { const b = xml.createElementNS(W_NS, 'w:bookmarkStart'); b.setAttributeNS(W_NS, 'w:id', String(900000 + n)); b.setAttributeNS(W_NS, 'w:name', `${tag}_${n}`); const pPr = [...p.children].find(c => c.localName === 'pPr'); p.insertBefore(b, pPr ? pPr.nextSibling : p.firstChild); });
  zip.file('word/document.xml', new XMLSerializer().serializeToString(xml));
  return {bytes: await zip.generateAsync({type: 'uint8array'}), paraCount: paras.length};
}

async function openDocx(bytes) {
  const tag = `_ode${++docxSeq}`, cls = `dx${docxSeq}`, {bytes: tagged, paraCount} = await taggedCopy(bytes, tag);
  const host = el('div'), styleHost = el('div'); host.style.cssText = 'position:fixed;left:-99999px;top:0'; document.body.append(host);
  try {
    await docx.renderAsync(tagged, host, styleHost, {className: cls, inWrapper: false, ignoreLastRenderedPageBreak: false, breakPages: true, experimental: true, useBase64URL: true});
    const style = [...styleHost.querySelectorAll('style')].map(s => s.textContent).join('\n'), styleEl = el('style'); styleEl.textContent = style; document.head.append(styleEl);
    await document.fonts?.ready;
    const sections = [...host.children].filter(n => n.localName === 'section');
    if (!sections.length) throw Error('这个 Word 文件里没有可显示的内容');
    const top = (n, s) => (n.getBoundingClientRect().top - s.getBoundingClientRect().top) * .75, firstP = s => s.querySelector(':scope > article > p');
    const pages = sections.map((s, i) => {
      const R = s.getBoundingClientRect(), paras = [];
      for (const m of s.querySelectorAll(`span[id^="${tag}_"]`)) {
        const p = m.closest('p') || m, n = +m.id.slice(tag.length + 1); if (paras.some(q => q.n === n)) continue;
        // 段落开头就是分页：docx-preview 会在本页留一个空片段，正文在下一页的第一段（没有标记的续段）
        const next = sections[i + 1], cont = next && firstP(next);
        if (!p.textContent.trim() && !p.nextElementSibling && cont && !cont.querySelector(`span[id^="${tag}_"]`)) { (cont._moved ??= []).push(n); continue; }
        paras.push({n, top: top(p, s)});
      }
      const c = firstP(s); if (c?._moved) paras.unshift(...c._moved.map(n => ({n, top: top(c, s)})));
      return {id: uid++, kind: 'html', node: s, w: R.width * .75, h: R.height * .75, rot: 0, items: [], paras};
    });
    const seen = new Set(pages.flatMap(p => p.paras.map(q => q.n)));
    pages.forEach(p => p.node.remove());
    return {pages, docx: {bytes, style, styleEl, paraCount, mapped: seen.size === paraCount}};
  } finally { host.remove(); }
}
