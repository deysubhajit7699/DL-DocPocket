// Shared helpers: DOM, scripts, dialogs, XML, editable-text <-> OOXML run mapping, pinch zoom.

export const $ = (s, r = document) => r.querySelector(s);
export const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));

export function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
    else if (k === 'text') el.textContent = v;
    else if (k === 'html') el.innerHTML = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(c.nodeType ? c : String(c));
  return el;
}

const scriptCache = new Map();
export function loadScript(src) {
  if (!scriptCache.has(src)) {
    scriptCache.set(src, new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = src; s.onload = res; s.onerror = () => rej(new Error('Could not load ' + src));
      document.head.append(s);
    }));
  }
  return scriptCache.get(src);
}
export const loadJSZip = () => loadScript('lib/jszip.min.js').then(() => window.JSZip);
export const loadXLSX = () => loadScript('lib/xlsx.full.min.js').then(() => window.XLSX);
export const loadPdfLib = () => loadScript('lib/pdf-lib.min.js').then(() => window.PDFLib);

let toastTimer;
export function toast(msg, ms = 2600) {
  const t = $('#toast');
  t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.hidden = true), ms);
}

export function loading(on, text = 'Opening…') {
  $('#loading').hidden = !on;
  $('#loadingText').textContent = text;
}

/** Modal dialog. buttons: [{label, value, cls}] → resolves value (or null on backdrop). */
export function dialog(title, body, buttons = [{ label: 'OK', value: true, cls: 'primary' }]) {
  return new Promise((resolve) => {
    const m = $('#modal');
    $('#modalTitle').textContent = title;
    const b = $('#modalBody'); b.innerHTML = '';
    if (typeof body === 'string') b.append(h('p', { style: { margin: 0, lineHeight: 1.5 } }, body)); else if (body) b.append(body);
    const acts = $('#modalActions'); acts.innerHTML = ''; acts.className = 'modal-actions';
    const close = (v) => { m.hidden = true; m.onclick = null; dialog.active = null; resolve(v); };
    for (const btn of buttons) acts.append(h('button', { class: btn.cls || '', onclick: () => close(typeof btn.value === 'function' ? btn.value() : btn.value) }, btn.label));
    m.onclick = (e) => { if (e.target === m) close(null); };
    dialog.active = () => close(null);
    m.hidden = false;
    const inp = b.querySelector('input,textarea'); if (inp) setTimeout(() => inp.focus(), 50);
  });
}
dialog.active = null;

export async function prompt(title, label, value = '', type = 'text') {
  const inp = h('input', { type, value });
  const body = h('div', {}, label ? h('p', { style: { margin: '0 0 8px', color: 'var(--muted)' } }, label) : null, inp);
  inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') $('#modalActions button.primary').click(); });
  return dialog(title, body, [{ label: 'Cancel', value: null }, { label: 'OK', value: () => inp.value, cls: 'primary' }]);
}

export function fmtSize(n) {
  if (n == null) return '';
  if (n < 1024) return n + ' B';
  if (n < 1048576) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1048576).toFixed(1) + ' MB';
}

export function debounce(fn, ms) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }

// ---------------- XML ----------------
export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  s: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  xml: 'http://www.w3.org/XML/1998/namespace',
};
export const parseXml = (str) => new DOMParser().parseFromString(str, 'application/xml');
export function serializeXml(doc) {
  let s = new XMLSerializer().serializeToString(doc);
  if (!s.startsWith('<?xml')) s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s;
  return s;
}
export const kids = (el, ns, local) => el ? Array.from(el.children).filter((c) => c.namespaceURI === ns && (!local || c.localName === local)) : [];
export const kid = (el, ns, local) => (el ? Array.from(el.children).find((c) => c.namespaceURI === ns && c.localName === local) : null) || null;
export const desc = (el, ns, local) => el ? Array.from(el.getElementsByTagNameNS(ns, local)) : [];
export function path(el, ...steps) { // steps: [ns, local]
  let cur = el;
  for (const [ns, l] of steps) { cur = kid(cur, ns, l); if (!cur) return null; }
  return cur;
}
export const at = (el, name, ns) => (el ? (ns ? el.getAttributeNS(ns, name) : el.getAttribute(name)) : null);

/** Read the relationships file for a part (e.g. 'word/document.xml') → Map id → {target(abs path), type, external} */
export async function readRels(zip, partPath) {
  const dir = partPath.substring(0, partPath.lastIndexOf('/') + 1);
  const relPath = dir + '_rels/' + partPath.substring(dir.length) + '.rels';
  const map = new Map();
  const f = zip.file(relPath);
  if (!f) return map;
  const doc = parseXml(await f.async('string'));
  for (const r of desc(doc, NS.rel, 'Relationship')) {
    const ext = r.getAttribute('TargetMode') === 'External';
    const t = r.getAttribute('Target');
    map.set(r.getAttribute('Id'), { target: ext ? t : resolvePath(dir, t), type: r.getAttribute('Type'), external: ext });
  }
  return map;
}
export function resolvePath(dir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dir + target).split('/');
  const out = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p); }
  return out.join('/');
}
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/emf', wmf: 'image/wmf' };
export async function zipImageUrl(zip, p, cache) {
  if (cache && cache.has(p)) return cache.get(p);
  const f = zip.file(p);
  let url = null;
  if (f) {
    const ext = p.split('.').pop().toLowerCase();
    if (ext !== 'emf' && ext !== 'wmf') url = URL.createObjectURL(new Blob([await f.async('uint8array')], { type: MIME[ext] || 'application/octet-stream' }));
  }
  cache && cache.set(p, url);
  return url;
}

// --------- Editable text <-> OOXML runs ---------
/**
 * Walk an edited contenteditable element and split it into blocks (paragraphs).
 * Each segment remembers which original run it came from (data-r) plus bold/italic/underline added by the user.
 * Elements with data-keep are preserved verbatim (images, fields).
 */
export function extractBlocks(root) {
  const blocks = [];
  let cur = null, pending = false;
  const newBlock = (p) => { cur = { p: p ?? null, segs: [] }; blocks.push(cur); pending = false; };
  const ensure = () => { if (pending) newBlock(null); };
  newBlock(root.dataset.p != null ? +root.dataset.p : null);
  const isLastMeaningful = (n) => { let s = n.nextSibling; while (s) { if (s.nodeType === 1 || (s.nodeType === 3 && s.data.length)) return false; s = s.nextSibling; } return true; };
  const walk = (node, ctx) => {
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { if (n.data.length) { ensure(); cur.segs.push({ text: n.data.replace(/ /g, ' '), ...ctx }); } continue; }
      if (n.nodeType !== 1) continue;
      if (n.tagName === 'BR') { if (!isLastMeaningful(n)) { ensure(); pending = true; } continue; }
      if (n.dataset.keep != null) { ensure(); cur.segs.push({ keep: +n.dataset.keep }); continue; }
      const c = { ...ctx };
      if (n.dataset.r != null) c.r = +n.dataset.r;
      const st = n.style || {};
      if (n.tagName === 'B' || n.tagName === 'STRONG' || st.fontWeight === 'bold' || +st.fontWeight >= 600) c.b = true;
      if (n.tagName === 'I' || n.tagName === 'EM' || st.fontStyle === 'italic') c.i = true;
      if (n.tagName === 'U' || /underline/.test(st.textDecoration || '')) c.u = true;
      if (n.tagName === 'DIV' || n.tagName === 'P' || n.tagName === 'LI') {
        if (cur.segs.length === 0 && !pending) { if (cur.p == null && n.dataset.p != null) cur.p = +n.dataset.p; }
        else newBlock(n.dataset.p != null ? +n.dataset.p : null);
        walk(n, c);
        pending = true;
      } else walk(n, c);
    }
  };
  walk(root, {});
  // merge adjacent segments with identical formatting
  for (const b of blocks) {
    const m = [];
    for (const s of b.segs) {
      const last = m[m.length - 1];
      if (last && s.text != null && last.text != null && last.r === s.r && !!last.b === !!s.b && !!last.i === !!s.i && !!last.u === !!s.u) last.text += s.text;
      else m.push({ ...s });
    }
    b.segs = m;
  }
  return blocks;
}
export const blocksSignature = (blocks) => JSON.stringify(blocks);

/**
 * Build OOXML run elements for a block.
 * flavor 'w' = WordprocessingML (w:r/w:rPr/w:t), 'a' = DrawingML (a:r/a:rPr/a:t, used by PowerPoint).
 * runs: original run elements indexed by data-r.
 */
export function buildRuns(xdoc, block, runs, flavor) {
  const ns = flavor === 'w' ? NS.w : NS.a;
  const out = [];
  let lastTpl = runs.find((r) => r && r.localName === 'r') || null;
  const mk = (local) => xdoc.createElementNS(ns, flavor + ':' + local);
  const tplRPr = (tpl) => {
    const rpr = tpl && kid(tpl, ns, 'rPr');
    return rpr ? rpr.cloneNode(true) : (flavor === 'a' ? mk('rPr') : null);
  };
  const applyFmt = (rpr, s) => {
    if (!s.b && !s.i && !s.u) return rpr;
    if (flavor === 'a') {
      rpr = rpr || mk('rPr');
      if (s.b) rpr.setAttribute('b', '1');
      if (s.i) rpr.setAttribute('i', '1');
      if (s.u) rpr.setAttribute('u', 'sng');
      return rpr;
    }
    rpr = rpr || mk('rPr');
    // schema order inside w:rPr: rStyle, rFonts, b, bCs, i, iCs, caps..., u ...
    const setOn = (local, val) => {
      let e = kid(rpr, ns, local);
      if (!e) {
        e = mk(local);
        const order = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u'];
        const idx = order.indexOf(local);
        const before = Array.from(rpr.children).find((c) => { const j = order.indexOf(c.localName); return j > idx || j === -1; });
        rpr.insertBefore(e, before || null);
      }
      if (val) e.setAttributeNS(ns, 'w:val', val); else e.removeAttributeNS(ns, 'val');
    };
    if (s.b) setOn('b');
    if (s.i) setOn('i');
    if (s.u) setOn('u', 'single');
    return rpr;
  };
  for (const s of block.segs) {
    if (s.keep != null) { if (runs[s.keep]) out.push(runs[s.keep].cloneNode(true)); continue; }
    const tpl = (s.r != null && runs[s.r] && runs[s.r].localName === 'r') ? runs[s.r] : lastTpl;
    if (tpl) lastTpl = tpl;
    const rprBase = tplRPr(tpl);
    const pieces = s.text.split('\n');
    pieces.forEach((piece, i) => {
      if (i > 0) {
        if (flavor === 'a') { const br = mk('br'); const rp = tplRPr(tpl); if (rp) br.append(rp); out.push(br); }
        else { const r = mk('r'); const rp = rprBase && rprBase.cloneNode(true); if (rp) r.append(applyFmt(rp, s)); r.append(mk('br')); out.push(r); }
      }
      if (!piece.length) return;
      const r = mk('r');
      const rp = applyFmt(rprBase && rprBase.cloneNode(true), s);
      if (rp) r.append(rp);
      if (flavor === 'w') {
        piece.split('\t').forEach((t, j) => {
          if (j > 0) r.append(mk('tab'));
          if (t.length) { const te = mk('t'); te.setAttributeNS(NS.xml, 'xml:space', 'preserve'); te.textContent = t; r.append(te); }
        });
      } else {
        const te = mk('t'); te.textContent = piece; r.append(te);
      }
      out.push(r);
    });
  }
  return out;
}

// ------------- Pinch-to-zoom for a scroll container -------------
/**
 * Calls onZoom(scale, phase) where phase is 'move' (live, CSS preview) or 'end'.
 * Keeps the point between the fingers roughly stable.
 */
export function enablePinch(scroller, getZoom, onZoom, min = 0.3, max = 6) {
  let start = null;
  const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  const mid = (t) => ({ x: (t[0].clientX + t[1].clientX) / 2, y: (t[0].clientY + t[1].clientY) / 2 });
  scroller.addEventListener('touchstart', (e) => {
    if (e.touches.length === 2) {
      const r = scroller.getBoundingClientRect(); const m = mid(e.touches);
      start = { d: dist(e.touches), z: getZoom(), mx: m.x - r.left, my: m.y - r.top, sl: scroller.scrollLeft, st: scroller.scrollTop, last: getZoom() };
    }
  }, { passive: true });
  scroller.addEventListener('touchmove', (e) => {
    if (!start || e.touches.length !== 2) return;
    e.preventDefault();
    const z = Math.min(max, Math.max(min, start.z * dist(e.touches) / start.d));
    start.last = z;
    onZoom(z, 'move', start);
  }, { passive: false });
  const end = (e) => {
    if (start && e.touches.length < 2) { const s = start; start = null; onZoom(s.last, 'end', s); }
  };
  scroller.addEventListener('touchend', end);
  scroller.addEventListener('touchcancel', end);
  // Ctrl + wheel on desktop
  scroller.addEventListener('wheel', (e) => {
    if (!e.ctrlKey) return;
    e.preventDefault();
    const r = scroller.getBoundingClientRect();
    const s = { z: getZoom(), mx: e.clientX - r.left, my: e.clientY - r.top, sl: scroller.scrollLeft, st: scroller.scrollTop };
    onZoom(Math.min(max, Math.max(min, s.z * (e.deltaY < 0 ? 1.15 : 1 / 1.15))), 'end', s);
  }, { passive: false });
}
/** After content got scaled from s.z to z, scroll so the pinch focus point stays put. */
export function keepFocus(scroller, s, z) {
  const k = z / s.z;
  scroller.scrollLeft = (s.sl + s.mx) * k - s.mx;
  scroller.scrollTop = (s.st + s.my) * k - s.my;
}

/** Wrap content into a "zoom box": sizes the outer box to scaled dims so scrolling works with transform. */
export function base64FromBytes(bytes) {
  let s = '';
  const CH = 0x8000;
  for (let i = 0; i < bytes.length; i += CH) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
  return btoa(s);
}

/** Highlight occurrences of `q` inside element text nodes with <mark class="hit">. Returns marks. */
export function markText(root, q) {
  clearMarks(root);
  if (!q) return [];
  const ql = q.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const nodes = []; let n;
  while ((n = walker.nextNode())) if (n.data.toLowerCase().includes(ql)) nodes.push(n);
  const marks = [];
  for (const t of nodes) {
    let node = t;
    while (node) {
      const i = node.data.toLowerCase().indexOf(ql);
      if (i < 0) break;
      const m = node.splitText(i);
      const rest = m.splitText(q.length);
      const mk = document.createElement('mark'); mk.className = 'hit';
      m.parentNode.replaceChild(mk, m); mk.append(m);
      marks.push(mk);
      node = rest;
    }
  }
  return marks;
}
export function clearMarks(root) {
  for (const m of root.querySelectorAll('mark.hit')) { const p = m.parentNode; while (m.firstChild) p.insertBefore(m.firstChild, m); p.removeChild(m); p.normalize(); }
}
