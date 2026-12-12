// PDF viewer (pdf.js) with annotation tools (pen, highlighter, text) saved via pdf-lib.
import { h, enablePinch, keepFocus, loadPdfLib, prompt, dialog } from '../util.js';

let pdfjsP;
const loadPdfjs = () => (pdfjsP ||= import('../../lib/pdfjs/pdf.min.mjs').then((m) => {
  m.GlobalWorkerOptions.workerSrc = new URL('../../lib/pdfjs/pdf.worker.min.mjs', import.meta.url).href;
  return m;
}));

const SIZES = { S: { pen: 1.2, hl: 9, text: 10 }, M: { pen: 2.5, hl: 14, text: 14 }, L: { pen: 5, hl: 22, text: 20 } };

export default class PdfViewer {
  constructor({ host, doc, app }) {
    Object.assign(this, { host, doc, app });
    this.canEdit = true; this.editLabel = 'Annotate'; this.mime = 'application/pdf';
    this.zoom = 1; this.pages = []; this.anns = new Map(); this.undo = [];
    this.tool = 'pen'; this.color = '#e53935'; this.size = 'M';
    this.textCache = new Map();
    this.hit = null;
  }

  async open(keepScroll) {
    const pdfjs = this.pdfjs = await loadPdfjs();
    const task = pdfjs.getDocument({
      data: this.doc.bytes.slice(),
      cMapUrl: new URL('../../lib/pdfjs/cmaps/', import.meta.url).href, cMapPacked: true,
      standardFontDataUrl: new URL('../../lib/pdfjs/standard_fonts/', import.meta.url).href,
      isEvalSupported: false, enableXfa: false,
    });
    task.onPassword = async (update, reason) => {
      this.app.loading(false);
      const pw = await prompt(reason === 2 ? 'Wrong password' : 'Password needed', 'This PDF is password-protected.', '', 'password');
      if (pw == null) { task.destroy(); return; }
      this.encrypted = true;
      this.app.loading(true);
      update(pw);
    };
    this.pdf = await task.promise;
    if (this.encrypted) { this.canEdit = false; }
    const first = await this.pdf.getPage(1);
    const vp1 = first.getViewport({ scale: 1 });
    this.defaultSize = { w: vp1.width, h: vp1.height };
    this.pages = [];
    for (let i = 0; i < this.pdf.numPages; i++) this.pages.push({ i, w: vp1.width, h: vp1.height, page: i === 0 ? first : null, vp1: i === 0 ? vp1 : null, el: null, canvas: null, ann: null, task: null, rendered: 0 });

    this.list = h('div', { class: 'pdf-pages' });
    this.host.append(this.list);
    for (const p of this.pages) {
      p.el = h('div', { class: 'pdf-page', 'data-i': p.i }, h('span', { class: 'pnum' }, String(p.i + 1)));
      this.list.append(p.el);
    }
    this.layout();
    this.io = new IntersectionObserver((ents) => {
      for (const e of ents) {
        const p = this.pages[+e.target.dataset.i];
        p.visible = e.isIntersecting;
        if (e.isIntersecting) this.renderPage(p); else this.releasePage(p);
      }
    }, { root: this.host, rootMargin: '800px 0px' });
    for (const p of this.pages) this.io.observe(p.el);

    // page badge
    this.onScroll = () => {
      const mid = this.host.scrollTop + this.host.clientHeight / 3;
      let lo = 0, hi = this.pages.length - 1;
      while (lo < hi) { const m = (lo + hi + 1) >> 1; if (this.pages[m].el.offsetTop <= mid) lo = m; else hi = m - 1; }
      this.app.badge(`${lo + 1} / ${this.pages.length}`);
      clearTimeout(this.badgeT); this.badgeT = setTimeout(() => this.app.badge(null), 1500);
    };
    this.host.addEventListener('scroll', this.onScroll, { passive: true });

    if (!this.pinchBound) {
      this.pinchBound = true;
      enablePinch(this.host, () => this.zoom, (z, phase, s) => {
        if (phase === 'move') { this.list.style.zoom = z / s.z; keepFocus(this.host, s, z); }
        else { this.list.style.zoom = ''; this.setZoom(z, s); }
      }, 0.5, 6);
    }
    this.app.zoomControls((a) => {
      const z = a === 'fit' ? 1 : Math.max(0.5, Math.min(6, this.zoom * (a === '+' ? 1.25 : 0.8)));
      this.setZoom(z, { z: this.zoom, mx: this.host.clientWidth / 2, my: this.host.clientHeight / 2, sl: this.host.scrollLeft, st: this.host.scrollTop });
    });
    this.onResize = () => this.layout(true);
    window.addEventListener('resize', this.onResize);
    if (keepScroll) { this.host.scrollTop = keepScroll.top; }
    this.loadSizes();
  }

  async loadSizes() { // real sizes of every page (mixed page sizes)
    for (const p of this.pages) {
      if (this.destroyed) return;
      if (!p.vp1) { const pg = await this.pdf.getPage(p.i + 1); p.page = pg; p.vp1 = pg.getViewport({ scale: 1 }); }
      if (Math.abs(p.vp1.width - p.w) > 0.5 || Math.abs(p.vp1.height - p.h) > 0.5) { p.w = p.vp1.width; p.h = p.vp1.height; this.sizePage(p); }
    }
  }

  get scale() { return this.fit * this.zoom; }
  layout(rerender) {
    const avail = Math.max(200, this.host.clientWidth - 16);
    this.fit = avail / this.defaultSize.w;
    for (const p of this.pages) this.sizePage(p);
    if (rerender) for (const p of this.pages) if (p.visible) { p.rendered = 0; this.renderPage(p); }
  }
  sizePage(p) {
    p.el.style.width = Math.floor(p.w * this.scale) + 'px';
    p.el.style.height = Math.floor(p.h * this.scale) + 'px';
  }
  setZoom(z, s) {
    this.zoom = z;
    for (const p of this.pages) this.sizePage(p);
    keepFocus(this.host, s, z);
    for (const p of this.pages) if (p.visible) { this.renderPage(p); }
  }

  async renderPage(p) {
    const scale = this.scale;
    if (p.rendered === scale) return;
    if (p.task) { p.task.cancel(); p.task = null; }
    if (!p.page) { p.page = await this.pdf.getPage(p.i + 1); p.vp1 = p.page.getViewport({ scale: 1 }); }
    if (this.destroyed) return;
    const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
    // limit canvas memory: max ~16M pixels
    let rs = scale * dpr;
    const px = p.vp1.width * p.vp1.height * rs * rs;
    if (px > 16e6) rs *= Math.sqrt(16e6 / px);
    const vp = p.page.getViewport({ scale: rs });
    const c = h('canvas', { class: 'pdf-c' });
    c.width = Math.floor(vp.width); c.height = Math.floor(vp.height);
    const task = p.page.render({ canvasContext: c.getContext('2d', { alpha: false }), viewport: vp });
    p.task = task;
    try { await task.promise; } catch (e) { if (e && e.name === 'RenderingCancelledException') return; console.warn(e); return; }
    if (p.task !== task) return;
    p.task = null;
    if (p.canvas) p.canvas.replaceWith(c); else p.el.prepend(c);
    p.canvas = c; p.rendered = scale;
    this.ensureAnnLayer(p);
    this.drawAnns(p);
    if (this.hit && this.hit.page === p.i) this.drawHit();
  }
  releasePage(p) {
    if (p.task) { p.task.cancel(); p.task = null; }
    if (p.canvas) { p.canvas.width = 0; p.canvas.height = 0; p.canvas.remove(); p.canvas = null; }
    p.rendered = 0;
  }

  // ---------- annotations ----------
  ensureAnnLayer(p) {
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const w = Math.floor(p.w * this.scale), hgt = Math.floor(p.h * this.scale);
    if (!p.ann) {
      p.ann = h('canvas', { class: 'ann-c' });
      p.el.append(p.ann);
      this.bindDrawing(p);
    }
    p.ann.width = Math.max(1, Math.floor(w * dpr)); p.ann.height = Math.max(1, Math.floor(hgt * dpr));
    p.annDpr = dpr;
    p.el.classList.toggle('drawing', this.app.editing && this.tool !== 'hand');
  }
  toCss(p, x, y) { const [vx, vy] = p.vp1.convertToViewportPoint(x, y); return [vx * this.scale, vy * this.scale]; }
  toPdf(p, cx, cy) { return p.vp1.convertToPdfPoint(cx / this.scale, cy / this.scale); }
  drawAnns(p, extra) {
    if (!p.ann) return;
    const ctx = p.ann.getContext('2d');
    ctx.setTransform(p.annDpr, 0, 0, p.annDpr, 0, 0);
    ctx.clearRect(0, 0, p.ann.width, p.ann.height);
    const list = (this.anns.get(p.i) || []).concat(extra ? [extra] : []);
    for (const a of list) {
      if (a.type === 'stroke') {
        ctx.save();
        ctx.globalAlpha = a.alpha; ctx.strokeStyle = a.color; ctx.lineWidth = a.width * this.scale;
        ctx.lineCap = a.alpha < 1 ? 'butt' : 'round'; ctx.lineJoin = 'round';
        ctx.beginPath();
        a.pts.forEach(([x, y], k) => { const [cx, cy] = this.toCss(p, x, y); k ? ctx.lineTo(cx, cy) : ctx.moveTo(cx, cy); });
        if (a.pts.length === 1) { const [cx, cy] = this.toCss(p, ...a.pts[0]); ctx.lineTo(cx + 0.1, cy); }
        ctx.stroke(); ctx.restore();
      } else if (a.type === 'text') {
        const [cx, cy] = this.toCss(p, a.x, a.y);
        const fs = a.size * this.scale;
        ctx.save(); ctx.fillStyle = a.color; ctx.font = `${fs}px sans-serif`; ctx.textBaseline = 'top';
        a.text.split('\n').forEach((line, k) => ctx.fillText(line, cx, cy + k * fs * 1.2));
        ctx.restore();
      }
    }
  }
  bindDrawing(p) {
    let cur = null, pid = null;
    const pos = (e) => { const r = p.ann.getBoundingClientRect(); return [(e.clientX - r.left) * (p.ann.offsetWidth / r.width), (e.clientY - r.top) * (p.ann.offsetHeight / r.height)]; };
    p.ann.addEventListener('pointerdown', async (e) => {
      if (!this.app.editing || this.tool === 'hand') return;
      if (pid != null) { cur = null; pid = null; this.drawAnns(p); return; } // second finger → cancel
      const [cx, cy] = pos(e);
      if (this.tool === 'text') {
        e.preventDefault();
        const txt = await prompt('Add text', 'Type the text to place on the page:');
        if (!txt) return;
        const [x, y] = this.toPdf(p, cx, cy);
        this.addAnn(p, { type: 'text', text: txt, x, y, size: SIZES[this.size].text, color: this.color });
        return;
      }
      pid = e.pointerId; p.ann.setPointerCapture(pid);
      const hl = this.tool === 'hl';
      cur = { type: 'stroke', color: hl ? (this.color === '#e53935' ? '#ffeb3b' : this.color) : this.color, alpha: hl ? 0.38 : 1, width: SIZES[this.size][hl ? 'hl' : 'pen'], pts: [this.toPdf(p, cx, cy)] };
      this.drawAnns(p, cur);
    });
    p.ann.addEventListener('pointermove', (e) => {
      if (!cur || e.pointerId !== pid) return;
      const evs = e.getCoalescedEvents ? e.getCoalescedEvents() : [e];
      for (const ev of evs) cur.pts.push(this.toPdf(p, ...pos(ev)));
      this.drawAnns(p, cur);
    });
    const end = (e) => {
      if (e.pointerId !== pid) return;
      pid = null;
      if (cur) { this.addAnn(p, cur); cur = null; }
    };
    p.ann.addEventListener('pointerup', end);
    p.ann.addEventListener('pointercancel', (e) => { if (e.pointerId === pid) { pid = null; cur = null; this.drawAnns(p); } });
  }
  addAnn(p, a) {
    if (!this.anns.has(p.i)) this.anns.set(p.i, []);
    this.anns.get(p.i).push(a);
    this.undo.push(p.i);
    this.drawAnns(p);
    this.app.setDirty(true);
  }

  setEditing(on) {
    const tb = this.app.toolbar();
    tb.innerHTML = '';
    if (on) {
      const toolBtn = (id, label) => h('button', { class: 'tb' + (this.tool === id ? ' on' : ''), 'data-tool': id, onclick: () => { this.tool = id; this.refreshTools(); } }, label);
      const color = h('input', { type: 'color', value: this.color, 'aria-label': 'Colour' });
      color.addEventListener('input', () => { this.color = color.value; });
      const sizeBtn = h('button', { class: 'tb', onclick: () => { this.size = { S: 'M', M: 'L', L: 'S' }[this.size]; sizeBtn.textContent = 'Size ' + this.size; } }, 'Size ' + this.size);
      tb.append(toolBtn('pen', '✏️ Pen'), toolBtn('hl', '🖍️ Highlight'), toolBtn('text', 'T Text'), toolBtn('hand', '✋ Scroll'),
        h('span', { class: 'tb-sep' }), h('label', { class: 'tb' }, color), sizeBtn,
        h('span', { class: 'tb-sep' }), h('button', { class: 'tb', onclick: () => this.doUndo() }, '↶ Undo'));
      this.app.toast('Draw with one finger · pinch with two to zoom');
    }
    this.app.showToolbar(on);
    this.refreshTools();
  }
  refreshTools() {
    for (const b of this.app.toolbar().querySelectorAll('[data-tool]')) b.classList.toggle('on', b.dataset.tool === this.tool);
    for (const p of this.pages) p.el.classList.toggle('drawing', this.app.editing && this.tool !== 'hand');
  }
  doUndo() {
    const i = this.undo.pop();
    if (i == null) return this.app.toast('Nothing to undo');
    this.anns.get(i).pop();
    this.drawAnns(this.pages[i]);
    if (!this.undo.length) this.app.setDirty(false);
  }

  async save() {
    const PDFLib = await loadPdfLib();
    const { PDFDocument, rgb, LineCapStyle } = PDFLib;
    let pdf;
    try { pdf = await PDFDocument.load(this.doc.bytes, { updateMetadata: false }); }
    catch (e) { throw new Error('This PDF is protected or damaged, so changes can’t be written into it. (' + e.message + ')'); }
    const pages = pdf.getPages();
    const hex = (c) => rgb(parseInt(c.slice(1, 3), 16) / 255, parseInt(c.slice(3, 5), 16) / 255, parseInt(c.slice(5, 7), 16) / 255);
    for (const [i, list] of this.anns) {
      const page = pages[i];
      for (const a of list) {
        if (a.type === 'stroke') {
          let d = '';
          a.pts.forEach(([x, y], k) => { d += (k ? ' L ' : 'M ') + x.toFixed(2) + ' ' + (-y).toFixed(2); });
          if (a.pts.length === 1) d += ` L ${(a.pts[0][0] + 0.1).toFixed(2)} ${(-a.pts[0][1]).toFixed(2)}`;
          page.drawSvgPath(d, { x: 0, y: 0, borderColor: hex(a.color), borderWidth: a.width, borderOpacity: a.alpha, borderLineCap: a.alpha < 1 ? LineCapStyle.Butt : LineCapStyle.Round });
        } else if (a.type === 'text') {
          // Render text to an image so any language/script works (Bengali, Hindi, …)
          const k = 4, lines = a.text.split('\n'), fs = a.size * k;
          const c = document.createElement('canvas'); const ctx = c.getContext('2d');
          ctx.font = `${fs}px sans-serif`;
          const w = Math.ceil(Math.max(...lines.map((l) => ctx.measureText(l).width))) + 4, hh = Math.ceil(lines.length * fs * 1.2) + 4;
          c.width = w; c.height = hh;
          ctx.font = `${fs}px sans-serif`; ctx.fillStyle = a.color; ctx.textBaseline = 'top';
          lines.forEach((l, j) => ctx.fillText(l, 0, j * fs * 1.2));
          const png = await pdf.embedPng(await (await fetch(c.toDataURL('image/png'))).arrayBuffer());
          page.drawImage(png, { x: a.x, y: a.y - hh / k, width: w / k, height: hh / k });
        }
      }
    }
    const bytes = await pdf.save();
    return { bytes, mime: 'application/pdf' };
  }
  async afterSave(out) {
    // Reload so the saved annotations become part of the document.
    const top = this.host.scrollTop, zoom = this.zoom;
    this.destroy(true);
    this.host.innerHTML = '';
    this.anns = new Map(); this.undo = []; this.textCache = new Map(); this.destroyed = false;
    this.doc.bytes = out.bytes;
    await this.open({ top });
    if (zoom !== 1) this.setZoom(zoom, { z: 1, mx: 0, my: 0, sl: 0, st: top / zoom });
    this.setEditing(this.app.editing);
  }

  // ---------- find ----------
  async pageText(i) {
    if (!this.textCache.has(i)) {
      const pg = this.pages[i].page || (this.pages[i].page = await this.pdf.getPage(i + 1));
      if (!this.pages[i].vp1) this.pages[i].vp1 = pg.getViewport({ scale: 1 });
      const tc = await pg.getTextContent();
      let str = ''; const starts = [];
      for (const it of tc.items) { starts.push(str.length); str += (it.str || '') + (it.hasEOL ? '\n' : ''); }
      this.textCache.set(i, { items: tc.items, starts, lower: str.toLowerCase() });
    }
    return this.textCache.get(i);
  }
  async find(q) {
    this.hits = []; this.hit = null; this.drawHit();
    if (!q) return 0;
    const ql = q.toLowerCase();
    this.app.loading(true, 'Searching…');
    try {
      for (let i = 0; i < this.pages.length && this.hits.length < 2000; i++) {
        const t = await this.pageText(i);
        let k = t.lower.indexOf(ql);
        while (k >= 0) { this.hits.push({ page: i, start: k, end: k + ql.length }); k = t.lower.indexOf(ql, k + ql.length); }
      }
    } finally { this.app.loading(false); }
    return this.hits.length;
  }
  async findGo(n) {
    this.hit = this.hits[n];
    const p = this.pages[this.hit.page];
    await this.renderPage(p);
    this.drawHit();
    const mark = p.el.querySelector('.hl.cur');
    const y = p.el.offsetTop + (mark ? mark.offsetTop : 0) - this.host.clientHeight / 3;
    this.host.scrollTo({ top: Math.max(0, y) });
    const x = mark ? p.el.offsetLeft + mark.offsetLeft - this.host.clientWidth / 3 : 0;
    this.host.scrollLeft = Math.max(0, x);
  }
  drawHit() {
    for (const l of this.host.querySelectorAll('.pdf-text-layer')) l.remove();
    if (!this.hit) return;
    const p = this.pages[this.hit.page];
    const t = this.textCache.get(p.i); if (!t || !p.vp1) return;
    const layer = h('div', { class: 'pdf-text-layer' });
    const vp = p.vp1.clone({ scale: this.scale });
    t.items.forEach((it, j) => {
      const s = t.starts[j], e = s + (it.str || '').length;
      if (e <= this.hit.start || s >= this.hit.end || !it.str) return;
      const tx = this.pdfjs.Util.transform(vp.transform, it.transform);
      const fh = Math.hypot(tx[2], tx[3]);
      const w = it.width * this.scale;
      const a = Math.max(0, this.hit.start - s) / it.str.length, b = Math.min(it.str.length, this.hit.end - s) / it.str.length;
      layer.append(h('span', { class: 'hl cur', style: { left: tx[4] + w * a + 'px', top: tx[5] - fh + 'px', width: Math.max(4, w * (b - a)) + 'px', height: fh * 1.15 + 'px' } }));
    });
    p.el.append(layer);
  }

  info() {
    return [['Pages', this.pages.length], ['Page size', `${Math.round(this.defaultSize.w / 72 * 25.4)} × ${Math.round(this.defaultSize.h / 72 * 25.4)} mm`]];
  }
  destroy(keepState) {
    this.destroyed = true;
    this.io && this.io.disconnect();
    this.host.removeEventListener('scroll', this.onScroll);
    window.removeEventListener('resize', this.onResize);
    for (const p of this.pages) this.releasePage(p);
    this.pdf && this.pdf.destroy();
    if (!keepState) this.app.badge(null);
  }
}
