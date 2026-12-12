// Word (.docx) viewer + editor.
// View: docx-preview (page-accurate rendering). Edit: our own editor that maps every edited paragraph
// back onto the original WordprocessingML, so untouched content (styles, images, tables, headers) is preserved.
import { h, loadJSZip, loadScript, NS, parseXml, serializeXml, kid, kids, desc, readRels, zipImageUrl,
  extractBlocks, blocksSignature, buildRuns, enablePinch, markText, clearMarks } from '../util.js';

const W = NS.w;
const HL = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#00008b', darkCyan: '#008b8b', darkGreen: '#006400', darkMagenta: '#8b008b', darkRed: '#8b0000', darkYellow: '#808000', darkGray: '#a9a9a9', lightGray: '#d3d3d3', black: '#000000' };
const on = (el) => el && !['0', 'false', 'off'].includes(el.getAttributeNS(W, 'val') || el.getAttribute('w:val') || '');
const wval = (el) => el ? (el.getAttributeNS(W, 'val') || el.getAttribute('w:val')) : null;
const wa = (el, n) => el ? (el.getAttributeNS(W, n) || el.getAttribute('w:' + n)) : null;
const twipsPx = (t) => (+t || 0) / 15;

export default class DocxViewer {
  constructor({ host, doc, app }) {
    Object.assign(this, { host, doc, app });
    this.canEdit = true; this.mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    this.zoom = 1; this.leaveEditOnBack = true;
  }

  async open() {
    await loadJSZip();
    await loadScript('lib/docx-preview.min.js');
    this.view = h('div', { class: 'docx-view' });
    this.styleHost = h('div');
    this.host.append(this.styleHost, this.view);
    await this.renderView(this.doc.bytes);
    enablePinch(this.host, () => this.zoom, (z) => { this.zoom = z; this.applyZoom(); }, 0.4, 5);
    this.app.zoomControls((a) => { this.zoom = a === 'fit' ? 1 : Math.max(0.4, Math.min(5, this.zoom * (a === '+' ? 1.25 : 0.8))); this.applyZoom(); });
    this.onResize = () => this.applyZoom();
    window.addEventListener('resize', this.onResize);
    this.readBtn = h('button', { 'aria-label': 'Reading view', style: { fontSize: '13px', fontWeight: 600 }, onclick: () => this.toggleReading() }, 'Read');
    document.getElementById('zoomCtl').prepend(this.readBtn);
    // phones: start in reading view so text is readable without zooming
    if (this.host.clientWidth < 600 && this.viewOk) { this.reading = true; await this.showMode(); }
  }

  async renderView(bytes) {
    this.view.innerHTML = ''; this.styleHost.innerHTML = '';
    try {
      await window.docx.renderAsync(bytes, this.view, this.styleHost, {
        className: 'docx', inWrapper: true, breakPages: true, experimental: true, renderHeaders: true, renderFooters: true,
        renderFootnotes: true, renderEndnotes: true, useBase64URL: false, ignoreLastRenderedPageBreak: true,
      });
      this.viewOk = true;
    } catch (e) {
      console.warn('docx-preview failed, using simple renderer', e);
      this.viewOk = false;
      if (!this.editWrap) { await this.loadModel(bytes); this.view.append(this.renderEditor(false)); }
      else { const c = this.paper.cloneNode(true); c.querySelectorAll('[contenteditable]').forEach((e) => (e.contentEditable = 'false')); this.view.append(c); }
    }
    this.applyZoom();
  }

  applyZoom() {
    const target = (this.app.editing || this.reading) ? this.editWrap : this.view;
    if (!target) return;
    if (target === this.view && this.viewOk) {
      const secs = this.view.querySelectorAll('section.docx');
      let maxW = 0; secs.forEach((s) => (maxW = Math.max(maxW, s.offsetWidth)));
      const fit = maxW ? Math.min(1.2, (this.host.clientWidth - 12) / maxW) : 1;
      this.view.style.zoom = fit * this.zoom;
    } else {
      target.style.zoom = this.zoom;
    }
  }

  // ---------------- model / editor ----------------
  async loadModel(bytes) {
    const JSZip = await loadJSZip();
    this.zip = await JSZip.loadAsync(bytes);
    const rootRels = await readRels(this.zip, '');
    let docPath = 'word/document.xml';
    for (const r of rootRels.values()) if (r.type.endsWith('/officeDocument')) docPath = r.target;
    this.docPath = docPath;
    this.xml = parseXml(await this.zip.file(docPath).async('string'));
    this.rels = await readRels(this.zip, docPath);
    this.imgCache = new Map();
    // styles
    this.styles = new Map(); this.defRPr = null; this.defPPr = null;
    const sf = this.zip.file('word/styles.xml');
    if (sf) {
      const sx = parseXml(await sf.async('string'));
      const dd = desc(sx, W, 'docDefaults')[0];
      if (dd) { this.defRPr = desc(dd, W, 'rPr')[0] || null; this.defPPr = desc(dd, W, 'pPr')[0] || null; }
      for (const s of desc(sx, W, 'style')) {
        this.styles.set(wa(s, 'styleId'), { type: wa(s, 'type'), basedOn: wval(kid(s, W, 'basedOn')), rPr: kid(s, W, 'rPr'), pPr: kid(s, W, 'pPr'), def: wa(s, 'default') === '1' });
      }
      for (const [id, s] of this.styles) if (s.def && s.type === 'paragraph') this.defaultPStyle = id;
    }
    // numbering
    this.nums = new Map();
    const nf = this.zip.file('word/numbering.xml');
    if (nf) {
      const nx = parseXml(await nf.async('string'));
      const abs = new Map();
      for (const a of desc(nx, W, 'abstractNum')) {
        const lv = new Map();
        for (const l of kids(a, W, 'lvl')) lv.set(+wa(l, 'ilvl'), { fmt: wval(kid(l, W, 'numFmt')) || 'decimal', text: wval(kid(l, W, 'lvlText')) || '', start: +(wval(kid(l, W, 'start')) || 1), pPr: kid(l, W, 'pPr') });
        abs.set(wa(a, 'abstractNumId'), lv);
      }
      for (const n of kids(nx.documentElement, W, 'num')) this.nums.set(wa(n, 'numId'), abs.get(wval(kid(n, W, 'abstractNumId'))));
    }
  }

  styleChain(id) {
    const chain = []; const seen = new Set();
    while (id && this.styles.has(id) && !seen.has(id)) { seen.add(id); const s = this.styles.get(id); chain.unshift(s); id = s.basedOn; }
    return chain;
  }

  renderEditor(editable) {
    this.paras = [];
    this.counters = new Map();
    const body = desc(this.xml, W, 'body')[0];
    const paper = h('div', { class: 'docx-paper' });
    const sect = body && kid(body, W, 'sectPr');
    const pgSz = sect && kid(sect, W, 'pgSz');
    if (pgSz && wa(pgSz, 'w')) paper.style.width = `min(100%, ${twipsPx(wa(pgSz, 'w'))}px)`;
    if (body) this.renderChildren(body, paper);
    if (!this.paras.length) { // empty body → add a paragraph
      const p = this.xml.createElementNS(W, 'w:p');
      body.insertBefore(p, kid(body, W, 'sectPr'));
      paper.append(this.renderPara(p));
    }
    paper.addEventListener('input', () => this.app.setDirty(true));
    paper.addEventListener('keydown', (e) => this.onKey(e));
    this.paper = paper;
    for (const e of this.paras) e.sig = blocksSignature(extractBlocks(e.el));
    this.setEditable(editable);
    return paper;
  }
  setEditable(on) { for (const p of this.paras) p.el.contentEditable = on ? 'true' : 'false'; }

  onKey(e) {
    // Move between paragraphs with arrow keys / Backspace at start like a normal editor would
    const el = e.target.closest && e.target.closest('.wp'); if (!el) return;
    const i = this.paras.findIndex((p) => p.el === el);
    const sel = getSelection();
    const atStart = () => { const r = sel.getRangeAt(0).cloneRange(); r.selectNodeContents(el); r.setEnd(sel.anchorNode, sel.anchorOffset); return sel.isCollapsed && r.toString().length === 0; };
    const atEnd = () => { const r = sel.getRangeAt(0).cloneRange(); r.selectNodeContents(el); r.setStart(sel.anchorNode, sel.anchorOffset); return sel.isCollapsed && r.toString().length === 0; };
    const focusPara = (k, end) => { const t = this.paras[k]; if (!t) return; t.el.focus(); const r = document.createRange(); r.selectNodeContents(t.el); r.collapse(!end); sel.removeAllRanges(); sel.addRange(r); };
    if ((e.key === 'ArrowUp' || e.key === 'ArrowLeft') && atStart() && i > 0) { e.preventDefault(); focusPara(i - 1, true); }
    else if ((e.key === 'ArrowDown' || e.key === 'ArrowRight') && atEnd() && i < this.paras.length - 1) { e.preventDefault(); focusPara(i + 1, false); }
  }

  renderChildren(parentXml, parentEl) {
    for (const c of Array.from(parentXml.children)) {
      if (c.namespaceURI !== W) continue;
      if (c.localName === 'p') parentEl.append(this.renderPara(c));
      else if (c.localName === 'tbl') parentEl.append(this.renderTable(c));
      else if (c.localName === 'sdt') { const sc = kid(c, W, 'sdtContent'); if (sc) this.renderChildren(sc, parentEl); }
      else if (c.localName === 'customXml') this.renderChildren(c, parentEl);
    }
  }

  renderTable(tbl) {
    const table = h('table');
    const grid = kids(kid(tbl, W, 'tblGrid'), W, 'gridCol');
    if (grid.length) {
      const cg = h('colgroup');
      const total = grid.reduce((s, g) => s + (+wa(g, 'w') || 0), 0) || 1;
      for (const g of grid) cg.append(h('col', { style: { width: ((+wa(g, 'w') || 0) / total * 100).toFixed(2) + '%' } }));
      table.append(cg);
    }
    for (const tr of kids(tbl, W, 'tr')) {
      const row = h('tr');
      for (const tc of kids(tr, W, 'tc')) {
        const pr = kid(tc, W, 'tcPr');
        const td = h('td');
        const span = wval(kid(pr, W, 'gridSpan')); if (span) td.colSpan = +span;
        const vm = kid(pr, W, 'vMerge'); if (vm && wval(vm) !== 'restart') td.style.borderTopColor = 'transparent';
        const shd = kid(pr, W, 'shd'); const fill = wa(shd, 'fill'); if (fill && fill !== 'auto') td.style.background = '#' + fill;
        this.renderChildren(tc, td);
        row.append(td);
      }
      table.append(row);
    }
    return table;
  }

  collectRuns(p) {
    const runs = [];
    const walk = (el) => {
      for (const c of Array.from(el.children)) {
        if (c.namespaceURI !== W) continue;
        if (c.localName === 'r') runs.push(c);
        else if (['hyperlink', 'ins', 'smartTag', 'fldSimple', 'customXml', 'moveTo', 'dir', 'bdo'].includes(c.localName)) walk(c);
        else if (c.localName === 'sdt') { const sc = kid(c, W, 'sdtContent'); if (sc) walk(sc); }
      }
    };
    walk(p);
    return runs;
  }

  /** CSS for a w:rPr element. */
  rprCss(rPr, st) {
    if (!rPr) return st;
    const b = kid(rPr, W, 'b'); if (b) st.fontWeight = on(b) ? '700' : '400';
    const i = kid(rPr, W, 'i'); if (i) st.fontStyle = on(i) ? 'italic' : 'normal';
    const u = kid(rPr, W, 'u'); const s = kid(rPr, W, 'strike');
    const deco = [];
    if (u && wval(u) !== 'none') deco.push('underline');
    if (s && on(s)) deco.push('line-through');
    if (u || s) st.textDecoration = deco.join(' ') || 'none';
    const sz = wval(kid(rPr, W, 'sz')); if (sz) st.fontSize = (+sz / 2 * 4 / 3).toFixed(2) + 'px';
    const col = wval(kid(rPr, W, 'color')); if (col && col !== 'auto') st.color = '#' + col;
    const hl = wval(kid(rPr, W, 'highlight')); if (hl && HL[hl]) st.background = HL[hl];
    const shd = wa(kid(rPr, W, 'shd'), 'fill'); if (shd && shd !== 'auto') st.background = '#' + shd;
    const va = wval(kid(rPr, W, 'vertAlign')); if (va === 'superscript') { st.verticalAlign = 'super'; st.fontSize = '0.7em'; } else if (va === 'subscript') { st.verticalAlign = 'sub'; st.fontSize = '0.7em'; }
    const f = kid(rPr, W, 'rFonts'); const fam = f && (wa(f, 'ascii') || wa(f, 'hAnsi')); if (fam) st.fontFamily = `"${fam}", Calibri, Carlito, Arial, sans-serif`;
    const caps = kid(rPr, W, 'caps'); if (caps && on(caps)) st.textTransform = 'uppercase';
    const vanish = kid(rPr, W, 'vanish'); if (vanish && on(vanish)) st.display = 'none';
    return st;
  }

  renderPara(p) {
    const pPr = kid(p, W, 'pPr');
    const styleId = wval(kid(pPr, W, 'pStyle')) || this.defaultPStyle;
    const chain = this.styleChain(styleId);
    const st = {};
    this.rprCss(this.defRPr, st);
    for (const s of chain) this.rprCss(s.rPr, st);
    const pprs = [this.defPPr, ...chain.map((s) => s.pPr), pPr].filter(Boolean);
    let numPr = null;
    for (const pp of pprs) {
      const jc = wval(kid(pp, W, 'jc')); if (jc) st.textAlign = { both: 'justify', center: 'center', right: 'right', end: 'right', left: 'left', start: 'left', distribute: 'justify' }[jc] || 'left';
      const ind = kid(pp, W, 'ind');
      if (ind) {
        const l = wa(ind, 'left') ?? wa(ind, 'start'); if (l != null) st.paddingLeft = twipsPx(l) + 'px';
        const r = wa(ind, 'right') ?? wa(ind, 'end'); if (r != null) st.paddingRight = twipsPx(r) + 'px';
        const fl = wa(ind, 'firstLine'), hg = wa(ind, 'hanging');
        if (fl != null) st.textIndent = twipsPx(fl) + 'px'; if (hg != null) st.textIndent = -twipsPx(hg) + 'px';
      }
      const sp = kid(pp, W, 'spacing');
      if (sp) {
        const bf = wa(sp, 'before'), af = wa(sp, 'after');
        if (bf != null) st.marginTop = Math.min(40, twipsPx(bf)) + 'px';
        if (af != null) st.marginBottom = Math.min(40, twipsPx(af)) + 'px';
        const ln = wa(sp, 'line'), rule = wa(sp, 'lineRule');
        if (ln && (!rule || rule === 'auto')) st.lineHeight = Math.max(1, +ln / 240 * 1.15).toFixed(2);
      }
      const np = kid(pp, W, 'numPr'); if (np) numPr = np;
      const shd = wa(kid(pp, W, 'shd'), 'fill'); if (shd && shd !== 'auto') st.background = '#' + shd;
    }
    const el = h('div', { class: 'wp', spellcheck: 'false' });
    Object.assign(el.style, st);
    // list numbering
    if (numPr) {
      const numId = wval(kid(numPr, W, 'numId')), ilvl = +(wval(kid(numPr, W, 'ilvl')) || 0);
      const lv = this.nums.get(numId);
      if (lv && numId !== '0' && lv.get(ilvl)) {
        const L = lv.get(ilvl);
        const key = numId;
        const ctr = this.counters.get(key) || [];
        ctr[ilvl] = (ctr[ilvl] ?? (L.start - 1)) + 1;
        for (let k = ilvl + 1; k < 9; k++) ctr[k] = undefined;
        this.counters.set(key, ctr);
        let label;
        if (L.fmt === 'bullet') label = ['•', '◦', '▪'][ilvl % 3];
        else if (L.fmt === 'none') label = '';
        else label = L.text.replace(/%(\d)/g, (_, d) => { const lvl = +d - 1; const n = ctr[lvl] ?? (lv.get(lvl)?.start || 1); return fmtNum(n, lv.get(lvl)?.fmt || 'decimal'); });
        if (label) el.dataset.list = label + ' ';
        const ind = L.pPr && kid(L.pPr, W, 'ind');
        if (ind && !st.paddingLeft) { const l = wa(ind, 'left') ?? wa(ind, 'start'); if (l) el.style.paddingLeft = twipsPx(l) + 'px'; el.style.textIndent = -(twipsPx(wa(ind, 'hanging') || 0)) + 'px'; }
      }
    }
    const runs = this.collectRuns(p);
    runs.forEach((r, idx) => { const n = this.renderRun(r, idx); if (n) el.append(n); });
    if (!el.childNodes.length) el.append(h('br'));
    this.paras.push({ xml: p, el, runs, extra: [] });
    return el;
  }

  renderRun(r, idx) {
    const has = (n) => desc(r, W, n).length > 0;
    const drawing = desc(r, W, 'drawing')[0] || desc(r, W, 'pict')[0] || desc(r, W, 'object')[0];
    if (drawing) {
      const span = h('span', { class: 'keep', contenteditable: 'false', 'data-keep': idx });
      for (const blip of desc(r, NS.a, 'blip')) {
        const id = blip.getAttributeNS(NS.r, 'embed') || blip.getAttribute('r:embed');
        const rel = this.rels.get(id);
        const img = h('img', { alt: '' });
        const ext = desc(r, NS.wp, 'extent')[0];
        if (ext) { img.style.width = (+ext.getAttribute('cx') / 9525) + 'px'; }
        if (rel && !rel.external) zipImageUrl(this.zip, rel.target, this.imgCache).then((u) => { if (u) img.src = u; else img.replaceWith(h('span', { style: { color: '#999' } }, '[image]')); });
        span.append(img);
      }
      if (!span.childNodes.length) span.append(h('span', { style: { color: '#999' } }, '[object]'));
      return span;
    }
    if (has('fldChar') || has('instrText') || has('commentReference') || has('footnoteReference') || has('endnoteReference') || has('lastRenderedPageBreak') && !has('t')) {
      if (has('footnoteReference') || has('endnoteReference')) return h('sup', { class: 'keep', contenteditable: 'false', 'data-keep': idx, style: { color: '#555' } }, '*');
      return h('span', { class: 'hidden-keep', contenteditable: 'false', 'data-keep': idx });
    }
    const pageBr = desc(r, W, 'br').find((b) => wa(b, 'type') === 'page' || wa(b, 'type') === 'column');
    if (pageBr && !has('t')) return h('span', { class: 'pgbrk', contenteditable: 'false', 'data-keep': idx });
    let text = '';
    for (const c of Array.from(r.children)) {
      if (c.namespaceURI !== W) continue;
      switch (c.localName) {
        case 't': text += c.textContent; break;
        case 'tab': case 'ptab': text += '\t'; break;
        case 'br': case 'cr': text += '\n'; break;
        case 'noBreakHyphen': text += '‑'; break;
        case 'sym': text += '•'; break;
        default: break;
      }
    }
    if (!text) return null;
    const span = h('span', { 'data-r': idx });
    const st = {};
    const rPr = kid(r, W, 'rPr');
    const rs = wval(kid(rPr, W, 'rStyle'));
    if (rs) for (const s of this.styleChain(rs)) this.rprCss(s.rPr, st);
    this.rprCss(rPr, st);
    Object.assign(span.style, st);
    span.textContent = text;
    return span;
  }

  // ---------------- view / reading / edit modes ----------------
  async ensureEditor() {
    if (this.editWrap) return;
    this.app.loading(true, 'Preparing…');
    try {
      if (!this.xml) await this.loadModel(this.doc.bytes);
      this.editWrap = h('div', { class: 'docx-edit' }, this.renderEditor(false));
      this.host.append(this.editWrap);
    } finally { this.app.loading(false); }
  }
  /** Show page view (docx-preview) or the reflowed reading/editing view. */
  async showMode() {
    const flow = this.app.editing || this.reading;
    if (flow) { await this.ensureEditor(); this.view.hidden = true; this.editWrap.hidden = false; }
    else {
      if (this.editWrap && this.anyChange()) {
        this.app.loading(true, 'Updating view…');
        try { await this.renderView(await this.buildBytes()); } finally { this.app.loading(false); }
      }
      if (this.editWrap) this.editWrap.hidden = true;
      this.view.hidden = false;
    }
    if (this.readBtn) this.readBtn.textContent = this.reading ? 'Page' : 'Read';
    this.applyZoom();
  }
  async toggleReading() { this.reading = !this.reading; this.zoom = 1; await this.showMode(); this.app.toast(this.reading ? 'Reading view: text fits your screen' : 'Page view: exact layout'); }

  async setEditing(on) {
    if (on) {
      await this.ensureEditor();
      this.setEditable(true);
      this.app.toolbar().innerHTML = '';
      const fmt = (cmd, label, style) => h('button', { class: 'tb', style, onmousedown: (e) => e.preventDefault(), onclick: () => { document.execCommand(cmd); this.app.setDirty(true); } }, label);
      this.app.toolbar().append(fmt('bold', 'B', { fontWeight: 800 }), fmt('italic', 'I', { fontStyle: 'italic', fontFamily: 'serif' }), fmt('underline', 'U', { textDecoration: 'underline' }),
        h('span', { class: 'tb-sep' }), fmt('undo', '↶'), fmt('redo', '↷'),
        h('span', { style: { fontSize: '12.5px', color: 'var(--muted)', padding: '0 6px', whiteSpace: 'nowrap' } }, 'Tap any text to edit'));
      this.app.showToolbar(true);
    } else {
      this.app.showToolbar(false);
      if (this.editWrap) this.setEditable(false);
    }
    await this.showMode();
  }

  anyChange() { return this.paras && this.paras.some((p) => blocksSignature(extractBlocks(p.el)) !== p.sig); }

  async buildBytes() {
    clearMarks(this.paper);
    for (const e of this.paras) {
      const blocks = extractBlocks(e.el);
      const sig = blocksSignature(blocks);
      if (sig === e.sig) continue;
      for (const x of e.extra) x.remove();
      e.extra = [];
      const p = e.xml;
      const pPr = kid(p, W, 'pPr');
      const markersStart = [], markersEnd = [];
      for (const c of Array.from(p.children)) {
        if (c === pPr) continue;
        if (c.namespaceURI === W && /Start$/.test(c.localName) && c.localName !== 'proofErr') markersStart.push(c);
        else if (c.namespaceURI === W && /End$/.test(c.localName)) markersEnd.push(c);
        c.remove();
      }
      const [first, ...rest] = blocks.length ? blocks : [{ segs: [] }];
      p.append(...markersStart, ...buildRuns(this.xml, first, e.runs, 'w'), ...markersEnd);
      let prev = p;
      for (const b of rest) {
        const np = this.xml.createElementNS(W, 'w:p');
        if (pPr) { const c = pPr.cloneNode(true); for (const s of kids(c, W, 'sectPr')) s.remove(); np.append(c); }
        np.append(...buildRuns(this.xml, b, e.runs, 'w'));
        prev.after(np); prev = np; e.extra.push(np);
      }
      e.sig = sig;
    }
    this.zip.file(this.docPath, serializeXml(this.xml));
    return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: this.mime });
  }

  async save() {
    if (!this.zip) await this.loadModel(this.doc.bytes);
    const bytes = await this.buildBytes();
    let name = this.doc.name;
    if (!/\.docx?$/i.test(name) && !/\.do[ct][xm]$/i.test(name)) name += '.docx';
    return { bytes, mime: this.mime, name: name !== this.doc.name ? name : undefined };
  }
  async afterSave(out) {
    if (!this.app.editing) await this.renderView(out.bytes);
  }

  // ---------------- find ----------------
  async find(q) {
    const root = (this.app.editing || this.reading) && this.editWrap ? this.editWrap : this.view;
    this.marks = markText(root, q);
    return this.marks.length;
  }
  async findGo(i) {
    this.marks.forEach((m, k) => m.classList.toggle('cur', k === i));
    this.marks[i].scrollIntoView({ block: 'center' });
  }
  info() {
    const pages = this.view.querySelectorAll('section.docx').length;
    return pages ? [['Pages (approx.)', pages]] : [];
  }
  destroy() { this.readBtn && this.readBtn.remove(); window.removeEventListener('resize', this.onResize); if (this.imgCache) for (const u of this.imgCache.values()) u && URL.revokeObjectURL(u); }
}

function fmtNum(n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return String.fromCharCode(96 + ((n - 1) % 26) + 1);
    case 'upperLetter': return String.fromCharCode(64 + ((n - 1) % 26) + 1);
    case 'lowerRoman': return roman(n).toLowerCase();
    case 'upperRoman': return roman(n);
    default: return String(n);
  }
}
function roman(n) {
  const t = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s;
}
