// PowerPoint (.pptx) renderer + text editor.
// Renders slides from DrawingML (theme colours, master/layout inheritance, shapes, pictures, tables, groups).
// Editing changes text inside the original slide XML, so everything else is preserved.
import { h, loadJSZip, NS, parseXml, serializeXml, kid, kids, desc, readRels, zipImageUrl,
  extractBlocks, blocksSignature, buildRuns, enablePinch, keepFocus, markText, clearMarks } from '../util.js';

const A = NS.a, P = NS.p, R = NS.r;
const px = (emu) => (+emu || 0) / 9525;
const ptPx = (pt) => pt * 4 / 3;
const rid = (el, n = 'embed') => el && (el.getAttributeNS(R, n) || el.getAttribute('r:' + n));

// ---------- colour helpers ----------
function hexToRgb(hx) { const n = parseInt(hx, 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; }
function rgbToHsl([r, g, b]) {
  r /= 255; g /= 255; b /= 255;
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let hh = 0, s = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; }
  return [hh, s, l];
}
function hslToRgb([hh, s, l]) {
  if (!s) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(hh + 1 / 3) * 255, f(hh) * 255, f(hh - 1 / 3) * 255];
}
const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500' };
const COLOR_TAGS = ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'];

export default class PptxViewer {
  constructor({ host, doc, app }) {
    Object.assign(this, { host, doc, app });
    this.canEdit = true; this.mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    this.zoom = 1; this.parts = new Map(); this.relsCache = new Map(); this.imgCache = new Map();
    this.bodies = []; this.dirtySlides = new Set();
  }

  async part(p) { if (!this.parts.has(p)) { const f = this.zip.file(p); this.parts.set(p, f ? parseXml(await f.async('string')) : null); } return this.parts.get(p); }
  async rels(p) { if (!this.relsCache.has(p)) this.relsCache.set(p, await readRels(this.zip, p)); return this.relsCache.get(p); }

  async open() {
    const JSZip = await loadJSZip();
    this.zip = await JSZip.loadAsync(this.doc.bytes);
    const root = await readRels(this.zip, '');
    let presPath = 'ppt/presentation.xml';
    for (const r of root.values()) if (r.type.endsWith('/officeDocument')) presPath = r.target;
    const pres = await this.part(presPath);
    const sz = desc(pres, P, 'sldSz')[0];
    this.W = px(sz ? sz.getAttribute('cx') : 12192000); this.H = px(sz ? sz.getAttribute('cy') : 6858000);
    this.defaultTextStyle = desc(pres, P, 'defaultTextStyle')[0] || null;
    const prels = await this.rels(presPath);
    this.slides = [];
    for (const s of desc(pres, P, 'sldId')) {
      const rel = prels.get(rid(s, 'id'));
      if (rel && this.zip.file(rel.target)) this.slides.push({ path: rel.target, i: this.slides.length });
    }
    this.list = h('div', { class: 'ppt-list' });
    this.host.append(this.list);
    for (const s of this.slides) {
      s.frame = h('div', { class: 'ppt-frame', 'data-i': s.i }, h('span', { class: 'ppt-num' }, String(s.i + 1)));
      this.list.append(s.frame);
    }
    if (!this.slides.length) this.list.append(h('div', { class: 'msg-box' }, 'This presentation has no slides.'));
    this.layout();
    this.io = new IntersectionObserver((ents) => { for (const e of ents) if (e.isIntersecting) this.renderSlide(this.slides[+e.target.dataset.i]); }, { root: this.host, rootMargin: '1200px 0px' });
    for (const s of this.slides) this.io.observe(s.frame);
    this.onScroll = () => {
      if (!this.slides.length) return;
      const mid = this.host.scrollTop + this.host.clientHeight / 2;
      let k = 0; for (const s of this.slides) if (s.frame.offsetTop <= mid) k = s.i;
      this.app.badge(`${k + 1} / ${this.slides.length}`);
      clearTimeout(this.bt); this.bt = setTimeout(() => this.app.badge(null), 1500);
    };
    this.host.addEventListener('scroll', this.onScroll, { passive: true });
    enablePinch(this.host, () => this.zoom, (z, phase, s) => {
      if (phase === 'move') { this.list.style.zoom = z / s.z; keepFocus(this.host, s, z); }
      else { this.list.style.zoom = ''; this.zoom = z; this.layout(); keepFocus(this.host, s, z); }
    }, 0.5, 4);
    this.app.zoomControls((a) => { this.zoom = a === 'fit' ? 1 : Math.max(0.5, Math.min(4, this.zoom * (a === '+' ? 1.25 : 0.8))); this.layout(); });
    this.onResize = () => this.layout();
    window.addEventListener('resize', this.onResize);
  }

  layout() {
    const fit = Math.min(this.host.clientWidth - 16, 1200) / this.W;
    this.scale = fit * this.zoom;
    for (const s of this.slides) {
      s.frame.style.width = Math.floor(this.W * this.scale) + 'px';
      s.frame.style.height = Math.floor(this.H * this.scale) + 'px';
      if (s.el) s.el.style.transform = `scale(${this.scale})`;
    }
  }

  // ---------- slide context (layout, master, theme) ----------
  async ctxFor(slidePath) {
    const xml = await this.part(slidePath);
    const rels = await this.rels(slidePath);
    const ctx = { slidePath, xml, rels };
    for (const r of rels.values()) if (r.type.endsWith('/slideLayout')) ctx.layoutPath = r.target;
    if (ctx.layoutPath) {
      ctx.layout = await this.part(ctx.layoutPath); ctx.layoutRels = await this.rels(ctx.layoutPath);
      for (const r of ctx.layoutRels.values()) if (r.type.endsWith('/slideMaster')) ctx.masterPath = r.target;
    }
    if (ctx.masterPath) {
      ctx.master = await this.part(ctx.masterPath); ctx.masterRels = await this.rels(ctx.masterPath);
      for (const r of ctx.masterRels.values()) if (r.type.endsWith('/theme')) ctx.themePath = r.target;
    }
    ctx.theme = ctx.themePath ? await this.part(ctx.themePath) : null;
    ctx.colors = {};
    const cs = ctx.theme && desc(ctx.theme, A, 'clrScheme')[0];
    if (cs) for (const c of Array.from(cs.children)) {
      const v = kid(c, A, 'srgbClr') || kid(c, A, 'sysClr');
      if (v) ctx.colors[c.localName] = v.getAttribute('val') && v.localName === 'srgbClr' ? v.getAttribute('val') : (v.getAttribute('lastClr') || '000000');
    }
    const fs = ctx.theme && desc(ctx.theme, A, 'fontScheme')[0];
    ctx.fonts = { mj: fs && desc(desc(fs, A, 'majorFont')[0], A, 'latin')[0]?.getAttribute('typeface'), mn: fs && desc(desc(fs, A, 'minorFont')[0], A, 'latin')[0]?.getAttribute('typeface') };
    const cm = ctx.master && desc(ctx.master, P, 'clrMap')[0];
    ctx.clrMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    if (cm) for (const k of ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) if (cm.getAttribute(k)) ctx.clrMap[k] = cm.getAttribute(k);
    const ovr = desc(xml, P, 'clrMapOvr')[0]; const om = ovr && desc(ovr, A, 'overrideClrMapping')[0];
    if (om) for (const k of ['bg1', 'tx1', 'bg2', 'tx2']) if (om.getAttribute(k)) ctx.clrMap[k] = om.getAttribute(k);
    ctx.txStyles = ctx.master && desc(ctx.master, P, 'txStyles')[0];
    return ctx;
  }

  /** Resolve a colour from an element that *contains* a colour choice (e.g. a:solidFill). */
  color(holder, ctx, phClr) {
    if (!holder) return null;
    const c = COLOR_TAGS.map((t) => kid(holder, A, t)).find(Boolean);
    if (!c) return null;
    let hex = null;
    switch (c.localName) {
      case 'srgbClr': hex = c.getAttribute('val'); break;
      case 'sysClr': hex = c.getAttribute('lastClr') || (c.getAttribute('val') === 'window' ? 'FFFFFF' : '000000'); break;
      case 'prstClr': hex = PRST[c.getAttribute('val')] || '000000'; break;
      case 'scrgbClr': hex = ['r', 'g', 'b'].map((k) => Math.round(Math.min(1, +c.getAttribute(k) / 100000) * 255).toString(16).padStart(2, '0')).join(''); break;
      case 'schemeClr': {
        let v = c.getAttribute('val');
        if (v === 'phClr') { hex = phClr || '000000'; break; }
        v = ctx.clrMap[v] || v;
        hex = ctx.colors[v] || (v.startsWith('dk') ? '000000' : 'FFFFFF');
        break;
      }
      default: hex = '000000';
    }
    let rgb = hexToRgb(hex || '000000'), alpha = 1;
    for (const m of Array.from(c.children)) {
      const val = +m.getAttribute('val') / 100000;
      switch (m.localName) {
        case 'lumMod': { const hs = rgbToHsl(rgb); hs[2] *= val; rgb = hslToRgb(hs); break; }
        case 'lumOff': { const hs = rgbToHsl(rgb); hs[2] = Math.min(1, hs[2] + val); rgb = hslToRgb(hs); break; }
        case 'satMod': { const hs = rgbToHsl(rgb); hs[1] = Math.min(1, hs[1] * val); rgb = hslToRgb(hs); break; }
        case 'tint': rgb = rgb.map((x) => x + (255 - x) * (1 - val)); break;
        case 'shade': rgb = rgb.map((x) => x * val); break;
        case 'alpha': alpha = val; break;
        default: break;
      }
    }
    rgb = rgb.map((x) => Math.round(Math.max(0, Math.min(255, x))));
    return alpha < 1 ? `rgba(${rgb.join(',')},${alpha.toFixed(3)})` : '#' + rgb.map((x) => x.toString(16).padStart(2, '0')).join('');
  }
  colorHex(holder, ctx) { const c = this.color(holder, ctx); return c && c.startsWith('#') ? c.slice(1) : null; }

  /** CSS background for a fill-holding element (spPr, bgPr, tcPr). Returns undefined if no fill specified, 'none' for noFill. */
  async fillCss(holder, ctx, relsPath, phClr) {
    if (!holder) return undefined;
    if (kid(holder, A, 'noFill')) return 'none';
    const sf = kid(holder, A, 'solidFill'); if (sf) return this.color(sf, ctx, phClr) || undefined;
    const gf = kid(holder, A, 'gradFill');
    if (gf) {
      const stops = desc(gf, A, 'gs').map((g) => `${this.color(g, ctx, phClr)} ${(+g.getAttribute('pos') / 1000).toFixed(1)}%`);
      const lin = kid(gf, A, 'lin');
      const ang = lin ? +lin.getAttribute('ang') / 60000 + 90 : 180;
      if (kid(gf, A, 'path')) return stops.length ? `radial-gradient(circle, ${stops.join(',')})` : undefined;
      return stops.length > 1 ? `linear-gradient(${ang}deg, ${stops.join(',')})` : (stops[0] || '').split(' ')[0];
    }
    const bf = kid(holder, A, 'blipFill');
    if (bf) {
      const blip = kid(bf, A, 'blip');
      const rel = blip && (await this.rels(relsPath)).get(rid(blip));
      const url = rel && !rel.external ? await zipImageUrl(this.zip, rel.target, this.imgCache) : null;
      return url ? `center / cover no-repeat url("${url}")` : undefined;
    }
    const pf = kid(holder, A, 'pattFill'); if (pf) return this.color(kid(pf, A, 'fgClr'), ctx) || undefined;
    return undefined;
  }

  async background(ctx) {
    for (const [xml, rp] of [[ctx.xml, ctx.slidePath], [ctx.layout, ctx.layoutPath], [ctx.master, ctx.masterPath]]) {
      const bg = xml && desc(xml, P, 'bg')[0];
      if (!bg) continue;
      const bgPr = kid(bg, P, 'bgPr');
      if (bgPr) { const f = await this.fillCss(bgPr, ctx, rp); if (f && f !== 'none') return f; }
      const ref = kid(bg, P, 'bgRef');
      if (ref) { const c = this.color(ref, ctx); if (c) return c; }
    }
    return '#' + (ctx.colors[ctx.clrMap.bg1] || 'FFFFFF');
  }

  // ---------- placeholder inheritance ----------
  phOf(sp) { const ph = desc(kid(sp, P, 'nvSpPr') || kid(sp, P, 'nvPicPr') || kid(sp, P, 'nvGraphicFramePr') || sp, P, 'ph')[0]; return ph ? { type: ph.getAttribute('type') || 'obj', idx: ph.getAttribute('idx') } : null; }
  findPh(xml, ph, byTypeOnly) {
    if (!xml || !ph) return null;
    const norm = (t) => (t === 'ctrTitle' ? 'title' : ['subTitle', 'obj', 'body'].includes(t) ? 'body' : t);
    const sps = desc(xml, P, 'sp');
    if (!byTypeOnly && ph.idx != null) { const m = sps.find((s) => { const p = this.phOf(s); return p && p.idx === ph.idx; }); if (m) return m; }
    return sps.find((s) => { const p = this.phOf(s); return p && norm(p.type) === norm(ph.type); }) || null;
  }
  xfrmOf(sp) {
    const spPr = kid(sp, P, 'spPr') || kid(sp, P, 'grpSpPr');
    const x = (spPr && kid(spPr, A, 'xfrm')) || kid(sp, P, 'xfrm');
    if (!x) return null;
    const off = kid(x, A, 'off'), ext = kid(x, A, 'ext');
    if (!off || !ext) return null;
    return { x: px(off.getAttribute('x')), y: px(off.getAttribute('y')), w: px(ext.getAttribute('cx')), h: px(ext.getAttribute('cy')),
      rot: (+x.getAttribute('rot') || 0) / 60000, flipH: x.getAttribute('flipH') === '1', flipV: x.getAttribute('flipV') === '1', el: x };
  }

  // ---------- rendering ----------
  async renderSlide(s) {
    if (s.el || s.rendering) return s.rendering;
    s.rendering = (async () => {
      const ctx = await this.ctxFor(s.path);
      s.ctx = ctx;
      const el = h('div', { class: 'ppt-slide', style: { width: this.W + 'px', height: this.H + 'px', transform: `scale(${this.scale})` } });
      el.style.background = await this.background(ctx);
      const show = (x) => !x || x.getAttribute('showMasterSp') !== '0';
      const ident = (b) => b;
      if (ctx.master && show(ctx.xml.documentElement) && show(ctx.layout && ctx.layout.documentElement)) await this.renderTree(desc(ctx.master, P, 'spTree')[0], el, ctx, ctx.masterPath, ident, 'master');
      if (ctx.layout && show(ctx.xml.documentElement)) await this.renderTree(desc(ctx.layout, P, 'spTree')[0], el, ctx, ctx.layoutPath, ident, 'layout');
      await this.renderTree(desc(ctx.xml, P, 'spTree')[0], el, ctx, s.path, ident, 'slide', s);
      s.el = el;
      s.frame.prepend(el);
      if (this.app.editing) this.setEditable(true);
    })();
    return s.rendering;
  }

  async renderTree(tree, parent, ctx, relsPath, T, level, slide) {
    if (!tree) return;
    for (const c of Array.from(tree.children)) {
      if (c.namespaceURI !== P) continue;
      try {
        if (c.localName === 'sp') {
          const ph = this.phOf(c);
          if (level !== 'slide' && ph) continue; // layout/master placeholders are prompts, not content
          await this.renderShape(c, parent, ctx, relsPath, T, level, slide);
        } else if (c.localName === 'pic') await this.renderPic(c, parent, ctx, relsPath, T, level);
        else if (c.localName === 'grpSp') {
          const x = this.xfrmOf(c);
          const chOff = x && kid(x.el, A, 'chOff'), chExt = x && kid(x.el, A, 'chExt');
          let T2 = T;
          if (x && chOff && chExt) {
            const cx = px(chOff.getAttribute('x')), cy = px(chOff.getAttribute('y'));
            const sx = px(chExt.getAttribute('cx')) ? x.w / px(chExt.getAttribute('cx')) : 1, sy = px(chExt.getAttribute('cy')) ? x.h / px(chExt.getAttribute('cy')) : 1;
            T2 = (b) => T({ ...b, x: x.x + (b.x - cx) * sx, y: x.y + (b.y - cy) * sy, w: b.w * sx, h: b.h * sy });
          }
          await this.renderTree(c, parent, ctx, relsPath, T2, level, slide);
        } else if (c.localName === 'graphicFrame') await this.renderFrame(c, parent, ctx, relsPath, T, level, slide);
        else if (c.localName === 'cxnSp') await this.renderShape(c, parent, ctx, relsPath, T, level, slide);
        else if (c.localName === 'AlternateContent' || c.localName === 'mc') { /* handled below */ }
      } catch (e) { console.warn('shape render failed', e); }
    }
    // mc:AlternateContent → use the Fallback/Choice content
    for (const ac of Array.from(tree.children).filter((c) => c.localName === 'AlternateContent')) {
      const ch = Array.from(ac.children).find((c) => c.localName === 'Choice') || Array.from(ac.children).find((c) => c.localName === 'Fallback');
      if (ch) await this.renderTree(ch, parent, ctx, relsPath, T, level, slide);
    }
  }

  box(b, el) {
    Object.assign(el.style, { left: b.x + 'px', top: b.y + 'px', width: Math.max(0, b.w) + 'px', height: Math.max(0, b.h) + 'px' });
    const tr = [];
    if (b.rot) tr.push(`rotate(${b.rot}deg)`);
    if (b.flipH) tr.push('scaleX(-1)'); if (b.flipV) tr.push('scaleY(-1)');
    if (tr.length) el.style.transform = tr.join(' ');
  }

  async renderShape(sp, parent, ctx, relsPath, T, level, slide) {
    const ph = this.phOf(sp);
    const lph = ph && this.findPh(ctx.layout, ph), mph = ph && this.findPh(ctx.master, ph, true);
    const xf = this.xfrmOf(sp) || (lph && this.xfrmOf(lph)) || (mph && this.xfrmOf(mph));
    if (!xf) return;
    const b = T(xf);
    const el = h('div', { class: 'sp' });
    this.box(b, el);
    const spPr = kid(sp, P, 'spPr');
    const style = kid(sp, P, 'style');
    // fill
    let fill = await this.fillCss(spPr, ctx, relsPath);
    if (fill === undefined && style) { const fr = kid(style, A, 'fillRef'); if (fr && +fr.getAttribute('idx') > 0) fill = this.color(fr, ctx) || undefined; }
    if (fill === undefined && sp.localName === 'sp' && !ph) { /* no fill */ }
    // line
    let line = null; const ln = spPr && kid(spPr, A, 'ln');
    if (ln) {
      if (!kid(ln, A, 'noFill')) { const c = this.color(kid(ln, A, 'solidFill'), ctx) || (style && this.color(kid(style, A, 'lnRef'), ctx)); if (c) line = { c, w: Math.max(1, px(ln.getAttribute('w') || 12700)) }; }
    } else if (style) { const lr = kid(style, A, 'lnRef'); if (lr && +lr.getAttribute('idx') > 0) { const c = this.color(lr, ctx); if (c) line = { c, w: 1.33 }; } }
    const geom = spPr && kid(spPr, A, 'prstGeom');
    const prst = geom ? geom.getAttribute('prst') : (spPr && kid(spPr, A, 'custGeom') ? 'cust' : 'rect');
    if (sp.localName === 'cxnSp' || prst === 'line' || prst.includes('Connector')) {
      const svg = `<svg width="100%" height="100%" viewBox="0 0 ${Math.max(1, b.w)} ${Math.max(1, b.h)}" preserveAspectRatio="none" style="overflow:visible;position:absolute;inset:0"><line x1="0" y1="0" x2="${b.w}" y2="${b.h}" stroke="${line ? line.c : '#000'}" stroke-width="${line ? line.w : 1}"/></svg>`;
      el.innerHTML = svg; parent.append(el); return;
    }
    if (prst === 'cust') {
      el.innerHTML = this.custSvg(kid(spPr, A, 'custGeom'), b, fill && fill !== 'none' && !fill.includes('gradient') && !fill.includes('url') ? fill : 'none', line);
    } else if (prst === 'ellipse' || prst === 'flowChartConnector') {
      if (fill && fill !== 'none') el.style.background = fill; el.style.borderRadius = '50%';
      if (line) el.style.border = `${line.w}px solid ${line.c}`;
    } else if (['triangle', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'chevron', 'homePlate', 'diamond', 'parallelogram', 'pentagon', 'hexagon', 'trapezoid', 'rtTriangle'].includes(prst)) {
      const pts = { triangle: '50,0 100,100 0,100', rtTriangle: '0,0 100,100 0,100', diamond: '50,0 100,50 50,100 0,50', rightArrow: '0,25 70,25 70,0 100,50 70,100 70,75 0,75', leftArrow: '100,25 30,25 30,0 0,50 30,100 30,75 100,75', upArrow: '25,100 25,30 0,30 50,0 100,30 75,30 75,100', downArrow: '25,0 25,70 0,70 50,100 100,70 75,70 75,0', chevron: '0,0 75,0 100,50 75,100 0,100 25,50', homePlate: '0,0 80,0 100,50 80,100 0,100', parallelogram: '25,0 100,0 75,100 0,100', pentagon: '50,0 100,38 81,100 19,100 0,38', hexagon: '25,0 75,0 100,50 75,100 25,100 0,50', trapezoid: '25,0 75,0 100,100 0,100' }[prst];
      el.innerHTML = `<svg width="100%" height="100%" viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;overflow:visible"><polygon points="${pts}" fill="${fill && fill !== 'none' && !/gradient|url/.test(fill) ? fill : 'none'}" ${line ? `stroke="${line.c}" stroke-width="${line.w}" vector-effect="non-scaling-stroke"` : ''}/></svg>`;
    } else {
      if (fill && fill !== 'none') el.style.background = fill;
      if (line) el.style.border = `${line.w}px solid ${line.c}`;
      if (prst === 'roundRect') el.style.borderRadius = Math.min(b.w, b.h) * 0.1667 + 'px';
    }
    const tx = kid(sp, P, 'txBody');
    if (tx) el.append(this.renderText(tx, ctx, { ph, lph, mph, style, level, slide, sp }));
    parent.append(el);
  }

  custSvg(cg, b, fill, line) {
    let out = '';
    for (const path of desc(cg, A, 'path')) {
      const w = +path.getAttribute('w') || 1, hh = +path.getAttribute('h') || 1;
      const sx = (v) => (+v / w * b.w).toFixed(2), sy = (v) => (+v / hh * b.h).toFixed(2);
      let d = '';
      for (const c of Array.from(path.children)) {
        const pts = desc(c, A, 'pt').map((p) => `${sx(p.getAttribute('x'))} ${sy(p.getAttribute('y'))}`);
        if (c.localName === 'moveTo') d += `M${pts[0]} `; else if (c.localName === 'lnTo') d += `L${pts[0]} `;
        else if (c.localName === 'cubicBezTo') d += `C${pts.join(' ')} `; else if (c.localName === 'quadBezTo') d += `Q${pts.join(' ')} `;
        else if (c.localName === 'close') d += 'Z ';
      }
      const noFill = path.getAttribute('fill') === 'none';
      out += `<path d="${d}" fill="${noFill ? 'none' : fill}" ${line ? `stroke="${line.c}" stroke-width="${line.w}"` : ''}/>`;
    }
    return `<svg width="100%" height="100%" style="position:absolute;inset:0;overflow:visible">${out}</svg>`;
  }

  async renderPic(pic, parent, ctx, relsPath, T) {
    const ph = this.phOf(pic);
    const xf = this.xfrmOf(pic) || (ph && this.xfrmOf(this.findPh(ctx.layout, ph) || {})) || null;
    if (!xf) return;
    const b = T(xf);
    const bf = kid(pic, P, 'blipFill'); const blip = bf && kid(bf, A, 'blip');
    const rel = blip && (await this.rels(relsPath)).get(rid(blip));
    const url = rel && !rel.external ? await zipImageUrl(this.zip, rel.target, this.imgCache) : null;
    const wrap = h('div', { class: 'sp', style: { overflow: 'hidden' } });
    this.box(b, wrap);
    if (url) {
      const img = h('img', { src: url, alt: '', style: { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' } });
      const sr = bf && kid(bf, A, 'srcRect');
      if (sr) {
        const g = (k) => (+sr.getAttribute(k) || 0) / 100000;
        const l = g('l'), t = g('t'), r = g('r'), bt = g('b');
        const iw = b.w / Math.max(0.01, 1 - l - r), ih = b.h / Math.max(0.01, 1 - t - bt);
        Object.assign(img.style, { width: iw + 'px', height: ih + 'px', left: -l * iw + 'px', top: -t * ih + 'px' });
      }
      wrap.append(img);
    } else wrap.append(h('div', { class: 'ppt-ph', style: { inset: 0 } }, 'Picture'));
    const spPr = kid(pic, P, 'spPr'); const ln = spPr && kid(spPr, A, 'ln');
    if (ln && !kid(ln, A, 'noFill')) { const c = this.color(kid(ln, A, 'solidFill'), ctx); if (c) wrap.style.border = `${Math.max(1, px(ln.getAttribute('w') || 12700))}px solid ${c}`; }
    const geom = spPr && kid(spPr, A, 'prstGeom');
    if (geom && geom.getAttribute('prst') === 'ellipse') wrap.style.borderRadius = '50%';
    parent.append(wrap);
  }

  async renderFrame(gf, parent, ctx, relsPath, T, level, slide) {
    const xf = this.xfrmOf(gf); if (!xf) return;
    const b = T(xf);
    const el = h('div', { class: 'sp' }); this.box(b, el);
    const tbl = desc(gf, A, 'tbl')[0];
    const gd = desc(gf, A, 'graphicData')[0];
    const uri = gd ? gd.getAttribute('uri') || '' : '';
    if (tbl) {
      const tblPr = kid(tbl, A, 'tblPr');
      const firstRow = tblPr && tblPr.getAttribute('firstRow') === '1', band = tblPr && tblPr.getAttribute('bandRow') === '1';
      const accent = '#' + (ctx.colors.accent1 || '4472C4');
      const table = h('table', { class: 'ptbl' });
      const cg = h('colgroup'); for (const gc of desc(kid(tbl, A, 'tblGrid'), A, 'gridCol')) cg.append(h('col', { style: { width: px(gc.getAttribute('w')) + 'px' } }));
      table.append(cg);
      kids(tbl, A, 'tr').forEach((tr, ri) => {
        const row = h('tr', { style: { height: px(tr.getAttribute('h')) + 'px' } });
        for (const tc of kids(tr, A, 'tc')) {
          if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') continue;
          const td = h('td');
          if (tc.getAttribute('gridSpan')) td.colSpan = +tc.getAttribute('gridSpan');
          if (tc.getAttribute('rowSpan')) td.rowSpan = +tc.getAttribute('rowSpan');
          const tcPr = kid(tc, A, 'tcPr');
          const sf = tcPr && kid(tcPr, A, 'solidFill');
          let header = false;
          if (sf) td.style.background = this.color(sf, ctx);
          else if (firstRow && ri === 0) { td.style.background = accent; header = true; }
          else if (band) td.style.background = ri % 2 ? '#e9ebf5' : '#cfd5ea';
          else td.style.border = '1px solid #bbb';
          const tx = kid(tc, A, 'txBody');
          if (tx) {
            const t = this.renderText(tx, ctx, { level, slide, inTable: true, header });
            const mar = (k, d) => px(tcPr && tcPr.getAttribute(k) != null ? tcPr.getAttribute(k) : d);
            t.style.padding = `${mar('marT', 45720)}px ${mar('marR', 91440)}px ${mar('marB', 45720)}px ${mar('marL', 91440)}px`;
            td.append(t);
          }
          row.append(td);
        }
        table.append(row);
      });
      el.append(table);
    } else if (uri.includes('chart')) el.append(h('div', { class: 'ppt-ph', style: { inset: 0 } }, '📊 Chart'));
    else if (uri.includes('diagram')) el.append(h('div', { class: 'ppt-ph', style: { inset: 0 } }, 'SmartArt graphic'));
    else {
      // OLE objects etc. – try a fallback picture
      const pic = desc(gf, P, 'pic')[0];
      if (pic) { await this.renderPic(pic, parent, ctx, relsPath, (x) => T({ ...x })); return; }
      el.append(h('div', { class: 'ppt-ph', style: { inset: 0 } }, 'Embedded object'));
    }
    parent.append(el);
  }

  // ---------- text ----------
  /** Collect level properties (lvl1pPr … lvl9pPr) from list-style containers, lowest priority first. */
  lvlProps(lists, lvl, ctx) {
    const out = { sz: 1800, b: false, i: false, u: false, color: null, font: null, algn: 'l', bu: null, marL: 0, indent: 0, spcBef: null, spcAft: null, lnSpc: null };
    for (const L of lists) {
      if (!L) continue;
      const pp = kid(L, A, `lvl${lvl + 1}pPr`); if (!pp) continue;
      if (pp.getAttribute('algn')) out.algn = pp.getAttribute('algn');
      if (pp.getAttribute('marL') != null) out.marL = px(pp.getAttribute('marL'));
      if (pp.getAttribute('indent') != null) out.indent = px(pp.getAttribute('indent'));
      this.paraExtras(pp, out, ctx);
      this.runProps(kid(pp, A, 'defRPr'), out, ctx);
    }
    return out;
  }
  paraExtras(pp, out, ctx) {
    if (kid(pp, A, 'buNone')) out.bu = null;
    const bc = kid(pp, A, 'buChar'); if (bc) out.bu = { ch: bc.getAttribute('char') || '•' };
    const ba = kid(pp, A, 'buAutoNum'); if (ba) out.bu = { auto: ba.getAttribute('type') || 'arabicPeriod', start: +(ba.getAttribute('startAt') || 1) };
    const bclr = kid(pp, A, 'buClr'); if (bclr && out.bu) out.bu.color = this.color(bclr, ctx);
    const sp = (n) => { const e = kid(pp, A, n); if (!e) return undefined; const pts = kid(e, A, 'spcPts'), pct = kid(e, A, 'spcPct'); return pts ? { pt: +pts.getAttribute('val') / 100 } : pct ? { pct: +pct.getAttribute('val') / 100000 } : undefined; };
    const b = sp('spcBef'); if (b) out.spcBef = b; const a = sp('spcAft'); if (a) out.spcAft = a; const l = sp('lnSpc'); if (l) out.lnSpc = l;
  }
  runProps(rPr, out, ctx) {
    if (!rPr) return out;
    if (rPr.getAttribute('sz')) out.sz = +rPr.getAttribute('sz');
    if (rPr.getAttribute('b') != null) out.b = rPr.getAttribute('b') === '1' || rPr.getAttribute('b') === 'true';
    if (rPr.getAttribute('i') != null) out.i = rPr.getAttribute('i') === '1' || rPr.getAttribute('i') === 'true';
    if (rPr.getAttribute('u') != null) out.u = rPr.getAttribute('u') !== 'none';
    if (rPr.getAttribute('strike') != null) out.strike = rPr.getAttribute('strike') !== 'noStrike';
    if (rPr.getAttribute('baseline')) out.baseline = +rPr.getAttribute('baseline');
    if (rPr.getAttribute('cap') === 'all') out.caps = true;
    const sf = kid(rPr, A, 'solidFill'); if (sf) out.color = this.color(sf, ctx);
    const gf = kid(rPr, A, 'gradFill'); if (gf) { const g = desc(gf, A, 'gs')[0]; if (g) out.color = this.color(g, ctx); }
    const lat = kid(rPr, A, 'latin'); if (lat) { let f = lat.getAttribute('typeface'); if (f === '+mj-lt') f = ctx.fonts.mj; else if (f === '+mn-lt') f = ctx.fonts.mn; if (f) out.font = f; }
    const hl = kid(rPr, A, 'highlight'); if (hl) out.hl = this.color(hl, ctx);
    return out;
  }

  renderText(txBody, ctx, o) {
    const { ph, lph, mph, style, level } = o;
    const bodyPr = kid(txBody, A, 'bodyPr');
    const bp = (n) => {
      for (const src of [bodyPr, lph && desc(lph, A, 'bodyPr')[0], mph && desc(mph, A, 'bodyPr')[0]]) if (src && src.getAttribute(n) != null) return src.getAttribute(n);
      return null;
    };
    const tx = h('div', { class: 'tx', spellcheck: 'false' });
    if (!o.inTable) {
      const ins = (n, d) => px(bp(n) ?? d);
      tx.style.padding = `${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px`;
      const anchor = bp('anchor') || (ph && /title/i.test(ph.type) && !lph ? 'ctr' : 't');
      tx.style.justifyContent = { t: 'flex-start', ctr: 'center', b: 'flex-end', just: 'center', dist: 'center' }[anchor] || 'flex-start';
      if (bp('wrap') === 'none') tx.style.whiteSpace = 'nowrap';
      const vert = bp('vert'); if (vert === 'vert' || vert === 'eaVert') tx.style.writingMode = 'vertical-rl'; else if (vert === 'vert270') { tx.style.writingMode = 'vertical-rl'; tx.style.transform = 'rotate(180deg)'; }
    } else tx.style.position = 'relative';
    const fa = bodyPr && kid(bodyPr, A, 'normAutofit');
    const fontScale = fa && fa.getAttribute('fontScale') ? +fa.getAttribute('fontScale') / 100000 : 1;
    const lnRed = fa && fa.getAttribute('lnSpcReduction') ? +fa.getAttribute('lnSpcReduction') / 100000 : 0;

    // which master text style applies
    let txStyle = null;
    if (ctx.txStyles) {
      const t = ph ? ph.type : null;
      if (o.inTable || level !== 'slide') txStyle = kid(ctx.txStyles, P, 'otherStyle');
      else if (t === 'title' || t === 'ctrTitle') txStyle = kid(ctx.txStyles, P, 'titleStyle');
      else if (t && ['body', 'subTitle', 'obj'].includes(t)) txStyle = kid(ctx.txStyles, P, 'bodyStyle');
      else if (!ph) txStyle = null;
      else txStyle = kid(ctx.txStyles, P, 'otherStyle');
    }
    const lists = [ph ? null : this.defaultTextStyle, txStyle, mph && desc(mph, A, 'lstStyle')[0], lph && desc(lph, A, 'lstStyle')[0], kid(txBody, A, 'lstStyle')];
    const fontRefColor = style && kid(style, A, 'fontRef') ? this.color(kid(style, A, 'fontRef'), ctx) : null;
    const defColor = o.header ? '#ffffff' : (fontRefColor || '#' + (ctx.colors[ctx.clrMap.tx1] || '000000'));

    const runs = []; // global run index across the body
    const paras = kids(txBody, A, 'p');
    const autoCounters = {};
    paras.forEach((p, pi) => {
      const pPr = kid(p, A, 'pPr');
      const lvl = +(pPr && pPr.getAttribute('lvl') || 0);
      const lp = this.lvlProps(lists, lvl, ctx);
      if (pPr) {
        if (pPr.getAttribute('algn')) lp.algn = pPr.getAttribute('algn');
        if (pPr.getAttribute('marL') != null) lp.marL = px(pPr.getAttribute('marL'));
        if (pPr.getAttribute('indent') != null) lp.indent = px(pPr.getAttribute('indent'));
        this.paraExtras(pPr, lp, ctx);
      }
      if (o.header) lp.b = true;
      const pd = h('div', { class: 'ap', 'data-p': pi });
      pd.style.textAlign = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[lp.algn] || 'left';
      if (lp.marL) pd.style.paddingLeft = lp.marL + 'px';
      if (lp.indent) pd.style.textIndent = lp.indent + 'px';
      const baseSz = ptPx(lp.sz / 100) * fontScale;
      const spc = (s) => (s ? (s.pt != null ? ptPx(s.pt) : s.pct * baseSz * 1.2) : 0);
      if (lp.spcBef && pi > 0) pd.style.marginTop = spc(lp.spcBef) * (1 - lnRed) + 'px';
      if (lp.spcAft) pd.style.marginBottom = spc(lp.spcAft) * (1 - lnRed) + 'px';
      if (lp.lnSpc && lp.lnSpc.pct != null) pd.style.lineHeight = Math.max(0.8, 1.2 * lp.lnSpc.pct * (1 - lnRed)).toFixed(2);
      else if (lp.lnSpc && lp.lnSpc.pt != null) pd.style.lineHeight = ptPx(lp.lnSpc.pt) + 'px';
      const hasText = kids(p, A, 'r').some((r) => (kid(r, A, 't')?.textContent || '').length) || kids(p, A, 'fld').length;
      if (lp.bu && hasText) {
        let label = lp.bu.ch;
        if (lp.bu.auto) {
          const k = lvl + ':' + lp.bu.auto; autoCounters[k] = (autoCounters[k] ?? lp.bu.start - 1) + 1;
          const n = autoCounters[k];
          label = /alphaLc/.test(lp.bu.auto) ? String.fromCharCode(96 + n) : /alphaUc/.test(lp.bu.auto) ? String.fromCharCode(64 + n) : /roman/i.test(lp.bu.auto) ? ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x'][n - 1] || n : n;
          label += /ParenR/.test(lp.bu.auto) ? ')' : /ParenBoth/.test(lp.bu.auto) ? ')' : '.';
        }
        if (/^[-]$/.test(label)) label = '•';
        pd.dataset.bu = label + ' ';
      }
      const st = (rp) => {
        const css = { fontSize: (ptPx(rp.sz / 100) * fontScale).toFixed(2) + 'px', color: rp.color || defColor };
        if (rp.b) css.fontWeight = '700'; if (rp.i) css.fontStyle = 'italic';
        const deco = []; if (rp.u) deco.push('underline'); if (rp.strike) deco.push('line-through'); if (deco.length) css.textDecoration = deco.join(' ');
        if (rp.font) css.fontFamily = `"${rp.font}", Calibri, Carlito, Arial, sans-serif`;
        if (rp.caps) css.textTransform = 'uppercase';
        if (rp.baseline) { css.verticalAlign = rp.baseline > 0 ? 'super' : 'sub'; css.fontSize = (ptPx(rp.sz / 100) * fontScale * 0.7).toFixed(2) + 'px'; }
        if (rp.hl) css.background = rp.hl;
        return css;
      };
      pd.style.fontSize = (baseSz).toFixed(2) + 'px';
      pd.style.color = lp.color || defColor;
      for (const c of Array.from(p.children)) {
        if (c.namespaceURI !== A) continue;
        if (c.localName === 'r') {
          const t = kid(c, A, 't'); const text = t ? t.textContent : '';
          const idx = runs.push(c) - 1;
          if (!text) continue;
          const rp = this.runProps(kid(c, A, 'rPr'), { ...lp }, ctx);
          const span = h('span', { 'data-r': idx }); Object.assign(span.style, st(rp)); span.textContent = text;
          pd.append(span);
        } else if (c.localName === 'br') {
          const idx = runs.push(c) - 1;
          pd.append(h('span', { 'data-r': idx }, '\n'));
        } else if (c.localName === 'fld') {
          const idx = runs.push(c) - 1;
          const t = kid(c, A, 't');
          let text = t ? t.textContent : '';
          if (c.getAttribute('type') === 'slidenum' && o.slide) text = String(o.slide.i + 1);
          const rp = this.runProps(kid(c, A, 'rPr'), { ...lp }, ctx);
          const span = h('span', { 'data-keep': idx, contenteditable: 'false' }); Object.assign(span.style, st(rp)); span.textContent = text;
          pd.append(span);
        } else if (c.localName === 'endParaRPr') {
          if (c.getAttribute('sz')) pd.style.fontSize = (ptPx(+c.getAttribute('sz') / 100) * fontScale).toFixed(2) + 'px';
        }
      }
      if (!pd.childNodes.length) pd.append(h('br'));
      tx.append(pd);
    });
    if (level === 'slide' && o.slide) {
      const body = { txBody, el: tx, runs, paras, slide: o.slide };
      body.sig = blocksSignature(extractBlocks(tx));
      this.bodies.push(body);
      tx.addEventListener('input', () => { this.app.setDirty(true); });
    }
    return tx;
  }

  // ---------- editing ----------
  async setEditing(on) {
    if (on) {
      this.app.loading(true, 'Preparing slides…');
      try { for (const s of this.slides) await this.renderSlide(s); } finally { this.app.loading(false); }
      this.app.toast('Tap any text box on a slide to edit it');
      this.app.toolbar().innerHTML = '';
      const fmt = (cmd, label, style) => h('button', { class: 'tb', style, onmousedown: (e) => e.preventDefault(), onclick: () => { document.execCommand(cmd); this.app.setDirty(true); } }, label);
      this.app.toolbar().append(fmt('bold', 'B', { fontWeight: 800 }), fmt('italic', 'I', { fontStyle: 'italic', fontFamily: 'serif' }), fmt('underline', 'U', { textDecoration: 'underline' }), h('span', { class: 'tb-sep' }), fmt('undo', '↶'), fmt('redo', '↷'));
    }
    this.app.showToolbar(on);
    this.setEditable(on);
  }
  setEditable(on) { for (const b of this.bodies) b.el.contentEditable = on ? 'true' : 'false'; }

  async save() {
    clearMarks(this.list);
    for (const b of this.bodies) {
      const blocks = extractBlocks(b.el);
      const sig = blocksSignature(blocks);
      if (sig === b.sig) continue;
      const xdoc = b.txBody.ownerDocument;
      for (const p of kids(b.txBody, A, 'p')) p.remove();
      let lastP = 0;
      const list = blocks.length ? blocks : [{ p: 0, segs: [] }];
      for (const blk of list) {
        const pi = blk.p != null ? blk.p : lastP; lastP = pi;
        const tpl = b.paras[pi] || b.paras[0];
        const np = xdoc.createElementNS(A, 'a:p');
        const pPr = tpl && kid(tpl, A, 'pPr'); if (pPr) np.append(pPr.cloneNode(true));
        np.append(...buildRuns(xdoc, blk, b.runs, 'a'));
        const end = tpl && kid(tpl, A, 'endParaRPr'); if (end) np.append(end.cloneNode(true));
        b.txBody.append(np);
      }
      b.sig = sig;
      this.dirtySlides.add(b.slide.path);
    }
    for (const p of this.dirtySlides) this.zip.file(p, serializeXml(this.parts.get(p)));
    this.dirtySlides.clear();
    const bytes = await this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: this.mime });
    return { bytes, mime: this.mime };
  }

  // ---------- find ----------
  async find(q) {
    if (q) { this.app.loading(true, 'Searching…'); try { for (const s of this.slides) await this.renderSlide(s); } finally { this.app.loading(false); } }
    this.marks = markText(this.list, q);
    return this.marks.length;
  }
  async findGo(i) {
    this.marks.forEach((m, k) => m.classList.toggle('cur', k === i));
    const m = this.marks[i]; const frame = m.closest('.ppt-frame');
    const r = m.getBoundingClientRect(), hr = this.host.getBoundingClientRect();
    this.host.scrollTop += r.top - hr.top - this.host.clientHeight / 3;
    if (frame) { /* keep horizontal position */ }
  }
  info() { return [['Slides', this.slides.length], ['Slide size', `${Math.round(this.W)} × ${Math.round(this.H)}`]]; }
  destroy() {
    this.io && this.io.disconnect();
    window.removeEventListener('resize', this.onResize);
    this.app.badge(null);
    for (const u of this.imgCache.values()) u && URL.revokeObjectURL(u);
  }
}
