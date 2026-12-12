// Spreadsheet viewer + editor (xlsx, xlsm, xls, ods, csv).
// Reading uses SheetJS. Saving .xlsx patches only the edited cells inside the original file,
// so formatting, charts, colours and column widths are preserved.
import { h, loadXLSX, loadJSZip, NS, parseXml, serializeXml, kid, kids, desc, readRels, enablePinch } from '../util.js';
import { evaluate } from './formula.js';

const S = NS.s;
const BATCH = 150;

export default class XlsxViewer {
  constructor({ host, doc, app }) {
    Object.assign(this, { host, doc, app });
    this.canEdit = true; this.zoom = 1;
    this.edits = new Map(); // sheet → Set(addr) edited by the user
    this.recalced = new Map(); // sheet → Set(addr) formula cells whose cached value changed
    this.sel = null;
  }

  async open() {
    const XLSX = this.X = await loadXLSX();
    const b = this.doc.bytes;
    this.isZip = b[0] === 0x50 && b[1] === 0x4b;
    this.isCsv = !!this.doc.det.csv;
    this.ext = (this.doc.name.split('.').pop() || '').toLowerCase();
    this.patchable = this.isZip && ['xlsx', 'xlsm', 'xltx', 'xltm'].includes(this.ext);
    if (this.isZip && !['ods'].includes(this.ext)) this.patchable = true;
    this.mime = this.isCsv ? 'text/csv' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    this.wb = XLSX.read(b, { type: 'array', cellStyles: true, cellNF: true, cellFormula: true, dense: false, codepage: 65001 });
    const hiddenFlags = (this.wb.Workbook && this.wb.Workbook.Sheets) || [];
    this.sheetNames = this.wb.SheetNames.filter((n, i) => !(hiddenFlags[i] && hiddenFlags[i].Hidden === 2));

    this.wrap = h('div', { class: 'xl-wrap' });
    this.grid = h('div', { class: 'xl-grid' });
    this.tabs = h('div', { class: 'xl-tabs' });
    this.wrap.append(this.grid, this.tabs);
    this.host.style.overflow = 'hidden';
    this.host.append(this.wrap);
    this.sheetNames.forEach((n) => this.tabs.append(h('button', { onclick: () => this.showSheet(n) }, n)));
    this.tabs.hidden = this.sheetNames.length < 2 && this.isCsv;

    // formula bar (always visible; read-only until Edit)
    this.addr = h('span', { class: 'addr' }, '');
    this.input = h('input', { type: 'text', placeholder: 'Tap a cell', readonly: true, enterkeyhint: 'next' });
    this.input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); this.commit(); this.move(1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); this.commit(); this.move(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') { this.showSel(); this.input.blur(); }
    });
    this.input.addEventListener('blur', () => this.commit());
    this.bar = h('div', { class: 'formula' }, this.addr, this.input);
    this.app.toolbar().innerHTML = '';
    this.app.toolbar().append(this.bar);
    this.app.showToolbar(true);

    this.grid.addEventListener('click', (e) => {
      const td = e.target.closest('td[data-a]'); if (!td) return;
      this.select(td.dataset.a);
      if (this.app.editing) this.input.focus();
    });
    this.grid.addEventListener('scroll', () => this.maybeMore(), { passive: true });
    enablePinch(this.grid, () => this.zoom, (z) => { this.zoom = z; this.table && (this.table.style.zoom = z); }, 0.4, 3);
    this.app.zoomControls((a) => { this.zoom = a === 'fit' ? 1 : Math.max(0.4, Math.min(3, this.zoom * (a === '+' ? 1.2 : 1 / 1.2))); this.table.style.zoom = this.zoom; });
    document.getElementById('zoomCtl').classList.add('raised');
    this.showSheet(this.sheetNames[0]);
  }

  get ws() { return this.wb.Sheets[this.sheet]; }

  showSheet(name) {
    this.commit();
    this.sheet = name; this.sel = null;
    for (const b of this.tabs.children) b.classList.toggle('on', b.textContent === name);
    const X = this.X, ws = this.ws;
    const range = ws['!ref'] ? X.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    this.range = range;
    this.nCols = Math.min(Math.max(range.e.c + 1 + (this.app.editing ? 5 : 1), 8), 300);
    this.nRows = Math.max(range.e.r + 1 + (this.app.editing ? 50 : 1), 30);
    // merges
    this.cover = new Set(); this.span = new Map();
    for (const m of ws['!merges'] || []) {
      this.span.set(X.utils.encode_cell(m.s), { rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 });
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) this.cover.add(r + ',' + c);
    }
    const cols = ws['!cols'] || [];
    this.colHidden = (c) => cols[c] && cols[c].hidden;
    const table = h('table');
    const cg = h('colgroup', {}, h('col', { style: { width: '44px' } }));
    const head = h('tr', {}, h('th', { class: 'corner' }, ''));
    for (let c = 0; c < this.nCols; c++) {
      if (this.colHidden(c)) continue;
      const ci = cols[c] || {};
      const w = ci.wpx || (ci.wch ? ci.wch * 7 + 5 : (ci.width ? ci.width * 7 + 5 : 72));
      cg.append(h('col', { style: { width: Math.max(24, Math.min(600, w)) + 'px' } }));
      head.append(h('th', {}, X.utils.encode_col(c)));
    }
    table.append(cg, h('thead', {}, head));
    this.tbody = h('tbody');
    table.append(this.tbody);
    table.style.zoom = this.zoom;
    this.table = table;
    this.rowsDone = 0;
    this.grid.innerHTML = '';
    this.grid.append(table);
    this.more = h('div', { class: 'xl-more' });
    this.grid.append(this.more);
    this.grid.scrollTop = 0; this.grid.scrollLeft = 0;
    this.renderRows(BATCH);
    this.input.value = ''; this.addr.textContent = '';
  }

  renderRows(n) {
    const X = this.X, ws = this.ws, rowsInfo = ws['!rows'] || [];
    const end = Math.min(this.nRows, this.rowsDone + n);
    const frag = document.createDocumentFragment();
    for (let r = this.rowsDone; r < end; r++) {
      const ri = rowsInfo[r] || {};
      if (ri.hidden) continue;
      const tr = h('tr', {}, h('th', {}, String(r + 1)));
      if (ri.hpx) tr.style.height = Math.min(400, ri.hpx) + 'px';
      for (let c = 0; c < this.nCols; c++) {
        if (this.colHidden(c) || this.cover.has(r + ',' + c)) continue;
        const a = X.utils.encode_cell({ r, c });
        const td = h('td', { 'data-a': a });
        const sp = this.span.get(a); if (sp) { td.rowSpan = sp.rs; td.colSpan = sp.cs; }
        this.paintCell(td, ws[a], a);
        tr.append(td);
      }
      frag.append(tr);
    }
    this.tbody.append(frag);
    this.rowsDone = end;
    this.more.textContent = this.rowsDone < this.nRows ? 'Scroll for more rows…' : '';
  }
  maybeMore() {
    if (this.rowsDone < this.nRows && this.grid.scrollTop + this.grid.clientHeight > this.grid.scrollHeight - 600) this.renderRows(BATCH);
  }
  paintCell(td, cell, a) {
    td.textContent = this.display(cell);
    td.className = '';
    if (cell && (cell.t === 'n' || (cell.t === 'e'))) td.classList.add('num');
    const s = cell && cell.s;
    td.style.background = '';
    if (s && s.patternType === 'solid' && s.fgColor && s.fgColor.rgb && s.fgColor.rgb.length >= 6) td.style.background = '#' + s.fgColor.rgb.slice(-6);
    const ed = this.edits.get(this.sheet); if (ed && ed.has(a)) td.classList.add('edited');
    if (this.sel === a) td.classList.add('sel');
  }
  display(cell) {
    if (!cell) return '';
    if (cell.w != null) return cell.w;
    if (cell.v == null) return '';
    if (cell.t === 'b') return cell.v ? 'TRUE' : 'FALSE';
    if (cell.t === 'n' && cell.z && cell.z !== 'General') { try { return this.X.SSF.format(cell.z, cell.v); } catch {} }
    if (cell.t === 'n') return String(Math.round(cell.v * 1e10) / 1e10);
    return String(cell.v);
  }
  tdFor(a) { return this.tbody.querySelector(`td[data-a="${a}"]`); }

  select(a) {
    this.commit();
    const prev = this.sel && this.tdFor(this.sel); if (prev) prev.classList.remove('sel');
    this.sel = a;
    const td = this.tdFor(a); if (td) td.classList.add('sel');
    this.showSel();
  }
  showSel() {
    const cell = this.ws[this.sel];
    this.addr.textContent = this.sel || '';
    this.input.value = !cell ? '' : cell.f ? '=' + cell.f : (cell.t === 'b' ? (cell.v ? 'TRUE' : 'FALSE') : (cell.v != null ? String(cell.v) : ''));
    this.input.dataset.orig = this.input.value;
  }
  move(dr, dc) {
    if (!this.sel) return;
    const p = this.X.utils.decode_cell(this.sel);
    const r = Math.max(0, p.r + dr), c = Math.max(0, p.c + dc);
    while (r >= this.rowsDone && this.rowsDone < this.nRows) this.renderRows(BATCH);
    const a = this.X.utils.encode_cell({ r, c });
    this.select(a);
    const td = this.tdFor(a); td && td.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    if (this.app.editing) this.input.focus();
  }

  commit() {
    if (!this.app.editing || !this.sel || this.input.readOnly) return;
    const raw = this.input.value;
    if (raw === this.input.dataset.orig) return;
    this.input.dataset.orig = raw;
    this.setCell(this.sel, raw);
  }

  setCell(a, raw) {
    const X = this.X, ws = this.ws;
    const old = ws[a];
    let cell;
    const t = raw.trim();
    if (t === '') cell = old && old.s ? { t: 'z', s: old.s } : null;
    else if (t.startsWith('=') && t.length > 1) cell = { t: 'n', f: t.slice(1) };
    else if (/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t)) cell = { t: 'n', v: Number(t) };
    else if (/^[-+]?(\d+\.?\d*|\.\d+)%$/.test(t)) cell = { t: 'n', v: Number(t.slice(0, -1)) / 100, z: '0%' };
    else if (/^(true|false)$/i.test(t)) cell = { t: 'b', v: /^true$/i.test(t) };
    else cell = { t: 's', v: raw };
    if (cell && old) { if (old.s && !cell.s) cell.s = old.s; if (old.z && !cell.z && cell.t === 'n') cell.z = old.z; }
    if (cell) ws[a] = cell; else delete ws[a];
    // grow sheet range
    const p = X.utils.decode_cell(a);
    const rg = ws['!ref'] ? X.utils.decode_range(ws['!ref']) : { s: { r: p.r, c: p.c }, e: { r: p.r, c: p.c } };
    rg.e.r = Math.max(rg.e.r, p.r); rg.e.c = Math.max(rg.e.c, p.c); rg.s.r = Math.min(rg.s.r, p.r); rg.s.c = Math.min(rg.s.c, p.c);
    ws['!ref'] = X.utils.encode_range(rg);
    if (!this.edits.has(this.sheet)) this.edits.set(this.sheet, new Set());
    this.edits.get(this.sheet).add(a);
    this.recalc();
    const td = this.tdFor(a); if (td) this.paintCell(td, ws[a], a);
    this.app.setDirty(true);
  }

  /** Recalculate formula cells of the current sheet with our evaluator (where supported). */
  recalc() {
    const X = this.X, ws = this.ws;
    const memo = new Map();
    const getVal = (a) => {
      const c = ws[a];
      if (!c) return null;
      if (c.f && !c.F) {
        if (memo.has(a)) { const m = memo.get(a); if (m === CYCLE) throw new Error('cycle'); return m; }
        memo.set(a, CYCLE);
        try { const v = evaluate(c.f, getVal, X.utils); memo.set(a, v); return v; }
        catch (e) { memo.set(a, c.v ?? null); throw e; }
      }
      return c.t === 'z' ? null : (c.v ?? null);
    };
    const changed = this.recalced.get(this.sheet) || new Set();
    for (const a of Object.keys(ws)) {
      if (a[0] === '!') continue;
      const c = ws[a];
      if (!c || !c.f || c.F) continue;
      let v;
      try { v = getVal(a); } catch { if (this.edits.get(this.sheet)?.has(a) && c.v === undefined) { c.v = undefined; c.t = 'e'; c.w = '=' + c.f; const td = this.tdFor(a); if (td) this.paintCell(td, c, a); } continue; }
      const nt = typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : v == null ? 'n' : (typeof v === 'string' && v.startsWith('#') ? 'e' : 's');
      const nv = v == null ? 0 : v;
      if (c.v !== nv || c.t !== nt) {
        c.v = nv; c.t = nt;
        c.w = nt === 'n' && c.z && c.z !== 'General' ? (() => { try { return X.SSF.format(c.z, nv); } catch { return String(nv); } })() : undefined;
        changed.add(a);
        const td = this.tdFor(a); if (td) this.paintCell(td, c, a);
      }
    }
    this.recalced.set(this.sheet, changed);
  }

  setEditing(on) {
    this.input.readOnly = !on;
    this.input.placeholder = on ? 'Tap a cell, type, press Enter' : 'Tap a cell';
    if (on) {
      // add room for new rows/cols
      this.showSheet(this.sheet);
      this.app.toast('Tap a cell and type in the bar at the top');
    } else { this.commit(); this.showSheet(this.sheet); }
  }

  // ---------------- saving ----------------
  async save() {
    this.commit();
    const X = this.X;
    if (this.isCsv) {
      const out = X.write(this.wb, { type: 'array', bookType: 'csv', sheet: this.sheetNames[0] });
      return { bytes: new Uint8Array(out), mime: 'text/csv' };
    }
    if (this.patchable) {
      try { return { bytes: await this.patchSave(), mime: this.mime }; }
      catch (e) { console.warn('patch save failed, falling back', e); }
    }
    const out = X.write(this.wb, { type: 'array', bookType: 'xlsx', cellStyles: true });
    const name = this.doc.name.replace(/\.(xls|ods|xlsb|xlsm|xlsx|xlt)$/i, '') + '.xlsx';
    if (!this.patchable) this.app.toast('Saved as .xlsx (some formatting may be simplified)');
    return { bytes: new Uint8Array(out), mime: this.mime, name: name !== this.doc.name ? name : undefined };
  }

  async patchSave() {
    const X = this.X;
    const JSZip = await loadJSZip();
    const zip = await JSZip.loadAsync(this.doc.bytes);
    const rootRels = await readRels(zip, '');
    let wbPath = 'xl/workbook.xml';
    for (const r of rootRels.values()) if (r.type.endsWith('/officeDocument')) wbPath = r.target;
    const wbXml = parseXml(await zip.file(wbPath).async('string'));
    const wbRels = await readRels(zip, wbPath);
    const sheetPath = new Map();
    for (const s of desc(wbXml, S, 'sheet')) {
      const rid = s.getAttributeNS(NS.r, 'id') || s.getAttribute('r:id');
      const rel = wbRels.get(rid); if (rel) sheetPath.set(s.getAttribute('name'), rel.target);
    }
    let formulasTouched = false;
    const names = new Set([...this.edits.keys(), ...this.recalced.keys()]);
    for (const name of names) {
      const edited = this.edits.get(name) || new Set();
      const rec = this.recalced.get(name) || new Set();
      if (!edited.size && !rec.size) continue;
      const p = sheetPath.get(name); if (!p || !zip.file(p)) throw new Error('sheet part missing');
      const sx = parseXml(await zip.file(p).async('string'));
      const sd = desc(sx, S, 'sheetData')[0];
      const rows = new Map();
      for (const r of kids(sd, S, 'row')) { const n = +r.getAttribute('r'); if (!n) throw new Error('row without r'); rows.set(n, r); }
      const ws = this.wb.Sheets[name];
      const mk = (l) => sx.createElementNS(S, l);
      const findCell = (a, create) => {
        const { r, c } = X.utils.decode_cell(a);
        let row = rows.get(r + 1);
        if (!row) {
          if (!create) return null;
          row = mk('row'); row.setAttribute('r', String(r + 1));
          const after = kids(sd, S, 'row').find((x) => +x.getAttribute('r') > r + 1);
          sd.insertBefore(row, after || null); rows.set(r + 1, row);
        }
        let cel = kids(row, S, 'c').find((x) => x.getAttribute('r') === a);
        if (!cel && create) {
          cel = mk('c'); cel.setAttribute('r', a);
          const after = kids(row, S, 'c').find((x) => X.utils.decode_cell(x.getAttribute('r')).c > c);
          row.insertBefore(cel, after || null);
          row.removeAttribute('spans');
        }
        return cel;
      };
      const vText = (cell) => cell.t === 'b' ? (cell.v ? '1' : '0') : String(cell.v);
      for (const a of edited) {
        const cel = findCell(a, true);
        // edited cell was the master of a shared formula → expand dependants to plain formulas
        const oldF = kid(cel, S, 'f');
        if (oldF && oldF.getAttribute('t') === 'shared' && oldF.getAttribute('ref')) {
          const si = oldF.getAttribute('si');
          for (const f of desc(sd, S, 'f')) {
            if (f === oldF || f.getAttribute('t') !== 'shared' || f.getAttribute('si') !== si) continue;
            const ca = f.parentNode.getAttribute('r'); const mc = ws[ca];
            if (mc && mc.f) { f.removeAttribute('t'); f.removeAttribute('si'); f.removeAttribute('ref'); f.textContent = mc.f; }
          }
        }
        for (const ch of Array.from(cel.children)) if (['f', 'v', 'is'].includes(ch.localName)) ch.remove();
        cel.removeAttribute('t'); cel.removeAttribute('cm'); cel.removeAttribute('vm');
        const cell = ws[a];
        if (!cell || cell.t === 'z' || (cell.v == null && !cell.f)) continue;
        if (cell.f) {
          formulasTouched = true;
          const f = mk('f'); f.textContent = cell.f; cel.append(f);
          if (cell.v != null && cell.t !== 'e') {
            if (cell.t === 's') cel.setAttribute('t', 'str'); else if (cell.t === 'b') cel.setAttribute('t', 'b');
            const v = mk('v'); v.textContent = vText(cell); cel.append(v);
          }
        } else if (cell.t === 'n') { const v = mk('v'); v.textContent = String(cell.v); cel.append(v); }
        else if (cell.t === 'b') { cel.setAttribute('t', 'b'); const v = mk('v'); v.textContent = cell.v ? '1' : '0'; cel.append(v); }
        else { cel.setAttribute('t', 'inlineStr'); const is = mk('is'); const t = mk('t'); t.setAttributeNS(NS.xml, 'xml:space', 'preserve'); t.textContent = String(cell.v); is.append(t); cel.append(is); }
        if (cell.z === '0%' && !cel.getAttribute('s')) { /* keep default style */ }
      }
      for (const a of rec) {
        if (edited.has(a)) continue;
        const cel = findCell(a, false); if (!cel) continue;
        const cell = ws[a]; if (!cell || !kid(cel, S, 'f')) continue;
        formulasTouched = true;
        let v = kid(cel, S, 'v'); if (!v) { v = mk('v'); cel.append(v); }
        v.textContent = vText(cell);
        if (cell.t === 's') cel.setAttribute('t', 'str'); else if (cell.t === 'b') cel.setAttribute('t', 'b'); else if (cell.t === 'e') cel.setAttribute('t', 'e'); else cel.removeAttribute('t');
      }
      const dim = desc(sx, S, 'dimension')[0];
      if (dim && ws['!ref']) dim.setAttribute('ref', ws['!ref']);
      zip.file(p, serializeXml(sx));
    }
    if (formulasTouched) {
      // make Excel recalculate everything on open, drop the stale calculation chain
      let calc = desc(wbXml, S, 'calcPr')[0];
      if (!calc) {
        calc = wbXml.createElementNS(S, 'calcPr');
        const order = ['sheets', 'functionGroups', 'externalReferences', 'definedNames'];
        let anchor = null;
        for (const o of order) { const e = kid(wbXml.documentElement, S, o); if (e) anchor = e; }
        anchor ? anchor.after(calc) : wbXml.documentElement.append(calc);
      }
      calc.setAttribute('fullCalcOnLoad', '1');
      zip.file(wbPath, serializeXml(wbXml));
      for (const [id, r] of wbRels) {
        if (r.type.endsWith('/calcChain')) {
          zip.remove(r.target);
          const relPath = wbPath.replace(/[^/]+$/, '_rels/') + wbPath.split('/').pop() + '.rels';
          const rx = parseXml(await zip.file(relPath).async('string'));
          for (const e of desc(rx, NS.rel, 'Relationship')) if (e.getAttribute('Id') === id) e.remove();
          zip.file(relPath, serializeXml(rx));
          const ctx = parseXml(await zip.file('[Content_Types].xml').async('string'));
          for (const e of desc(ctx, NS.ct, 'Override')) if (e.getAttribute('PartName') === '/' + r.target) e.remove();
          zip.file('[Content_Types].xml', serializeXml(ctx));
        }
      }
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: this.mime });
  }
  async afterSave(out) {
    this.doc.bytes = out.bytes;
    this.edits.clear(); this.recalced.clear();
    if (out.name && /\.xlsx$/i.test(out.name)) { this.patchable = true; this.isZip = true; }
    this.showSheet(this.sheet);
  }

  // ---------------- find ----------------
  async find(q) {
    this.hits = [];
    if (!q) return 0;
    const ql = q.toLowerCase();
    for (const n of this.sheetNames) {
      const ws = this.wb.Sheets[n];
      for (const a of Object.keys(ws)) if (a[0] !== '!' && this.display(ws[a]).toLowerCase().includes(ql)) this.hits.push([n, a]);
    }
    const X = this.X;
    this.hits.sort((x, y) => x[0] === y[0] ? (X.utils.decode_cell(x[1]).r - X.utils.decode_cell(y[1]).r) || (X.utils.decode_cell(x[1]).c - X.utils.decode_cell(y[1]).c) : this.sheetNames.indexOf(x[0]) - this.sheetNames.indexOf(y[0]));
    return this.hits.length;
  }
  async findGo(i) {
    const [n, a] = this.hits[i];
    if (n !== this.sheet) this.showSheet(n);
    const r = this.X.utils.decode_cell(a).r;
    while (r >= this.rowsDone && this.rowsDone < this.nRows) this.renderRows(BATCH);
    this.select(a);
    const td = this.tdFor(a); td && td.scrollIntoView({ block: 'center', inline: 'center' });
  }
  info() {
    return [['Sheets', this.sheetNames.join(', ')], ['Saving', this.patchable ? 'Keeps original formatting' : (this.isCsv ? 'CSV text' : 'Converted to .xlsx')]];
  }
  destroy() { this.host.style.overflow = ''; document.getElementById('zoomCtl').classList.remove('raised'); }
}
const CYCLE = Symbol('cycle');
