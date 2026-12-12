// Plain text viewer / editor (txt, md, json, xml, log …)
import { h } from '../util.js';

export default class TextViewer {
  constructor({ host, doc, app }) { this.host = host; this.doc = doc; this.app = app; this.canEdit = true; this.mime = 'text/plain'; }
  async open() {
    const b = this.doc.bytes;
    let text;
    if (b[0] === 0xff && b[1] === 0xfe) text = new TextDecoder('utf-16le').decode(b.subarray(2));
    else if (b[0] === 0xfe && b[1] === 0xff) text = new TextDecoder('utf-16be').decode(b.subarray(2));
    else {
      try { text = new TextDecoder('utf-8', { fatal: true }).decode(b); }
      catch { text = new TextDecoder('windows-1252').decode(b); }
    }
    this.bom = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf;
    if (this.bom) text = text.replace(/^﻿/, '');
    this.ta = h('textarea', { class: 'text-edit', spellcheck: 'false', readonly: true });
    this.ta.value = text;
    this.ta.addEventListener('input', () => this.app.setDirty(true));
    this.host.style.overflow = 'hidden';
    this.host.append(this.ta);
    const lines = text.split('\n').length;
    this.lines = lines;
  }
  setEditing(on) { this.ta.readOnly = !on; if (on) this.ta.focus(); }
  async save() {
    let bytes = new TextEncoder().encode(this.ta.value);
    if (this.bom) { const o = new Uint8Array(bytes.length + 3); o.set([0xef, 0xbb, 0xbf]); o.set(bytes, 3); bytes = o; }
    return { bytes, mime: 'text/plain' };
  }
  async find(q) {
    this.hits = [];
    if (!q) return 0;
    const t = this.ta.value.toLowerCase(), ql = q.toLowerCase();
    let i = t.indexOf(ql);
    while (i >= 0 && this.hits.length < 5000) { this.hits.push(i); i = t.indexOf(ql, i + ql.length); }
    this.qlen = q.length;
    return this.hits.length;
  }
  async findGo(i) {
    const p = this.hits[i]; const ta = this.ta;
    ta.focus(); ta.setSelectionRange(p, p + this.qlen);
    const before = ta.value.slice(0, p).split('\n').length - 1;
    ta.scrollTop = Math.max(0, before * 21.75 - ta.clientHeight / 3);
  }
  info() { return [['Lines', this.lines]]; }
  destroy() { this.host.style.overflow = ''; }
}
