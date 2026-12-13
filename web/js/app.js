import { $, $$, h, toast, loading, dialog, fmtSize, base64FromBytes, loadJSZip, loadXLSX } from './util.js';

// Android bridge (injected by the native app). In a normal browser it is absent and we fall back to <input>/<a download>.
const Native = window.Native || null;

export const KINDS = {
  pdf: { label: 'PDF', short: 'PDF', color: 'var(--k-pdf)', mod: './viewers/pdf.js' },
  docx: { label: 'Word document', short: 'DOC', color: 'var(--k-docx)', mod: './viewers/docx.js' },
  xlsx: { label: 'Spreadsheet', short: 'XLS', color: 'var(--k-xlsx)', mod: './viewers/xlsx.js' },
  pptx: { label: 'Presentation', short: 'PPT', color: 'var(--k-pptx)', mod: './viewers/pptx.js' },
  text: { label: 'Text', short: 'TXT', color: 'var(--k-text)', mod: './viewers/text.js' },
  img: { label: 'Image', short: 'IMG', color: 'var(--k-img)', mod: './viewers/image.js' },
  unsupported: { label: 'File', short: '?', color: '#999', mod: './viewers/unsupported.js' },
};

const state = { doc: null, viewer: null, editing: false, dirty: false, findOpen: false };

// ---------------- file type detection ----------------
const extOf = (name) => (name.match(/\.([a-z0-9]+)$/i) || [])[1]?.toLowerCase() || '';
async function detectKind(name, bytes) {
  const ext = extOf(name);
  const b = bytes;
  const startsWith = (...sig) => sig.every((v, i) => b[i] === v);
  if (startsWith(0x25, 0x50, 0x44, 0x46)) return { kind: 'pdf' };
  if (startsWith(0x50, 0x4b)) {
    if (['docx', 'docm', 'dotx', 'dotm'].includes(ext)) return { kind: 'docx' };
    if (['xlsx', 'xlsm', 'xltx', 'ods'].includes(ext)) return { kind: 'xlsx' };
    if (['pptx', 'pptm', 'ppsx', 'potx'].includes(ext)) return { kind: 'pptx' };
    try {
      const JSZip = await loadJSZip();
      const zip = await JSZip.loadAsync(b);
      if (zip.file('word/document.xml')) return { kind: 'docx' };
      if (zip.file('xl/workbook.xml')) return { kind: 'xlsx' };
      if (zip.file('ppt/presentation.xml')) return { kind: 'pptx' };
      const mt = zip.file('mimetype') && (await zip.file('mimetype').async('string'));
      if (mt && mt.includes('spreadsheet')) return { kind: 'xlsx' };
      if (mt && mt.includes('text')) return { kind: 'unsupported', why: 'odt' };
      if (mt && mt.includes('presentation')) return { kind: 'unsupported', why: 'odp' };
    } catch { /* not a zip */ }
    return { kind: 'unsupported', why: 'zip' };
  }
  if (startsWith(0xd0, 0xcf, 0x11, 0xe0)) { // old binary Office / encrypted OOXML
    if (['xls', 'xlt'].includes(ext)) return { kind: 'xlsx' };
    if (['docx', 'xlsx', 'pptx'].includes(ext)) return { kind: 'unsupported', why: 'encrypted' };
    if (ext === 'doc') return { kind: 'unsupported', why: 'doc' };
    if (ext === 'ppt' || ext === 'pps') return { kind: 'unsupported', why: 'ppt' };
    return { kind: 'xlsx' }; // let SheetJS try
  }
  if (startsWith(0x89, 0x50, 0x4e, 0x47) || startsWith(0xff, 0xd8) || startsWith(0x47, 0x49, 0x46) || startsWith(0x42, 0x4d) ||
      (startsWith(0x52, 0x49, 0x46, 0x46) && b[8] === 0x57 && b[9] === 0x45)) return { kind: 'img' };
  if (['csv', 'tsv'].includes(ext)) return { kind: 'xlsx', csv: true };
  if (['doc'].includes(ext)) return { kind: 'unsupported', why: 'doc' };
  if (['ppt', 'pps'].includes(ext)) return { kind: 'unsupported', why: 'ppt' };
  // text?
  let zeros = 0;
  for (let i = 0; i < Math.min(b.length, 4096); i++) if (b[i] === 0) zeros++;
  if (zeros === 0 || ['txt', 'md', 'json', 'xml', 'log', 'html', 'htm', 'ini', 'yaml', 'yml'].includes(ext)) return { kind: 'text' };
  return { kind: 'unsupported', why: 'unknown' };
}

// ---------------- recent files ----------------
const RKEY = 'dp.recent';
const getRecent = () => { try { return JSON.parse(localStorage.getItem(RKEY)) || []; } catch { return []; } };
const setRecent = (l) => { localStorage.setItem(RKEY, JSON.stringify(l.slice(0, 40))); renderRecent(); };
function addRecent(entry) {
  if (!entry.uri) return;
  setRecent([{ ...entry, time: Date.now() }, ...getRecent().filter((r) => r.uri !== entry.uri)]);
}
function renderRecent() {
  const list = $('#recentList'); list.innerHTML = '';
  const items = getRecent();
  $('#recentEmpty').hidden = items.length > 0;
  $('#btnClearRecent').hidden = items.length === 0;
  for (const r of items) {
    const k = KINDS[r.kind] || KINDS.unsupported;
    const when = new Date(r.time);
    const li = h('li', {},
      h('div', { class: 'ficon', style: { background: k.color } }, k.short),
      h('div', { class: 'rmeta' }, h('div', { class: 'rname' }, r.name), h('div', { class: 'rsub' }, `${when.toLocaleDateString()} ${when.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}${r.size ? ' · ' + fmtSize(r.size) : ''}`)),
      h('button', { class: 'rdel', 'aria-label': 'Remove from list', onclick: (e) => { e.stopPropagation(); setRecent(getRecent().filter((x) => x.uri !== r.uri)); } }, '×'));
    li.addEventListener('click', () => {
      if (Native) { loading(true); Native.openUri(r.uri); } else toast('Re-open this file from your device');
    });
    list.append(li);
  }
}

// ---------------- open ----------------
async function openBytes({ bytes, name, uri = null, writable = false, size = null, startEditing = false }) {
  if (state.viewer && !(await confirmLeave())) return;
  closeViewer();
  loading(true);
  try {
    const det = await detectKind(name, bytes);
    const kind = det.kind;
    const mod = await import(KINDS[kind].mod);
    // fresh element each time so listeners from the previous document are dropped
    const old = $('#docHost'); const host = old.cloneNode(false); old.replaceWith(host); host.removeAttribute('style');
    state.doc = { bytes, name, uri, writable, size: size ?? bytes.length, kind, det };
    $('#docTitle').textContent = name;
    $('#docSub').textContent = `${KINDS[kind].label} · ${fmtSize(state.doc.size)}`;
    showScreen('viewer');
    const viewer = new mod.default({ host, doc: state.doc, app: viewerApi });
    state.viewer = viewer;
    await viewer.open();
    $('#btnEdit').hidden = !viewer.canEdit;
    setEditing(false);
    if (uri) addRecent({ uri, name, kind, size: state.doc.size });
    if (startEditing && viewer.canEdit) setEditing(true);
  } catch (err) {
    console.error(err);
    showScreen('home');
    closeViewer();
    dialog('Could not open file', String(err && err.message || err));
  } finally { loading(false); }
}

function closeViewer() {
  try { state.viewer && state.viewer.destroy && state.viewer.destroy(); } catch (e) { console.warn(e); }
  state.viewer = null; state.doc = null; state.dirty = false; state.editing = false;
  closeFind();
  $('#docHost').innerHTML = '';
  $('#toolbar').innerHTML = ''; $('#toolbar').hidden = true;
  $('#pageBadge').hidden = true; $('#zoomCtl').hidden = true;
  $('#btnSave').hidden = true; $('#btnEdit').hidden = true;
}

async function confirmLeave() {
  if (!state.dirty) return true;
  const v = await dialog('Unsaved changes', 'You have changes that are not saved yet.', [
    { label: 'Discard', value: 'discard', cls: 'danger' }, { label: 'Cancel', value: null }, { label: 'Save', value: 'save', cls: 'primary' }]);
  if (v === 'save') return await doSave('overwrite');
  return v === 'discard';
}

function showScreen(id) { for (const s of $$('.screen')) s.classList.toggle('active', s.id === id); }

// ---------------- API given to viewers ----------------
const viewerApi = {
  setDirty(d = true) { state.dirty = d; $('#btnSave').hidden = !d; },
  toolbar: () => $('#toolbar'),
  showToolbar(on) { $('#toolbar').hidden = !on; },
  badge(text) { const b = $('#pageBadge'); b.hidden = text == null; if (text != null) b.textContent = text; },
  zoomControls(handler) { const z = $('#zoomCtl'); z.hidden = !handler; viewerApi._zoom = handler; },
  get editing() { return state.editing; },
  toast, dialog, loading,
};

function setEditing(on) {
  const v = state.viewer;
  if (!v) return;
  state.editing = on;
  const b = $('#btnEdit');
  b.textContent = on ? 'Done' : (v.editLabel || 'Edit');
  b.classList.toggle('on', on);
  v.setEditing && v.setEditing(on);
}

// ---------------- saving / sharing ----------------
const callbacks = new Map();
let cbSeq = 0;
function nativeCall(fn) { return new Promise((res) => { const id = 'cb' + (++cbSeq); callbacks.set(id, res); fn(id); }); }

function pushBytesToNative(bytes) {
  const token = Native.saveBegin();
  const CH = 768 * 1024;
  for (let i = 0; i < bytes.length; i += CH) Native.saveChunk(token, base64FromBytes(bytes.subarray(i, i + CH)));
  return token;
}

async function doSave(mode) {
  const v = state.viewer;
  if (!v || !v.save) return false;
  loading(true, 'Saving…');
  try {
    const out = await v.save();
    const name = out.name || state.doc.name;
    let ok = false, newUri = null;
    if (Native) {
      const token = pushBytesToNative(out.bytes);
      const target = mode === 'overwrite' && state.doc.uri ? state.doc.uri : '';
      const res = JSON.parse(await nativeCall((id) => Native.saveEnd(token, name, out.mime, target, id)));
      ok = res.ok;
      if (res.ok) { newUri = res.uri || null; toast(res.message || 'Saved'); } else if (res.message) toast(res.message);
    } else {
      const a = h('a', { href: URL.createObjectURL(new Blob([out.bytes], { type: out.mime })), download: name });
      document.body.append(a); a.click(); a.remove();
      ok = true; toast('Downloaded ' + name);
    }
    if (ok) {
      state.doc.bytes = out.bytes; state.doc.size = out.bytes.length;
      if (out.name) { state.doc.name = out.name; $('#docTitle').textContent = out.name; }
      if (newUri) { state.doc.uri = newUri; addRecent({ uri: newUri, name: state.doc.name, kind: state.doc.kind, size: out.bytes.length }); }
      $('#docSub').textContent = `${KINDS[state.doc.kind].label} · ${fmtSize(state.doc.size)}`;
      viewerApi.setDirty(false);
      v.afterSave && (await v.afterSave(out));
    }
    return ok;
  } catch (err) {
    console.error(err);
    dialog('Save failed', String(err && err.message || err));
    return false;
  } finally { loading(false); }
}

async function doShare() {
  const v = state.viewer; if (!v) return;
  let bytes = state.doc.bytes, mime = 'application/octet-stream', name = state.doc.name;
  if (state.dirty && v.save) { const out = await v.save(); bytes = out.bytes; mime = out.mime; name = out.name || name; }
  else if (v.mime) mime = v.mime;
  if (Native) { const token = pushBytesToNative(bytes); Native.share(token, name, mime); return; }
  const file = new File([bytes], name, { type: mime });
  if (navigator.canShare && navigator.canShare({ files: [file] })) { try { await navigator.share({ files: [file] }); } catch {} }
  else toast('Sharing is available in the Android app');
}

// ---------------- find ----------------
let findIdx = 0, findCount = 0;
function openFind() {
  const v = state.viewer;
  if (!v || !v.find) return toast('Find is not available for this file');
  state.findOpen = true;
  const tb = $('#toolbar');
  tb.dataset.prev = tb.hidden ? '1' : '';
  tb._saved = Array.from(tb.childNodes);
  tb.innerHTML = '';
  const inp = h('input', { type: 'search', placeholder: 'Find in document' });
  const count = h('span', { class: 'count' }, '');
  const go = async (d) => { if (!findCount) return; findIdx = (findIdx + d + findCount) % findCount; count.textContent = `${findIdx + 1}/${findCount}`; await v.findGo(findIdx); };
  const run = async () => { findCount = await v.find(inp.value.trim()); findIdx = 0; count.textContent = findCount ? `1/${findCount}` : (inp.value ? '0' : ''); if (findCount) await v.findGo(0); };
  inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); findCount ? go(1) : run(); } });
  inp.addEventListener('input', debounceFind(run));
  tb.append(h('div', { class: 'find-bar' }, inp, count,
    h('button', { class: 'tb', onclick: () => go(-1), 'aria-label': 'Previous' }, '▲'),
    h('button', { class: 'tb', onclick: () => go(1), 'aria-label': 'Next' }, '▼'),
    h('button', { class: 'tb', onclick: closeFind, 'aria-label': 'Close find' }, '✕')));
  tb.hidden = false;
  setTimeout(() => inp.focus(), 30);
}
function debounceFind(fn) { let t; return () => { clearTimeout(t); t = setTimeout(fn, 350); }; }
function closeFind() {
  if (!state.findOpen) return;
  state.findOpen = false;
  const tb = $('#toolbar');
  tb.innerHTML = '';
  if (tb._saved) tb.append(...tb._saved);
  tb.hidden = tb.dataset.prev === '1';
  state.viewer && state.viewer.find && state.viewer.find('');
}

async function showInfo() {
  const d = state.doc; if (!d) return;
  const rows = [['Name', d.name], ['Type', KINDS[d.kind].label], ['Size', fmtSize(d.size)], ['Saved to', d.uri ? (d.writable ? 'Original file (can overwrite)' : 'Read-only source — Save makes a copy') : 'Not saved yet']];
  if (state.viewer && state.viewer.info) rows.push(...state.viewer.info());
  const t = h('table', { class: 'info-table' }, rows.map(([k, v]) => h('tr', {}, h('td', {}, k), h('td', {}, String(v)))));
  dialog('File info', t);
}

// ---------------- new documents ----------------
async function newDoc(kind) {
  if (kind === 'txt') return openBytes({ bytes: new Uint8Array(0), name: 'Note.txt', startEditing: true });
  if (kind === 'xlsx') {
    const XLSX = await loadXLSX();
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['']]), 'Sheet1');
    const bytes = new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
    return openBytes({ bytes, name: 'Spreadsheet.xlsx', startEditing: true });
  }
  if (kind === 'docx') {
    const JSZip = await loadJSZip();
    const z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('word/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
    z.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>');
    const bytes = await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return openBytes({ bytes, name: 'Document.docx', startEditing: true });
  }
}

// ---------------- native entry points ----------------
window.App = {
  /** Native tells us a file is available at an internal URL. */
  async openNative(json) {
    const info = typeof json === 'string' ? JSON.parse(json) : json;
    if (info.error) { loading(false); toast(info.error); if (info.uri) setRecent(getRecent().filter((x) => x.uri !== info.uri)); return; }
    try {
      loading(true);
      const resp = await fetch('/__file/' + info.token);
      if (!resp.ok) throw new Error('Could not read the file (' + resp.status + ')');
      const bytes = new Uint8Array(await resp.arrayBuffer());
      await openBytes({ bytes, name: info.name || 'file', uri: info.uri, writable: !!info.writable, size: bytes.length });
    } catch (e) { loading(false); dialog('Could not open file', String(e.message || e)); }
  },
  cb(id, json) { const f = callbacks.get(id); callbacks.delete(id); f && f(json); },
  pickCancelled() { loading(false); },
  /** Android back button. Return 'true' if handled. */
  onBack() {
    if (dialog.active) { dialog.active(); return 'true'; }
    if (!$('#menu').hidden) { $('#menu').hidden = true; return 'true'; }
    if (state.findOpen) { closeFind(); return 'true'; }
    if (state.viewer) { goHome(); return 'true'; }
    return 'false';
  },
};

async function goHome() {
  if (state.editing && state.viewer && state.viewer.leaveEditOnBack && !state.dirty) { setEditing(false); return; }
  if (!(await confirmLeave())) return;
  closeViewer();
  showScreen('home');
  renderRecent();
}

// ---------------- about / copyright ----------------
// Shown once on the very first launch, and any time from the ⓘ button on the home screen.
// When you release a new version, raise APP_VERSION together with versionName in android/app/build.gradle.kts.
const APP_VERSION = '1.1';
const ABOUT_SEEN_KEY = 'docpocket.aboutSeen';

function aboutBody() {
  const logo = $('#home .logo').cloneNode(true);
  return h('div', { class: 'about' },
    logo,
    h('div', { class: 'about-app' }, 'DocPocket'),
    h('div', { class: 'about-ver' }, `Version ${APP_VERSION} · Ad-free document reader`),
    h('div', { class: 'about-by' }, 'Designed and developed by'),
    h('div', { class: 'about-name' }, 'Subhajit Dey'),
    h('div', { class: 'about-co' }, 'Deyta Loops (DL)'),
    h('p', { class: 'about-copy' }, `© ${Math.max(2026, new Date().getFullYear())} Subhajit Dey, Deyta Loops (DL). All rights reserved.`),
    h('p', { class: 'about-terms' },
      'DocPocket is free to use. Do not copy, modify, re-sell or re-publish this app, its name or its design without written permission from Deyta Loops.'),
    h('p', { class: 'about-oss' },
      'Built with the open-source libraries PDF.js, pdf-lib, SheetJS, JSZip and docx-preview, each used under its own licence.'),
  );
}

async function showAbout(firstLaunch = false) {
  const acts = $('#modalActions');
  const shown = dialog(firstLaunch ? 'Welcome to DocPocket' : 'About DocPocket', aboutBody(), [
    { label: firstLaunch ? 'I understand, continue' : 'Close', value: true, cls: 'primary' },
  ]);
  acts.classList.add('about-actions');
  const ok = await shown;
  acts.classList.remove('about-actions');
  return ok;
}

function showAboutOnFirstLaunch() {
  let seen = false;
  try { seen = localStorage.getItem(ABOUT_SEEN_KEY) === '1'; } catch { /* storage off: show it */ }
  if (seen) return;
  // Only the button marks it as seen; closing it another way shows it again next launch.
  showAbout(true).then((ok) => { if (ok) try { localStorage.setItem(ABOUT_SEEN_KEY, '1'); } catch { /* ignore */ } });
}

// ---------------- wire up UI ----------------
$('#btnAbout').addEventListener('click', () => showAbout(false));
$('#btnOpen').addEventListener('click', () => {
  if (Native) Native.pickFile(); else $('#filePicker').click();
});
$('#filePicker').addEventListener('change', async (e) => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f) return;
  openBytes({ bytes: new Uint8Array(await f.arrayBuffer()), name: f.name, size: f.size });
});
$$('[data-new]').forEach((b) => b.addEventListener('click', () => newDoc(b.dataset.new)));
$('#btnClearRecent').addEventListener('click', async () => {
  if (await dialog('Clear recent list?', 'Files stay on your phone; only this list is cleared.', [{ label: 'Cancel', value: false }, { label: 'Clear', value: true, cls: 'primary' }])) setRecent([]);
});
$('#btnBack').addEventListener('click', goHome);
$('#btnEdit').addEventListener('click', () => setEditing(!state.editing));
$('#btnSave').addEventListener('click', () => doSave('overwrite'));
$('#btnMenu').addEventListener('click', (e) => { e.stopPropagation(); $('#menu').hidden = !$('#menu').hidden; });
document.addEventListener('click', (e) => { if (!$('#menu').hidden && !e.target.closest('#menu')) $('#menu').hidden = true; });
$('#menu').addEventListener('click', (e) => {
  const act = e.target.dataset.act; if (!act) return;
  $('#menu').hidden = true;
  if (act === 'saveas') doSave('saveas');
  else if (act === 'share') doShare();
  else if (act === 'find') openFind();
  else if (act === 'info') showInfo();
});
$('#zoomCtl').addEventListener('click', (e) => { const z = e.target.dataset.z; if (z && viewerApi._zoom) viewerApi._zoom(z); });
window.addEventListener('beforeunload', (e) => { if (state.dirty) { e.preventDefault(); e.returnValue = ''; } });

renderRecent();
showAboutOnFirstLaunch();
if (Native) Native.ready();
// Test hook for the desktop browser: ?open=path loads a file served next to the app.
const q = new URLSearchParams(location.search).get('open');
if (q) fetch(q).then((r) => r.arrayBuffer()).then((ab) => openBytes({ bytes: new Uint8Array(ab), name: q.split('/').pop() }));
window.DocPocket = { state }; // debug/testing handle
