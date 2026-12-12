import { h } from '../util.js';

const WHY = {
  doc: ['Old Word format (.doc)', 'This is the old 1997–2003 Word format. Please save it as .docx (Word, Google Docs or WPS can do this) and open it again.'],
  ppt: ['Old PowerPoint format (.ppt)', 'This is the old 1997–2003 PowerPoint format. Please save it as .pptx and open it again.'],
  encrypted: ['Password-protected Office file', 'This Office file is encrypted with a password. Remove the password in Word/Excel/PowerPoint first.'],
  odt: ['OpenDocument text (.odt)', 'OpenDocument text files are not supported yet. Save it as .docx to open here.'],
  odp: ['OpenDocument presentation (.odp)', 'Save it as .pptx to open here.'],
  zip: ['Unknown zip-based file', 'This file is not a Word, Excel or PowerPoint document.'],
  unknown: ['Unsupported file type', 'DocPocket opens PDF, Word (.docx), Excel (.xlsx/.xls/.csv), PowerPoint (.pptx), text and image files.'],
};
export default class Unsupported {
  constructor({ host, doc }) { this.host = host; this.doc = doc; this.canEdit = false; }
  async open() {
    const [t, d] = WHY[this.doc.det.why] || WHY.unknown;
    this.host.append(h('div', { class: 'msg-box' }, h('div', { class: 'big-ico' }, '📄'), h('h3', {}, t), h('p', {}, d)));
  }
}
