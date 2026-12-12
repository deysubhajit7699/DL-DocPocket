// Image viewer with pinch zoom
import { h, enablePinch, keepFocus } from '../util.js';

export default class ImageViewer {
  constructor({ host, doc, app }) { this.host = host; this.doc = doc; this.app = app; this.canEdit = false; this.z = 1; }
  async open() {
    const ext = (this.doc.name.split('.').pop() || '').toLowerCase();
    this.mime = { png: 'image/png', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp' }[ext] || 'image/jpeg';
    this.url = URL.createObjectURL(new Blob([this.doc.bytes], { type: this.mime }));
    this.img = h('img', { src: this.url, alt: this.doc.name });
    this.wrap = h('div', { class: 'img-wrap' }, this.img);
    this.host.append(this.wrap);
    await this.img.decode().catch(() => {});
    this.dims = `${this.img.naturalWidth} × ${this.img.naturalHeight}`;
    const apply = (z) => { this.z = z; this.img.style.maxWidth = z === 1 ? '100%' : 'none'; this.img.style.width = z === 1 ? '' : (this.host.clientWidth - 20) * z + 'px'; };
    enablePinch(this.host, () => this.z, (z, phase, s) => { apply(z); keepFocus(this.host, s, z); }, 1, 8);
    this.app.zoomControls((a) => apply(a === 'fit' ? 1 : Math.max(1, Math.min(8, this.z * (a === '+' ? 1.25 : 0.8)))));
  }
  info() { return [['Dimensions', this.dims]]; }
  destroy() { URL.revokeObjectURL(this.url); }
}
