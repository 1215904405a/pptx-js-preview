import { PptxPreview } from './PptxPreview';
import type { PptxPreviewLocale, PptxPreviewMode, PptxPreviewOptions } from './types';

const ELEMENT_NAME = 'pptx-preview';

export class PptxPreviewElement extends HTMLElement {
  private preview: PptxPreview | null = null;

  static get observedAttributes(): string[] {
    return ['src'];
  }

  connectedCallback(): void {
    if (this.preview) return;
    this.style.display = this.style.display || 'block';
    if (!this.style.height) this.style.height = '100%';

    const options: PptxPreviewOptions = {
      mode: (this.getAttribute('mode') as PptxPreviewMode | null) ?? undefined,
      locale: (this.getAttribute('locale') as PptxPreviewLocale | null) ?? undefined,
      showToolbar: this.getAttribute('toolbar') !== 'false',
      showThumbnails: this.getAttribute('thumbs') !== 'false',
    };

    this.preview = new PptxPreview(this, options);
    const src = this.getAttribute('src');
    if (src) void this.preview.load(src);
  }

  disconnectedCallback(): void {
    this.preview?.destroy();
    this.preview = null;
  }

  attributeChangedCallback(name: string, oldValue: string | null, newValue: string | null): void {
    if (oldValue === newValue) return;
    if (name === 'src' && newValue && this.preview) {
      void this.preview.load(newValue);
    }
  }

  get viewer(): PptxPreview | null {
    return this.preview;
  }
}

export function registerPptxPreviewElement(tagName = ELEMENT_NAME): void {
  if (typeof customElements === 'undefined') return;
  if (!customElements.get(tagName)) {
    customElements.define(tagName, PptxPreviewElement);
  }
}
