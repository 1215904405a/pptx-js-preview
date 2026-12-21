import cssText from './styles.css?inline';
import { registerPptxPreviewElement } from './element';

function injectStyles(): void {
  if (typeof document === 'undefined') return;
  if (document.querySelector('style[data-pptx-js]')) return;
  const style = document.createElement('style');
  style.dataset.pptxJs = 'true';
  style.textContent = cssText;
  document.head.append(style);
}

injectStyles();
registerPptxPreviewElement();

export { PptxPreview, previewPptx } from './PptxPreview';
export { parsePptx } from './parse';
export type { ParsePptxOptions, PresentationData } from './parse';
export { PptxPreviewElement, registerPptxPreviewElement } from './element';
export { resolvePptxInput, isPptxFile } from './input';
export type {
  FontFaceConfig,
  PdfjsConfig,
  PptxInput,
  PptxPreviewEventMap,
  PptxPreviewEventName,
  PptxPreviewInfo,
  PptxPreviewLocale,
  PptxPreviewMode,
  PptxPreviewOptions,
  TextSearchResult,
  ZipParseLimits,
} from './types';

export {
  parseZip,
  parseZipLazyMedia,
  buildPresentation,
  RECOMMENDED_ZIP_LIMITS,
} from '@aiden0z/pptx-renderer';
