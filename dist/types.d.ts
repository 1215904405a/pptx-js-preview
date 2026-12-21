import { FontFaceConfig, PdfjsConfig, TextSearchResult, ZipParseLimits } from '@aiden0z/pptx-renderer';
export type { FontFaceConfig, PdfjsConfig, TextSearchResult, ZipParseLimits };
export type PptxInput = ArrayBuffer | Uint8Array | Blob | File | string;
export type PptxPreviewMode = 'slide' | 'list';
export type PptxPreviewLocale = 'zh' | 'en';
export interface PptxPreviewOptions {
    /** Preview layout. `slide` shows one page with thumbnails; `list` stacks all slides. */
    mode?: PptxPreviewMode;
    locale?: PptxPreviewLocale;
    showToolbar?: boolean;
    showThumbnails?: boolean;
    showStatusBar?: boolean;
    /** Initial zoom percentage, 10–400. */
    zoomPercent?: number;
    /** Allow remote images/media referenced by the PPTX. Default `block` for untrusted files. */
    externalMedia?: 'allow' | 'block';
    zipLimits?: ZipParseLimits | false;
    lazySlides?: boolean;
    lazyMedia?: boolean;
    pdfjs?: PdfjsConfig;
    fontFaces?: readonly FontFaceConfig[];
    className?: string;
    onLoad?: (info: PptxPreviewInfo) => void;
    onError?: (error: Error) => void;
    onSlideChange?: (index: number) => void;
}
export interface PptxPreviewInfo {
    slideCount: number;
    slideWidth: number;
    slideHeight: number;
    fileName?: string;
}
export interface PptxPreviewEventMap {
    load: CustomEvent<PptxPreviewInfo>;
    error: CustomEvent<{
        error: Error;
    }>;
    slidechange: CustomEvent<{
        index: number;
    }>;
    destroy: Event;
}
export type PptxPreviewEventName = keyof PptxPreviewEventMap;
