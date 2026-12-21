import { PresentationData, ZipParseLimits } from '@aiden0z/pptx-renderer';
import { PptxInput } from './types';
export interface ParsePptxOptions {
    zipLimits?: ZipParseLimits | false;
    lazySlides?: boolean;
}
/** Parse a PPTX into the structured presentation model used by the previewer. */
export declare function parsePptx(input: PptxInput, options?: ParsePptxOptions): Promise<PresentationData>;
export type { PresentationData };
