import {
  buildPresentation,
  parseZip,
  RECOMMENDED_ZIP_LIMITS,
  type PresentationData,
  type ZipParseLimits,
} from '@aiden0z/pptx-renderer';
import { resolvePptxInput } from './input';
import type { PptxInput } from './types';

export interface ParsePptxOptions {
  zipLimits?: ZipParseLimits | false;
  lazySlides?: boolean;
}

/** Parse a PPTX into the structured presentation model used by the previewer. */
export async function parsePptx(
  input: PptxInput,
  options: ParsePptxOptions = {},
): Promise<PresentationData> {
  const { data } = await resolvePptxInput(input);
  const limits = options.zipLimits === false ? undefined : (options.zipLimits ?? RECOMMENDED_ZIP_LIMITS);
  const files = await parseZip(data, limits);
  return buildPresentation(files, { lazySlides: options.lazySlides ?? false });
}

export type { PresentationData };
