import type { PptxInput } from './types';

export interface ResolvedPptxInput {
  data: ArrayBuffer;
  fileName?: string;
}

function fileNameFromUrl(url: string): string | undefined {
  try {
    const pathname = new URL(url, globalThis.location?.href ?? 'http://localhost').pathname;
    const name = pathname.split('/').filter(Boolean).pop();
    return name ? decodeURIComponent(name) : undefined;
  } catch {
    return undefined;
  }
}

export async function resolvePptxInput(input: PptxInput): Promise<ResolvedPptxInput> {
  if (typeof input === 'string') {
    const response = await fetch(input);
    if (!response.ok) {
      throw new Error(`Failed to fetch PPTX: ${response.status} ${response.statusText}`);
    }
    return {
      data: await response.arrayBuffer(),
      fileName: fileNameFromUrl(input),
    };
  }

  if (input instanceof Blob) {
    const fileName = input instanceof File ? input.name : undefined;
    return {
      data: await input.arrayBuffer(),
      fileName,
    };
  }

  if (input instanceof Uint8Array) {
    const copy = new Uint8Array(input.byteLength);
    copy.set(input);
    return { data: copy.buffer };
  }

  if (input instanceof ArrayBuffer) {
    return { data: input };
  }

  throw new Error('Unsupported PPTX input. Use File, Blob, ArrayBuffer, Uint8Array, or a URL.');
}

export function isPptxFile(file: File): boolean {
  const name = file.name.toLowerCase();
  return (
    name.endsWith('.pptx') ||
    file.type === 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  );
}
