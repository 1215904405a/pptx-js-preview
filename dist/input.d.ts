import { PptxInput } from './types';
export interface ResolvedPptxInput {
    data: ArrayBuffer;
    fileName?: string;
}
export declare function resolvePptxInput(input: PptxInput): Promise<ResolvedPptxInput>;
export declare function isPptxFile(file: File): boolean;
