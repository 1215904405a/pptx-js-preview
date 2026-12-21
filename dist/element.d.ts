import { PptxPreview } from './PptxPreview';
export declare class PptxPreviewElement extends HTMLElement {
    private preview;
    static get observedAttributes(): string[];
    connectedCallback(): void;
    disconnectedCallback(): void;
    attributeChangedCallback(name: string, oldValue: string | null, newValue: string | null): void;
    get viewer(): PptxPreview | null;
}
export declare function registerPptxPreviewElement(tagName?: string): void;
