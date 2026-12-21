import {
  PptxViewer,
  RECOMMENDED_ZIP_LIMITS,
  type SlideHandle,
  type TextSearchResult,
} from '@aiden0z/pptx-renderer';
import { t } from './i18n';
import { isPptxFile, resolvePptxInput } from './input';
import type {
  PptxInput,
  PptxPreviewEventMap,
  PptxPreviewEventName,
  PptxPreviewInfo,
  PptxPreviewLocale,
  PptxPreviewOptions,
} from './types';

const ZOOM_STEPS = [50, 75, 100, 125, 150, 200, 300];

function resolveContainer(target: string | HTMLElement): HTMLElement {
  if (typeof target === 'string') {
    const el = document.querySelector(target);
    if (!(el instanceof HTMLElement)) {
      throw new Error(`PPTX preview container not found: ${target}`);
    }
    return el;
  }
  return target;
}

function toError(error: unknown): Error {
  return error instanceof Error ? error : new Error(String(error));
}

export class PptxPreview {
  readonly root: HTMLElement;
  readonly container: HTMLElement;

  private readonly options: Required<
    Pick<
      PptxPreviewOptions,
      | 'mode'
      | 'locale'
      | 'showToolbar'
      | 'showThumbnails'
      | 'showStatusBar'
      | 'zoomPercent'
      | 'externalMedia'
      | 'lazySlides'
      | 'lazyMedia'
    >
  > &
    PptxPreviewOptions;

  private viewer: PptxViewer | null = null;
  private fileName = '';
  private currentIndex = 0;
  private searchHits: TextSearchResult[] = [];
  private searchCursor = -1;
  private thumbHandles: Array<SlideHandle | null> = [];
  private thumbObserver: IntersectionObserver | null = null;
  private abort: AbortController | null = null;
  private dragDepth = 0;

  private readonly els: {
    toolbar: HTMLElement;
    fileLabel: HTMLElement;
    thumbs: HTMLElement;
    viewport: HTMLElement;
    status: HTMLElement;
    page: HTMLElement;
    zoom: HTMLElement;
    search: HTMLInputElement;
    fileInput: HTMLInputElement;
    prevBtn: HTMLButtonElement;
    nextBtn: HTMLButtonElement;
    emptyOpenBtn: HTMLButtonElement;
    errorText: HTMLElement;
    statusLeft: HTMLElement;
    statusRight: HTMLElement;
  };

  constructor(target: string | HTMLElement, options: PptxPreviewOptions = {}) {
    this.container = resolveContainer(target);
    this.options = {
      mode: options.mode ?? 'slide',
      locale: options.locale ?? 'zh',
      showToolbar: options.showToolbar ?? true,
      showThumbnails: options.showThumbnails ?? true,
      showStatusBar: options.showStatusBar ?? true,
      zoomPercent: options.zoomPercent ?? 100,
      externalMedia: options.externalMedia ?? 'block',
      lazySlides: options.lazySlides ?? true,
      lazyMedia: options.lazyMedia ?? true,
      ...options,
    };

    this.root = document.createElement('div');
    this.root.className = ['pptx-js', options.className].filter(Boolean).join(' ');
    this.root.tabIndex = 0;
    this.root.dataset.state = 'empty';
    this.root.dataset.dropLabel = t(this.locale, 'drop');
    this.applyChromeFlags();

    this.root.innerHTML = this.renderShell();
    this.els = {
      toolbar: this.mustQuery('.pptx-js__toolbar'),
      fileLabel: this.mustQuery('.pptx-js__file'),
      thumbs: this.mustQuery('.pptx-js__thumbs'),
      viewport: this.mustQuery('.pptx-js__canvas'),
      status: this.mustQuery('.pptx-js__status'),
      page: this.mustQuery('.pptx-js__page'),
      zoom: this.mustQuery('.pptx-js__zoom'),
      search: this.mustQuery('.pptx-js__search') as HTMLInputElement,
      fileInput: this.mustQuery('.pptx-js__file-input') as HTMLInputElement,
      prevBtn: this.mustQuery('[data-action="prev"]') as HTMLButtonElement,
      nextBtn: this.mustQuery('[data-action="next"]') as HTMLButtonElement,
      emptyOpenBtn: this.mustQuery('[data-action="open-empty"]') as HTMLButtonElement,
      errorText: this.mustQuery('.pptx-js__error'),
      statusLeft: this.mustQuery('[data-status="left"]'),
      statusRight: this.mustQuery('[data-status="right"]'),
    };

    this.container.replaceChildren(this.root);
    this.bindUi();
    this.syncChrome();
  }

  get locale(): PptxPreviewLocale {
    return this.options.locale;
  }

  get slideCount(): number {
    return this.viewer?.slideCount ?? 0;
  }

  get slideIndex(): number {
    return this.currentIndex;
  }

  get zoomPercent(): number {
    return this.viewer?.zoomPercent ?? this.options.zoomPercent;
  }

  get info(): PptxPreviewInfo | null {
    if (!this.viewer) return null;
    return {
      slideCount: this.viewer.slideCount,
      slideWidth: this.viewer.slideWidth,
      slideHeight: this.viewer.slideHeight,
      fileName: this.fileName || undefined,
    };
  }

  async load(input: PptxInput): Promise<PptxPreviewInfo> {
    this.abort?.abort();
    this.abort = new AbortController();
    const signal = this.abort.signal;

    this.setState('loading');
    this.clearSearch();

    try {
      const resolved = await resolvePptxInput(input);
      if (signal.aborted) {
        throw new DOMException('PPTX load aborted', 'AbortError');
      }

      this.fileName = resolved.fileName ?? this.fileName;
      this.destroyViewer();
      this.els.viewport.replaceChildren();

      const zipLimits =
        this.options.zipLimits === false
          ? undefined
          : (this.options.zipLimits ?? RECOMMENDED_ZIP_LIMITS);

      this.viewer = new PptxViewer(this.els.viewport, {
        fitMode: 'contain',
        zoomPercent: this.options.zoomPercent,
        zipLimits,
        externalMedia: this.options.externalMedia,
        lazyMedia: this.options.lazyMedia,
        lazySlides: this.options.lazySlides,
        pdfjs: this.options.pdfjs,
        fontFaces: this.options.fontFaces,
        scrollContainer: this.mustQuery('.pptx-js__viewport'),
        onSlideChange: (index) => {
          this.currentIndex = index;
          this.syncChrome();
          this.highlightThumb(index);
          this.emit('slidechange', { index });
          this.options.onSlideChange?.(index);
        },
      });

      await this.viewer.open(resolved.data, {
        renderMode: this.options.mode,
        lazyMedia: this.options.lazyMedia,
        lazySlides: this.options.lazySlides,
        listOptions: { windowed: true, initialSlides: 4, batchSize: 4 },
        signal,
      });

      this.currentIndex = this.viewer.currentSlideIndex;
      this.renderThumbnails();
      this.setState('ready');
      this.syncChrome();

      const info = this.info!;
      this.emit('load', info);
      this.options.onLoad?.(info);
      return info;
    } catch (error) {
      if (signal.aborted) {
        throw toError(error);
      }
      const err = toError(error);
      this.els.errorText.textContent = err.message;
      this.setState('error');
      this.emit('error', { error: err });
      this.options.onError?.(err);
      throw err;
    }
  }

  async goTo(index: number): Promise<void> {
    if (!this.viewer) return;
    const next = Math.max(0, Math.min(index, this.viewer.slideCount - 1));
    await this.viewer.goToSlide(next);
    this.currentIndex = this.viewer.currentSlideIndex;
    this.syncChrome();
    this.highlightThumb(this.currentIndex);
  }

  async next(): Promise<void> {
    await this.goTo(this.currentIndex + 1);
  }

  async prev(): Promise<void> {
    await this.goTo(this.currentIndex - 1);
  }

  async setZoom(percent: number): Promise<void> {
    if (!this.viewer) return;
    await this.viewer.setZoom(percent);
    this.syncChrome();
  }

  async zoomIn(): Promise<void> {
    const current = this.zoomPercent;
    const next = ZOOM_STEPS.find((step) => step > current) ?? Math.min(400, current + 25);
    await this.setZoom(next);
  }

  async zoomOut(): Promise<void> {
    const current = this.zoomPercent;
    const next = [...ZOOM_STEPS].reverse().find((step) => step < current) ?? Math.max(10, current - 25);
    await this.setZoom(next);
  }

  async fit(): Promise<void> {
    if (!this.viewer) return;
    await this.viewer.setFitMode('contain');
    await this.viewer.setZoom(100);
    this.syncChrome();
  }

  search(query: string): TextSearchResult[] {
    if (!this.viewer || !query.trim()) {
      this.searchHits = [];
      this.searchCursor = -1;
      return [];
    }
    this.searchHits = this.viewer.searchText(query.trim());
    this.searchCursor = this.searchHits.length ? 0 : -1;
    return this.searchHits;
  }

  async highlightSearchHit(index = this.searchCursor): Promise<void> {
    if (!this.viewer || index < 0 || index >= this.searchHits.length) return;
    this.searchCursor = index;
    const hit = this.searchHits[index];
    await this.goTo(hit.slideIndex);
    await this.viewer.highlightSearchResult(hit);
    this.syncChrome();
  }

  async toggleFullscreen(): Promise<void> {
    if (document.fullscreenElement === this.root) {
      await document.exitFullscreen();
      return;
    }
    await this.root.requestFullscreen();
  }

  on<K extends PptxPreviewEventName>(
    type: K,
    listener: (event: PptxPreviewEventMap[K]) => void,
  ): this {
    this.root.addEventListener(type, listener as EventListener);
    return this;
  }

  off<K extends PptxPreviewEventName>(
    type: K,
    listener: (event: PptxPreviewEventMap[K]) => void,
  ): this {
    this.root.removeEventListener(type, listener as EventListener);
    return this;
  }

  destroy(): void {
    this.abort?.abort();
    this.destroyViewer();
    this.thumbObserver?.disconnect();
    this.root.remove();
    this.emit('destroy', undefined);
  }

  private renderShell(): string {
    const locale = this.locale;
    return `
      <div class="pptx-js__toolbar">
        <div class="pptx-js__brand">PPTX</div>
        <button class="pptx-js__btn pptx-js__btn--primary" data-action="open" type="button">${t(locale, 'open')}</button>
        <div class="pptx-js__file"></div>
        <div class="pptx-js__spacer"></div>
        <div class="pptx-js__group">
          <button class="pptx-js__btn" data-action="prev" type="button" title="${t(locale, 'prev')}">‹</button>
          <div class="pptx-js__page">0 ${t(locale, 'of')} 0</div>
          <button class="pptx-js__btn" data-action="next" type="button" title="${t(locale, 'next')}">›</button>
        </div>
        <div class="pptx-js__group">
          <button class="pptx-js__btn" data-action="zoom-out" type="button" title="${t(locale, 'zoomOut')}">−</button>
          <div class="pptx-js__zoom">100%</div>
          <button class="pptx-js__btn" data-action="zoom-in" type="button" title="${t(locale, 'zoomIn')}">+</button>
          <button class="pptx-js__btn" data-action="fit" type="button">${t(locale, 'fit')}</button>
        </div>
        <input class="pptx-js__search" type="search" placeholder="${t(locale, 'searchPlaceholder')}" />
        <button class="pptx-js__btn" data-action="fullscreen" type="button">${t(locale, 'fullscreen')}</button>
        <input class="pptx-js__file-input" type="file" accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation" />
      </div>
      <div class="pptx-js__body">
        <aside class="pptx-js__thumbs"></aside>
        <section class="pptx-js__stage">
          <div class="pptx-js__viewport">
            <div class="pptx-js__canvas"></div>
          </div>
          <div class="pptx-js__overlay pptx-js__overlay--empty">
            <div class="pptx-js__card">
              <h2>${t(locale, 'emptyTitle')}</h2>
              <p>${t(locale, 'emptyHint')}</p>
              <button class="pptx-js__btn pptx-js__btn--primary" data-action="open-empty" type="button">${t(locale, 'open')}</button>
            </div>
          </div>
          <div class="pptx-js__overlay pptx-js__overlay--loading">
            <div class="pptx-js__card">
              <h2>${t(locale, 'loading')}</h2>
            </div>
          </div>
          <div class="pptx-js__overlay pptx-js__overlay--error">
            <div class="pptx-js__card">
              <h2>${t(locale, 'errorTitle')}</h2>
              <p class="pptx-js__error"></p>
            </div>
          </div>
        </section>
      </div>
      <div class="pptx-js__status">
        <span data-status="left"></span>
        <span data-status="right"></span>
      </div>
    `;
  }

  private bindUi(): void {
    this.root.addEventListener('click', (event) => {
      const target = event.target;
      if (!(target instanceof HTMLElement)) return;
      const action = target.closest<HTMLElement>('[data-action]')?.dataset.action;
      if (!action) return;
      void this.handleAction(action);
    });

    this.els.fileInput.addEventListener('change', () => {
      const file = this.els.fileInput.files?.[0];
      this.els.fileInput.value = '';
      if (file) void this.load(file);
    });

    this.els.search.addEventListener('keydown', (event) => {
      if (event.key !== 'Enter') return;
      event.preventDefault();
      const hits = this.search(this.els.search.value);
      if (!hits.length) {
        this.els.statusRight.textContent = t(this.locale, 'noResults');
        return;
      }
      void this.highlightSearchHit(0);
    });

    this.root.addEventListener('keydown', (event) => {
      if (event.target instanceof HTMLInputElement) return;
      if (event.key === 'ArrowRight' || event.key === 'PageDown') {
        event.preventDefault();
        void this.next();
      } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
        event.preventDefault();
        void this.prev();
      } else if (event.key === '+' || event.key === '=') {
        event.preventDefault();
        void this.zoomIn();
      } else if (event.key === '-') {
        event.preventDefault();
        void this.zoomOut();
      } else if (event.key === '0') {
        event.preventDefault();
        void this.fit();
      }
    });

    this.root.addEventListener('dragenter', (event) => {
      event.preventDefault();
      this.dragDepth += 1;
      this.root.classList.add('is-drop-target');
    });
    this.root.addEventListener('dragover', (event) => {
      event.preventDefault();
    });
    this.root.addEventListener('dragleave', (event) => {
      event.preventDefault();
      this.dragDepth = Math.max(0, this.dragDepth - 1);
      if (this.dragDepth === 0) this.root.classList.remove('is-drop-target');
    });
    this.root.addEventListener('drop', (event) => {
      event.preventDefault();
      this.dragDepth = 0;
      this.root.classList.remove('is-drop-target');
      const file = event.dataTransfer?.files?.[0];
      if (file && isPptxFile(file)) void this.load(file);
    });
  }

  private async handleAction(action: string): Promise<void> {
    switch (action) {
      case 'open':
      case 'open-empty':
        this.els.fileInput.click();
        break;
      case 'prev':
        await this.prev();
        break;
      case 'next':
        await this.next();
        break;
      case 'zoom-in':
        await this.zoomIn();
        break;
      case 'zoom-out':
        await this.zoomOut();
        break;
      case 'fit':
        await this.fit();
        break;
      case 'fullscreen':
        await this.toggleFullscreen();
        break;
      default:
        break;
    }
  }

  private renderThumbnails(): void {
    this.disposeThumbnails();
    this.els.thumbs.replaceChildren();
    if (!this.viewer || this.options.mode !== 'slide' || !this.options.showThumbnails) {
      return;
    }

    const count = this.viewer.slideCount;
    this.thumbHandles = Array.from({ length: count }, () => null);

    for (let index = 0; index < count; index += 1) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'pptx-js__thumb';
      button.dataset.index = String(index);
      button.innerHTML = `
        <div class="pptx-js__thumb-frame"></div>
        <span class="pptx-js__thumb-index">${index + 1}</span>
      `;
      button.addEventListener('click', () => {
        void this.goTo(index);
      });
      this.els.thumbs.append(button);
    }

    this.thumbObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const button = entry.target as HTMLElement;
          const index = Number(button.dataset.index);
          if (entry.isIntersecting) {
            this.mountThumb(index, button);
          } else {
            this.unmountThumb(index, button);
          }
        }
      },
      { root: this.els.thumbs, rootMargin: '120px 0px' },
    );

    for (const child of this.els.thumbs.children) {
      this.thumbObserver.observe(child);
    }

    this.highlightThumb(this.currentIndex);
  }

  private mountThumb(index: number, button: HTMLElement): void {
    if (!this.viewer || this.thumbHandles[index]) return;
    const frame = button.querySelector('.pptx-js__thumb-frame');
    if (!(frame instanceof HTMLElement)) return;
    const handle = this.viewer.renderThumbnailToContainer(index, frame, { width: 148 });
    this.thumbHandles[index] = handle;
  }

  private unmountThumb(index: number, button: HTMLElement): void {
    const handle = this.thumbHandles[index];
    if (!handle) return;
    handle.dispose();
    this.thumbHandles[index] = null;
    const frame = button.querySelector('.pptx-js__thumb-frame');
    frame?.replaceChildren();
  }

  private highlightThumb(index: number): void {
    const items = this.els.thumbs.querySelectorAll('.pptx-js__thumb');
    items.forEach((item, itemIndex) => {
      item.classList.toggle('is-active', itemIndex === index);
    });
    const active = items[index];
    if (active instanceof HTMLElement) {
      active.scrollIntoView({ block: 'nearest' });
    }
  }

  private disposeThumbnails(): void {
    this.thumbObserver?.disconnect();
    this.thumbObserver = null;
    for (const handle of this.thumbHandles) {
      handle?.dispose();
    }
    this.thumbHandles = [];
  }

  private destroyViewer(): void {
    this.disposeThumbnails();
    this.viewer?.destroy();
    this.viewer = null;
    this.currentIndex = 0;
  }

  private clearSearch(): void {
    this.searchHits = [];
    this.searchCursor = -1;
    this.viewer?.clearSearchHighlights();
  }

  private applyChromeFlags(): void {
    this.root.classList.toggle('pptx-js--no-toolbar', !this.options.showToolbar);
    this.root.classList.toggle(
      'pptx-js--no-thumbs',
      !this.options.showThumbnails || this.options.mode === 'list',
    );
    this.root.classList.toggle('pptx-js--no-status', !this.options.showStatusBar);
    this.root.classList.toggle('pptx-js--list', this.options.mode === 'list');
  }

  private setState(state: 'empty' | 'loading' | 'ready' | 'error'): void {
    this.root.dataset.state = state;
  }

  private syncChrome(): void {
    const count = this.slideCount;
    const page = count ? this.currentIndex + 1 : 0;
    this.els.page.textContent = `${page} ${t(this.locale, 'of')} ${count}`;
    this.els.zoom.textContent = `${this.zoomPercent}%`;
    this.els.fileLabel.textContent = this.fileName;
    this.els.prevBtn.disabled = !count || this.currentIndex <= 0;
    this.els.nextBtn.disabled = !count || this.currentIndex >= count - 1;
    this.els.statusLeft.textContent = this.fileName || t(this.locale, 'emptyTitle');
    this.els.statusRight.textContent = count
      ? `${count} ${t(this.locale, 'slides')} · ${this.viewer?.slideWidth ?? 0}×${this.viewer?.slideHeight ?? 0}`
      : '';
  }

  private emit<K extends PptxPreviewEventName>(
    type: K,
    detail: PptxPreviewEventMap[K] extends CustomEvent<infer D> ? D : undefined,
  ): void {
    const event =
      detail === undefined ? new Event(type) : new CustomEvent(type, { detail });
    this.root.dispatchEvent(event);
  }

  private mustQuery(selector: string): HTMLElement {
    const el = this.root.querySelector(selector);
    if (!(el instanceof HTMLElement)) {
      throw new Error(`Missing preview UI node: ${selector}`);
    }
    return el;
  }
}

export function previewPptx(
  target: string | HTMLElement,
  input?: PptxInput,
  options?: PptxPreviewOptions,
): PptxPreview {
  const preview = new PptxPreview(target, options);
  if (input) {
    void preview.load(input);
  }
  return preview;
}
