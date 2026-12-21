import type { PptxPreviewLocale } from './types';

const messages = {
  zh: {
    open: '打开文件',
    prev: '上一页',
    next: '下一页',
    zoomOut: '缩小',
    zoomIn: '放大',
    fit: '适应窗口',
    fullscreen: '全屏',
    search: '搜索文本',
    searchPlaceholder: '搜索幻灯片文本',
    emptyTitle: '预览 PPTX',
    emptyHint: '拖入文件，或点击打开本地 .pptx',
    loading: '正在解析并渲染…',
    errorTitle: '无法预览该文件',
    slides: '页',
    of: '/',
    noResults: '没有匹配结果',
    drop: '释放以打开 PPTX',
  },
  en: {
    open: 'Open file',
    prev: 'Previous',
    next: 'Next',
    zoomOut: 'Zoom out',
    zoomIn: 'Zoom in',
    fit: 'Fit',
    fullscreen: 'Fullscreen',
    search: 'Search text',
    searchPlaceholder: 'Search slide text',
    emptyTitle: 'Preview PPTX',
    emptyHint: 'Drop a file here, or open a local .pptx',
    loading: 'Parsing and rendering…',
    errorTitle: 'Unable to preview this file',
    slides: 'slides',
    of: '/',
    noResults: 'No matches',
    drop: 'Drop to open PPTX',
  },
} as const;

export type MessageKey = keyof (typeof messages)['zh'];

export function t(locale: PptxPreviewLocale, key: MessageKey): string {
  return messages[locale][key];
}
