import { PptxPreview } from '../src/index';

const pdfjs = {
  moduleUrl: new URL('/vendor/pdfjs/pdf.min.mjs', window.location.origin).toString(),
  workerUrl: new URL('/vendor/pdfjs/pdf.worker.min.mjs', window.location.origin).toString(),
};

const preview = new PptxPreview('#viewer', {
  locale: 'zh',
  mode: 'slide',
  pdfjs,
});

const sampleButton = document.querySelector('#load-sample');
const fileInput = document.querySelector('#file-input');

sampleButton?.addEventListener('click', () => {
  void preview.load('/samples/demo.pptx');
});

fileInput?.addEventListener('change', () => {
  const input = fileInput as HTMLInputElement;
  const file = input.files?.[0];
  input.value = '';
  if (file) void preview.load(file);
});

void preview.load('/samples/demo.pptx').catch(() => {
  // Keep the empty state if the sample file is missing.
});
