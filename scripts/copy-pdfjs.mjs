import { copyFileSync, mkdirSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const dest = resolve(root, 'public/vendor/pdfjs');

mkdirSync(dest, { recursive: true });
copyFileSync(
  resolve(root, 'node_modules/pdfjs-dist/build/pdf.min.mjs'),
  resolve(dest, 'pdf.min.mjs'),
);
copyFileSync(
  resolve(root, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs'),
  resolve(dest, 'pdf.worker.min.mjs'),
);

console.log('Copied pdfjs assets to public/vendor/pdfjs');
