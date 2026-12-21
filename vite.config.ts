import { defineConfig } from 'vite';
import dts from 'vite-plugin-dts';

export default defineConfig(({ command }) => {
  if (command === 'serve') {
    return {
      root: '.',
      publicDir: 'public',
      server: {
        port: 5173,
        open: false,
      },
    };
  }

  return {
    publicDir: false,
    plugins: [
      dts({
        tsconfigPath: './tsconfig.json',
        include: ['src'],
        insertTypesEntry: true,
      }),
    ],
    build: {
      lib: {
        entry: 'src/index.ts',
        name: 'PptxJS',
        formats: ['es'],
        fileName: () => 'pptx-js.js',
      },
      sourcemap: false,
      cssCodeSplit: false,
      rollupOptions: {
        output: {
          assetFileNames: 'pptx-js.[ext]',
          exports: 'named',
        },
      },
    },
  };
});
