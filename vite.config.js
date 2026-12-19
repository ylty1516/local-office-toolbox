import { defineConfig } from 'vite';

export default defineConfig({
  base: './',
  define: {
    'import.meta.env.VITE_PRO_EDITION': JSON.stringify('false'),
  },
  build: {
    outDir: 'dist/web-demo',
    emptyOutDir: true,
    assetsInlineLimit: 8192,
    chunkSizeWarningLimit: 4000,
    rollupOptions: {
      output: {
        manualChunks: {
          'pdf-vendor': ['pdf-lib', 'pdfjs-dist'],
          'excel-vendor': ['exceljs', 'xlsx', 'jszip'],
        },
      },
    },
  },
});
