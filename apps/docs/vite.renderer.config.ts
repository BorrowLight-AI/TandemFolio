/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { fileURLToPath } from 'node:url'
import { ribbonStrings } from './src/renderer/i18n/strings-ribbon'

const ribbonFile = fileURLToPath(new URL('./src/renderer/i18n/strings-ribbon.ts', import.meta.url))

// Renderer-only browser dev server and self-contained plugin build.
export default defineConfig({
  root: 'src/renderer',
  plugins: [
    react(),
    {
      name: 'pack-ribbon-translations',
      apply: 'build',
      transform(_code, id) {
        if (id !== ribbonFile) return
        // All languages have the same typed keys. Store those names once in the standalone resource.
        const keys = Object.keys(ribbonStrings.zh) as Array<keyof typeof ribbonStrings.zh>
        const rows = Object.entries(ribbonStrings).map(([language, strings]) =>
          [language, keys.map(key => strings[key])])
        return `const keys=${JSON.stringify(keys)};export const ribbonStrings=Object.fromEntries(${JSON.stringify(rows)}.map(([language,values])=>[language,Object.fromEntries(keys.map((key,i)=>[key,values[i]]))]));`
      },
    },
    {
      name: 'shared-zip-tiff-inflater',
      enforce: 'pre',
      resolveId(source, importer) {
        // Use JSZip's modules so its ZIP reader and UTIF share one inflater.
        if (source === 'jszip') return this.resolve('jszip/lib/index.js', importer)
        if (source === 'pako' && importer?.endsWith('/utif2/UTIF.js')) {
          return this.resolve('pako/lib/inflate.js', importer)
        }
      },
    },
  ],
  base: './',
  build: {
    outDir: fileURLToPath(new URL('./dist/renderer', import.meta.url)),
    emptyOutDir: true,
    assetsInlineLimit: Number.MAX_SAFE_INTEGER,
    rollupOptions: {
      output: { inlineDynamicImports: true },
    },
  },
  server: {
    port: Number(process.env.DOCS_DEV_PORT) || 5173,
    strictPort: true,
  },
})
