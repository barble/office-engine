import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { thirdPartyLicenses } from './scripts/third-party-licenses.ts'

// Library build: ESM, React external, worker inlined (no extra asset to host).
// `chrome77`: optional chaining, nullish coalescing and the logical assignments are lowered, and the
// inlined worker is a classic one (a module worker needs Chrome 80). What no target can lower — the
// missing `DecompressionStream` — the ZIP reader and writer cover in JavaScript (`core/zip.ts`).
export default defineConfig({
  plugins: [react(), thirdPartyLicenses()],
  build: {
    outDir: 'dist',
    emptyOutDir: false,
    sourcemap: true,
    target: 'chrome77',
    lib: {
      entry: { index: 'src/index.ts', core: 'src/core/index.ts', embed: 'src/embed.ts', collab: 'src/collab/index.ts', 'locales/de': 'src/locales/de.ts', 'locales/zh-cn': 'src/locales/zh-cn.ts' },
      formats: ['es'],
    },
    rollupOptions: {
      external: ['react', 'react-dom', 'react-dom/client', 'react/jsx-runtime'],
    },
  },
  worker: { format: 'iife', plugins: () => [thirdPartyLicenses()] },
})
