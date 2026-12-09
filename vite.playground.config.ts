import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

export default defineConfig({
  root: 'playground',
  base: './', // relative assets: works at / (dev) and /office-engine/ (GitHub Pages)
  plugins: [react()],
  server: { port: 5173 },
  build: { outDir: '../dist-playground', emptyOutDir: true, target: 'chrome77' },
  // a classic worker: `dev` itself needs a current browser (Vite's client is ES2020), but what is
  // built here opens in Chrome 77.
  worker: { format: 'iife' },
})
