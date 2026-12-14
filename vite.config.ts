import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'
import { fileURLToPath } from 'node:url'

// mdb-reader decrypts protected databases with Node crypto polyfills that do not
// run in the browser; Tangle does not open those, so they are replaced by a stub.
const mdbCryptoStub = fileURLToPath(new URL('./src/lib/mdbCryptoStub.ts', import.meta.url))

export default defineConfig({
  base: process.env.VITE_PAGES ? '/tangle/' : '/',
  plugins: [react(), tailwindcss()],
  resolve: {
    alias: {
      'create-hash': mdbCryptoStub,
      'browserify-aes/browser.js': mdbCryptoStub,
    },
  },
  clearScreen: false,
  server: {
    strictPort: true,
  },
})
