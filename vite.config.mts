import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

const root = import.meta.dirname

/**
 * One build for the extension: `app.html` becomes the full-page UI, `background.js` the MV3
 * service worker, `content.js` the mailto: link interceptor and `offscreen.html` the audio-only page
 * that plays the new-mail chime. Files in `public/` (the manifest) are copied to the root of `dist/`.
 */
export default defineConfig({
  base: './',
  publicDir: resolve(root, 'public'),
  resolve: {
    alias: {
      '@shared': resolve(root, 'src/shared'),
      '@': resolve(root, 'src/renderer/src')
    }
  },
  plugins: [react()],
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    target: 'chrome120',
    rollupOptions: {
      input: {
        app: resolve(root, 'app.html'),
        offscreen: resolve(root, 'offscreen.html'),
        background: resolve(root, 'src/background/index.ts'),
        content: resolve(root, 'src/content/mailto.ts')
      },
      output: {
        // The manifest points at fixed background.js and content.js names; everything else is hashed.
        entryFileNames: (chunk) =>
          chunk.name === 'background' || chunk.name === 'content'
            ? `${chunk.name}.js`
            : 'assets/[name]-[hash].js',
        chunkFileNames: 'assets/[name]-[hash].js',
        assetFileNames: 'assets/[name]-[hash][extname]'
      }
    }
  }
})
