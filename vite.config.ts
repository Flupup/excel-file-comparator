import { defineConfig } from 'vite'
import { copyFileSync } from 'node:fs'
export default defineConfig({
  base: './',
  build: { license: { fileName: 'inventory.json' }, sourcemap: false, modulePreload: false },
  plugins: [
    {
      name: 'distribution',
      apply: 'build',
      transformIndexHtml(html) {
        return html.replace(
          '<head>',
          `<head><meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'self'; style-src 'self'; worker-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'">`,
        )
      },
      closeBundle() {
        for (const file of ['LICENSE', 'THIRD_PARTY_NOTICES.md']) copyFileSync(file, 'dist/' + file)
      },
    },
  ],
})
