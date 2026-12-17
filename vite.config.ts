import fs from 'node:fs'
import path from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, type Plugin } from 'vite'

const CONTENT_TYPES: Record<string, string> = {
  '.js': 'application/javascript; charset=utf-8',
  '.wasm': 'application/wasm',
  // Serve .gz as raw octet-stream without Content-Encoding: gzip so tesseract.js gunzips it itself.
  '.gz': 'application/octet-stream',
}

function collectOcrAssets(rootDir: string): Map<string, string> {
  const assets = new Map<string, string>()
  const nm = path.join(rootDir, 'node_modules')

  const workerFile = path.join(nm, 'tesseract.js', 'dist', 'worker.min.js')
  if (fs.existsSync(workerFile)) assets.set('worker.min.js', workerFile)

  const coreDir = path.join(nm, 'tesseract.js-core')
  if (fs.existsSync(coreDir)) {
    for (const name of fs.readdirSync(coreDir)) {
      if (name.startsWith('tesseract-core') && name.endsWith('-lstm.wasm.js')) {
        assets.set(name, path.join(coreDir, name))
      }
    }
  }

  const vieDir = path.join(nm, '@tesseract.js-data', 'vie')
  const bestInt = path.join(vieDir, '4.0.0_best_int', 'vie.traineddata.gz')
  const fallback = path.join(vieDir, '4.0.0', 'vie.traineddata.gz')
  if (fs.existsSync(bestInt)) assets.set('vie.traineddata.gz', bestInt)
  else if (fs.existsSync(fallback)) assets.set('vie.traineddata.gz', fallback)

  return assets
}

function ocrAssetsPlugin(): Plugin {
  let rootDir = process.cwd()
  let outDir = 'dist'
  let assets = new Map<string, string>()

  return {
    name: 'ocr-local-assets',
    configResolved(config) {
      rootDir = config.root
      outDir = config.build.outDir
      assets = collectOcrAssets(rootDir)
    },
    configureServer(server) {
      server.middlewares.use('/ocr/', (req, res, next) => {
        const clean = (req.url ?? '').split('?')[0].replace(/^\/+/, '')
        const file = assets.get(clean)
        if (!file) return next()
        const ext = path.extname(clean)
        res.setHeader('Content-Type', CONTENT_TYPES[ext] ?? 'application/octet-stream')
        res.setHeader('Cache-Control', 'public, max-age=86400')
        fs.createReadStream(file).pipe(res)
      })
    },
    closeBundle() {
      const targetDir = path.resolve(rootDir, outDir, 'ocr')
      fs.mkdirSync(targetDir, { recursive: true })
      for (const [name, src] of assets) {
        fs.copyFileSync(src, path.join(targetDir, name))
      }
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), ocrAssetsPlugin()],
})
