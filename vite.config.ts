import { createHash } from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, type Plugin } from 'vite'
import { precacheUrls } from './src/pwa.ts'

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
    writeBundle() {
      const targetDir = path.resolve(rootDir, outDir, 'ocr')
      fs.mkdirSync(targetDir, { recursive: true })
      for (const [name, src] of assets) {
        fs.copyFileSync(src, path.join(targetDir, name))
      }
    },
  }
}

function serviceWorkerPlugin(): Plugin {
  let dist: string
  return {
    name: 'docsheet-service-worker',
    apply: 'build',
    configResolved(config) {
      dist = path.resolve(config.root, config.build.outDir)
    },
    closeBundle() {
      const files = fs.readdirSync(dist, { recursive: true, withFileTypes: true })
        .filter(entry => entry.isFile())
        .map(entry => path.relative(dist, path.join(entry.parentPath, entry.name)).split(path.sep).join('/'))
      const urls = precacheUrls(files)
      const target = path.join(dist, 'sw.js')
      const template = fs.readFileSync(target, 'utf8')
      const hash = createHash('sha256').update(template)
      // Changes to lazy OCR cores must also invalidate the runtime cache.
      for (const url of [...urls, ...files.filter(file => file.endsWith('.wasm.js')).sort()]) {
        hash.update(url).update(fs.readFileSync(path.join(dist, url)))
      }
      fs.writeFileSync(target, template
        .replace('__VERSION__', hash.digest('hex'))
        .replace("'__PRECACHE__'", JSON.stringify(urls)))
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), ocrAssetsPlugin(), serviceWorkerPlugin()],
})
