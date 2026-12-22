import { expect, it, vi } from 'vitest'
import worker from '../public/sw.js?raw'
import { precacheUrls } from './pwa'

const files = [
  'index.html', 'privacy.html', 'manifest.webmanifest', 'favicon.svg',
  'icon-192.png', 'icon-512.png', 'ocr/worker.min.js', 'ocr/vie.traineddata.gz',
  'assets/pdf.worker-a.mjs', 'assets/ocrPdf-b.js', 'assets/index-c.css',
]

it('giữ cả chunk động và worker, bỏ qua core OCR và chính sw.js', () => {
  const urls = precacheUrls([...files, 'ocr/tesseract-core-lstm.wasm.js', 'sw.js'])
  expect(urls.sort()).toEqual(files.map(file => '/' + file).sort())
})

it('báo lỗi khi thiếu dữ liệu OCR', () => {
  expect(() => precacheUrls(files.filter(file => !file.endsWith('.gz')))).toThrow('vie.traineddata.gz')
})

it('trả script có Origin từ cache khi mất mạng và bỏ qua yêu cầu khác origin', async () => {
  const origin = 'https://docsheet.test'
  const saved = new Request(origin + '/assets/app.js')
  const script = new Response('export default 1', { headers: { Vary: 'Origin' } })
  const cache = {
    async match(request: Request, options?: CacheQueryOptions) {
      if (request.url !== saved.url) return
      const vary = script.headers.get('Vary')
      if (!options?.ignoreVary && vary && request.headers.get(vary) !== saved.headers.get(vary)) return
      return script
    },
  }
  const fetch = vi.fn().mockRejectedValue(new Error('Mất mạng'))
  const respondWith = vi.fn()
  type Handler = (event: { request: Request, respondWith: typeof respondWith }) => void
  let onFetch!: Handler
  const self = {
    location: { origin },
    addEventListener(type: string, handler: Handler) {
      if (type === 'fetch') onFetch = handler
    },
  }
  const run = new Function('self', 'caches', 'fetch', worker)
  run(self, { open: async () => cache }, fetch)

  onFetch({ request: new Request('https://other.test/assets/app.js'), respondWith })
  expect(respondWith).not.toHaveBeenCalled()
  onFetch({ request: new Request(saved.url, { headers: { Origin: origin } }), respondWith })
  await expect(respondWith.mock.calls[0][0]).resolves.toBe(script)
  expect(fetch).not.toHaveBeenCalled()
})
