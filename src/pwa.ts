const required = [
  'index.html', 'privacy.html', 'manifest.webmanifest', 'favicon.svg',
  'icon-192.png', 'icon-512.png', 'ocr/worker.min.js', 'ocr/vie.traineddata.gz',
]

export function precacheUrls(files: string[]): string[] {
  for (const file of required) {
    if (!files.includes(file)) throw new Error(`Thiếu tệp ngoại tuyến: ${file}`)
  }
  const assets = files.filter(file => file.startsWith('assets/')).sort()
  return [...required, ...assets].map(file => '/' + file)
}
