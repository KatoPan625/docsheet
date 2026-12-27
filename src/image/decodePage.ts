import { decodeImage } from './decodeImage'
import { evenLight, findPage, warpPage, type Quad } from './photo'
import { cleanPhoto } from './straighten'

const detected = new WeakMap<File, Quad | null>()

function pixels(bitmap: ImageBitmap, maxSide = Infinity) {
  const canvas = document.createElement('canvas')
  try {
    const k = Math.min(1, maxSide / Math.max(bitmap.width, bitmap.height))
    canvas.width = Math.round(bitmap.width * k)
    canvas.height = Math.round(bitmap.height * k)
    const ctx = canvas.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(bitmap, 0, 0, canvas.width, canvas.height)
    return ctx.getImageData(0, 0, canvas.width, canvas.height)
  } finally {
    canvas.width = canvas.height = 0
  }
}

function detect(file: File, bitmap: ImageBitmap, image: ImageData | null) {
  const quad = image && findPage(image.data, bitmap.width, bitmap.height)
  detected.set(file, quad)
  return quad
}

export async function detectCorners(file: File): Promise<Quad | null> {
  const cached = detected.get(file)
  if (cached !== undefined) return cached
  const bitmap = await decodeImage(file)
  try {
    return detect(file, bitmap, pixels(bitmap))
  } finally {
    bitmap.close()
  }
}

export async function decodePage(
  file: File,
  corners?: Quad | null,
  opts?: { ocr?: boolean; onCorners?: (quad: Quad | null) => void },
): Promise<ImageBitmap> {
  const bitmap = await decodeImage(file)
  let original = false
  try {
    const known = corners === undefined ? detected.get(file) : corners
    const image = known === null ? null : pixels(bitmap)
    const quad = known === undefined ? detect(file, bitmap, image) : known
    opts?.onCorners?.(quad)
    if (!quad) {
      // OCR reads at 3300 px at most, and a phone runs out of memory on more
      const raw = opts?.ocr ? pixels(bitmap, 3300) : null
      const clean = raw && cleanPhoto(raw.data, raw.width, raw.height)
      if (clean) return await createImageBitmap(new ImageData(clean.data, clean.width, clean.height))
      original = true
      return bitmap
    }
    if (!image) throw new Error('Không thể đọc ảnh để nắn trang')
    const page = warpPage(image.data, bitmap.width, bitmap.height, quad)
    const { width, height } = page
    const result = opts?.ocr ? evenLight(page.data, width, height) : page.data
    if (opts?.ocr) {
      // Subpixel edge errors can leave a dark rule across a whole table.
      const dx = Math.floor(width * 0.002)
      const dy = Math.floor(height * 0.002)
      result.fill(255, 0, dy * width * 4)
      result.fill(255, (height - dy) * width * 4)
      for (let y = dy; y <= height - dy; y++) {
        result.fill(255, Math.max(0, y * width - dx) * 4, (y * width + dx) * 4)
      }
    }
    return createImageBitmap(new ImageData(result, width, height))
  } finally {
    if (!original) bitmap.close()
  }
}
