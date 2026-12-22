import { decodeImage } from './decodeImage'
import { evenLight, findPage, warpPage, type Quad } from './photo'

const detected = new WeakMap<File, Quad | null>()

function pixels(bitmap: ImageBitmap) {
  const canvas = document.createElement('canvas')
  try {
    canvas.width = bitmap.width
    canvas.height = bitmap.height
    const ctx = canvas.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(bitmap, 0, 0)
    return ctx.getImageData(0, 0, canvas.width, canvas.height).data
  } finally {
    canvas.width = canvas.height = 0
  }
}

function detect(file: File, bitmap: ImageBitmap, data: Uint8ClampedArray | null) {
  const quad = data && findPage(data, bitmap.width, bitmap.height)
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
    const data = known === null ? null : pixels(bitmap)
    const quad = known === undefined ? detect(file, bitmap, data) : known
    opts?.onCorners?.(quad)
    if (!quad) {
      original = true
      return bitmap
    }
    if (!data) throw new Error('Không thể đọc ảnh để nắn trang')
    const page = warpPage(data, bitmap.width, bitmap.height, quad)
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
