import { decodePage } from './decodePage'
import type { Quad } from './photo'

export interface PdfImage {
  jpeg: Uint8Array
  width: number
  height: number
}

export function buildPdf(images: PdfImage[]): Uint8Array<ArrayBuffer> {
  if (!images.length) throw new Error('Cần ít nhất một ảnh để tạo PDF')

  const encoder = new TextEncoder()
  const chunks: Uint8Array[] = []
  const offsets = [0]
  let size = 0

  function write(data: string | Uint8Array) {
    const bytes = typeof data === 'string' ? encoder.encode(data) : data
    chunks.push(bytes)
    size += bytes.byteLength
  }

  function object(dictionary: string, stream?: Uint8Array) {
    const id = offsets.length
    offsets.push(size)
    write(`${id} 0 obj\n<< ${dictionary}`)
    if (stream) {
      write(` /Length ${stream.byteLength} >>\nstream\n`)
      write(stream)
      write('\nendstream')
    } else {
      write(' >>')
    }
    write('\nendobj\n')
  }

  write('%PDF-1.4\n%âãÏÓ\n')
  object('/Type /Catalog /Pages 2 0 R')
  const kids = images.map((_, i) => `${3 + i * 3} 0 R`).join(' ')
  object(`/Type /Pages /Count ${images.length} /Kids [${kids}]`)

  for (const { jpeg, width, height } of images) {
    const [pw, ph] = width > height ? [841.89, 595.28] : [595.28, 841.89]
    const scale = Math.min(pw / width, ph / height)
    const w = width * scale
    const h = height * scale
    const matrix = [w, 0, 0, h, (pw - w) / 2, (ph - h) / 2].map(n => n.toFixed(5)).join(' ')
    const page = offsets.length
    object(
      `/Type /Page /Parent 2 0 R /MediaBox [0 0 ${pw} ${ph}] ` +
      `/Resources << /XObject << /Im ${page + 1} 0 R >> >> /Contents ${page + 2} 0 R`,
    )
    object(
      `/Type /XObject /Subtype /Image /Width ${width} /Height ${height} ` +
      '/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode',
      jpeg,
    )
    object('', encoder.encode(`q\n${matrix} cm\n/Im Do\nQ`))
  }

  const xref = size
  write(`xref\n0 ${offsets.length}\n0000000000 65535 f \n`)
  for (const offset of offsets.slice(1)) {
    write(`${String(offset).padStart(10, '0')} 00000 n \n`)
  }
  write(`trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`)

  const pdf = new Uint8Array(size)
  let position = 0
  for (const chunk of chunks) {
    pdf.set(chunk, position)
    position += chunk.byteLength
  }
  return pdf
}

async function toJpeg(file: File, corners?: Quad | null): Promise<PdfImage> {
  const canvas = document.createElement('canvas')
  let bitmap: ImageBitmap | undefined
  try {
    bitmap = await decodePage(file, corners)
    const scale = Math.min(1, 3508 / Math.max(bitmap.width, bitmap.height))
    const width = Math.max(1, Math.round(bitmap.width * scale))
    const height = Math.max(1, Math.round(bitmap.height * scale))
    canvas.width = width
    canvas.height = height
    const ctx = canvas.getContext('2d')
    if (!ctx) throw new Error(`Không thể vẽ ảnh "${file.name}"`)
    ctx.fillStyle = '#fff'
    ctx.fillRect(0, 0, width, height)
    ctx.drawImage(bitmap, 0, 0, width, height)
    const blob = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/jpeg', 0.92))
    if (!blob || blob.type !== 'image/jpeg') throw new Error(`Không thể tạo JPEG từ "${file.name}"`)
    return { jpeg: new Uint8Array(await blob.arrayBuffer()), width, height }
  } finally {
    bitmap?.close()
    canvas.width = canvas.height = 0
  }
}

export async function imagesToPdf(
  files: File[],
  onProgress?: (done: number, total: number) => void,
  corners?: readonly (Quad | null | undefined)[],
): Promise<Blob> {
  const images: PdfImage[] = []
  for (const file of files) {
    images.push(await toJpeg(file, corners?.[images.length]))
    onProgress?.(images.length, files.length)
  }
  return new Blob([buildPdf(images)], { type: 'application/pdf' })
}
