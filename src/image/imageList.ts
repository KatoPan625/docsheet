import { baseName } from '../download'
import { IMAGE_EXTS } from './decodeImage'

function fileExt(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot >= 0 ? name.slice(dot + 1).toLowerCase() : ''
}

export function splitSupportedImages(files: File[]): { accepted: File[]; rejected: File[] } {
  const accepted: File[] = []
  const rejected: File[] = []
  for (const file of files) {
    if (IMAGE_EXTS.includes(fileExt(file.name))) accepted.push(file)
    else rejected.push(file)
  }
  accepted.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }))
  return { accepted, rejected }
}

export function unsupportedFilesMessage(rejected: File[]): string {
  if (!rejected.length) return ''
  const names = rejected.map((f) => f.name).join(', ')
  const supported = IMAGE_EXTS.map((e) => '.' + e).join(', ')
  const heicHint = rejected.some((f) => /\.hei[cf]$/i.test(f.name))
    ? ' Ảnh HEIC chưa được hỗ trợ, hãy đổi sang JPG.'
    : ''
  return `Không hỗ trợ file: ${names} (chỉ nhận ${supported}).${heicHint}`
}

export function outputFileName(names: string[], ext: '.pdf' | '.md'): string {
  const stem = baseName(names[0] ?? '').trim() || 'anh'
  const suffix = names.length > 1 ? ` (${names.length} ảnh)` : ''
  return `${stem}${suffix}${ext}`
}

export function moveItem<T>(items: T[], index: number, delta: -1 | 1): T[] {
  const target = index + delta
  if (index < 0 || index >= items.length || target < 0 || target >= items.length) return items
  const next = items.slice()
  const [moved] = next.splice(index, 1)
  next.splice(target, 0, moved)
  return next
}
