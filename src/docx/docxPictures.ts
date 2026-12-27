import { IMAGE_EXTS } from '../image/decodeImage'
import { openDocx } from './parseDocx'

const EMU_PER_CM = 360_000
const CM_PER_UNIT: Record<string, number> = { pt: 2.54 / 72, in: 2.54, cm: 1, mm: 0.1, px: 2.54 / 96 }

const closest = (el: Element | null, names: string[]) => {
  while (el && !names.includes(el.nodeName)) el = el.parentElement
  return el
}

/** Shown size in cm; undefined when the file does not say. */
function shownSize(el: Element): [number, number] | undefined {
  if (el.nodeName === 'a:blip') {
    const extent = closest(el, ['wp:inline', 'wp:anchor'])?.getElementsByTagName('wp:extent')[0]
    return extent && [Number(extent.getAttribute('cx')) / EMU_PER_CM, Number(extent.getAttribute('cy')) / EMU_PER_CM]
  }
  const style = el.parentElement?.getAttribute('style') ?? ''
  const side = (name: string) => {
    const m = new RegExp(`(?:^|;)\\s*${name}:\\s*([\\d.]+)(pt|in|cm|mm|px)`, 'i').exec(style)
    return m && Number(m[1]) * CM_PER_UNIT[m[2].toLowerCase()]
  }
  const [w, h] = [side('width'), side('height')]
  return w && h ? [w, h] : undefined
}

/**
 * Pictures of a Word file large enough to be a scanned page or table, in reading order. Logos, stamps and signatures are left out.
 * `unread` counts those in a format that no browser opens (TIFF, EMF).
 * shortcut: a picture that was turned or cropped inside Word is read as stored, handle a:xfrm rot and a:srcRect when such files turn up.
 */
export async function docxPictures(data: ArrayBuffer | Uint8Array): Promise<{ files: File[]; unread: number }> {
  const { zip, xml } = await openDocx(data)
  const parse = (s: string) => new DOMParser().parseFromString(s.replace(/^\ufeff?\s*<\?xml[^>]*\?>/, ''), 'application/xml')
  const rels = new Map<string, string>()
  for (const rel of Array.from(parse((await zip.file('word/_rels/document.xml.rels')?.async('string')) ?? '<none/>').getElementsByTagName('Relationship'))) {
    const target = rel.getAttribute('Target') ?? ''
    // a linked picture lies outside the file: never fetch it
    if (rel.getAttribute('TargetMode') !== 'External') rels.set(rel.getAttribute('Id') ?? '', target.startsWith('/') ? target.slice(1) : `word/${target}`)
  }
  const paths = new Set<string>()
  for (const el of Array.from(parse(xml).getElementsByTagName('*'))) {
    if (el.nodeName !== 'a:blip' && el.nodeName !== 'v:imagedata') continue
    // Word repeats a picture for old versions, and keeps deleted ones while changes are tracked
    if (closest(el, ['mc:Fallback', 'w:del'])) continue
    const [w, h] = shownSize(el) ?? [Infinity, Infinity]
    const path = rels.get(el.getAttribute(el.nodeName === 'a:blip' ? 'r:embed' : 'r:id') ?? '')
    if (path && w >= 8 && h >= 3) paths.add(path)
  }
  const files: File[] = []
  let unread = 0
  for (const path of paths) {
    const entry = zip.file(path)
    const ext = path.split('.').pop()!.toLowerCase()
    if (entry && IMAGE_EXTS.includes(ext)) {
      files.push(new File([await entry.async('arraybuffer')], path.split('/').pop()!, { type: `image/${ext === 'jpg' ? 'jpeg' : ext}` }))
    } else unread++
  }
  return { files, unread }
}
