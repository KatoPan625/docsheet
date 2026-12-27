// @vitest-environment happy-dom
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { docxPictures } from './docxPictures'

const cm = (n: number) => n * 360_000
const picture = (id: string, w: number, h: number) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cm(w)}" cy="${cm(h)}"/><a:graphic><a:blip r:embed="${id}"/></a:graphic></wp:inline></w:drawing></w:r></w:p>`
const old = (id: string, style: string) => `<w:p><w:r><w:pict><v:shape style="${style}"><v:imagedata r:id="${id}"/></v:shape></w:pict></w:r></w:p>`

async function word(body: string, rels: [id: string, target: string, mode?: string][]) {
  const zip = new JSZip()
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:r="r" xmlns:v="v" xmlns:mc="mc"><w:body>${body}</w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', `<Relationships>${rels.map(([id, t, mode]) => `<Relationship Id="${id}" Target="${t}"${mode ? ` TargetMode="${mode}"` : ''}/>`).join('')}</Relationships>`)
  for (const [, t, mode] of rels) if (!mode) zip.file(t.startsWith('/') ? t.slice(1) : `word/${t}`, t)
  return docxPictures(await zip.generateAsync({ type: 'uint8array' }))
}

it('takes page-size pictures in reading order, once each, and leaves logos', async () => {
  const { files, unread } = await word(
    picture('r2', 16, 22) + picture('r3', 3, 3) + old('r1', 'width:468pt;height:600pt') + picture('r2', 16, 22),
    [['r1', 'media/image1.jpg'], ['r2', '/word/media/image2.png'], ['r3', 'media/logo.png']],
  )
  expect(files.map((f) => [f.name, f.type])).toEqual([['image2.png', 'image/png'], ['image1.jpg', 'image/jpeg']])
  expect(await files[1].text()).toBe('media/image1.jpg')
  expect(unread).toBe(0)
})

it('skips repeats for old versions, deleted and linked pictures, and counts formats it cannot open', async () => {
  const { files, unread } = await word(
    `<mc:AlternateContent><mc:Choice>${picture('r1', 16, 22)}</mc:Choice><mc:Fallback>${old('r2', 'width:468pt;height:600pt')}</mc:Fallback></mc:AlternateContent>` +
      `<w:del>${picture('r2', 16, 22)}</w:del>` + picture('r3', 16, 22) + picture('r4', 16, 22),
    [['r1', 'media/a.png'], ['r2', 'media/b.png'], ['r3', 'https://example.com/c.png', 'External'], ['r4', 'media/d.tiff']],
  )
  expect(files.map((f) => f.name)).toEqual(['a.png'])
  expect(unread).toBe(1)
})

it('finds nothing in a file without pictures', async () => {
  expect(await word('<w:p/>', [])).toEqual({ files: [], unread: 0 })
})
