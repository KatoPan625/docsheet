import { beforeEach, expect, it, vi } from 'vitest'
import { readDocument } from '.'

const mocks = vi.hoisted(() => ({ parseDocxFile: vi.fn(), docxPictures: vi.fn(), imagesToSections: vi.fn(), decodePage: vi.fn() }))
vi.mock('../docx/parseDocx', () => ({ parseDocxFile: mocks.parseDocxFile }))
vi.mock('../docx/docxPictures', () => ({ docxPictures: mocks.docxPictures }))
vi.mock('../image/decodePage', () => ({ decodePage: mocks.decodePage }))
vi.mock('../image/imagesToSections', () => ({ imagesToSections: mocks.imagesToSections }))

const file = new File(['x'], 'thu.docx')
const picture = new File(['x'], 'image1.png')
const section = (title: string) => ({ title, tables: [[['STT'], ['1']]] })
const ocr = { pagesOcred: 1, avgConfidence: 90 }

beforeEach(() => {
  mocks.parseDocxFile.mockReset().mockResolvedValue({ sections: [], info: {} })
  mocks.docxPictures.mockReset().mockResolvedValue({ files: [picture], unread: 0 })
  mocks.imagesToSections.mockReset().mockResolvedValue({ sections: [section('Ảnh')], info: { judge: 'Lê Văn Mẫu' }, ocr })
})

it('reads the tables of scanned pages, after the typed ones', async () => {
  mocks.parseDocxFile.mockResolvedValue({ sections: [section('Gõ')], info: { judge: undefined, unit: 'Tòa Mẫu' } })
  const res = await readDocument(file)
  expect(res.sections.map((s) => s.title)).toEqual(['Gõ', 'Ảnh'])
  expect(res).toMatchObject({ info: { judge: 'Lê Văn Mẫu', unit: 'Tòa Mẫu' }, ocr, pictures: { files: [picture], corners: [null] } })
  expect(res.note).toBeUndefined()
})

it('keeps the corners used for reading, so that a cell shows its own place after a restart', async () => {
  const quad = [{ x: 1, y: 1 }, { x: 9, y: 1 }, { x: 9, y: 9 }, { x: 1, y: 9 }]
  mocks.decodePage.mockImplementation(async (_f, _c, o) => o.onCorners(quad))
  mocks.imagesToSections.mockImplementationOnce(async (sources) => {
    await sources[0].decode()
    return { sections: [section('Ảnh')], info: {}, ocr }
  })
  expect((await readDocument(file)).pictures?.corners).toEqual([quad])
})

it('keeps typed tables when the pictures fail, and says what is missing', async () => {
  const typed = { sections: [section('Gõ')], info: {} }
  mocks.parseDocxFile.mockResolvedValue(typed)
  mocks.imagesToSections.mockRejectedValueOnce(new Error('Không tìm thấy bảng có kẻ khung trong ảnh'))
  expect(await readDocument(file)).toMatchObject({ ...typed, note: expect.stringContaining('1 ảnh') })
  mocks.parseDocxFile.mockResolvedValue({ sections: [], info: {} })
  mocks.imagesToSections.mockRejectedValueOnce(new Error('Không tải được bộ nhận dạng'))
  await expect(readDocument(file)).rejects.toThrow('Không tải được bộ nhận dạng')
})

it('says how to go on when the only pictures cannot be opened', async () => {
  mocks.docxPictures.mockResolvedValue({ files: [], unread: 2 })
  await expect(readDocument(file)).rejects.toThrow('lưu thành PDF')
  mocks.docxPictures.mockResolvedValue({ files: [picture], unread: 1 })
  expect((await readDocument(file)).note).toContain('1 ảnh')
  mocks.imagesToSections.mockClear()
  mocks.docxPictures.mockResolvedValue({ files: [], unread: 0 })
  expect((await readDocument(file)).sections).toEqual([])
  expect(mocks.imagesToSections).not.toHaveBeenCalled()
})

it('does not read pictures when OCR is off', async () => {
  await readDocument(file, undefined, { ocr: false })
  expect(mocks.docxPictures).not.toHaveBeenCalled()
})
