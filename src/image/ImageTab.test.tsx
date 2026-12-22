// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ReadProgress } from '../extract'
import { moveItem, outputFileName, splitSupportedImages, unsupportedFilesMessage } from './imageList'
import type { ImageSource } from './imagesToMarkdown'
import { ImageTab } from './ImageTab'

const mocks = vi.hoisted(() => ({
  download: vi.fn<(blob: Blob, name: string) => void>(),
  reportToDocx: vi.fn<(title: string, sheets: unknown[], opts?: unknown) => Promise<Blob>>(),
  decodeImage: vi.fn<(file: File) => Promise<ImageBitmap>>(),
  imagesToPdf: vi.fn<(files: File[], onProgress?: (done: number, total: number) => void) => Promise<Blob>>(),
  imagesToMarkdown: vi.fn<
    (images: ImageSource[], onProgress?: (p: ReadProgress) => void) => Promise<{ markdown: string; avgConfidence: number }>
  >(),
  imagesToSections: vi.fn<
    (images: ImageSource[], onProgress?: (p: ReadProgress) => void) => Promise<import('../extract').DocResult>
  >(),
}))

vi.mock('../download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../download')>()
  return {
    ...actual,
    download: mocks.download,
  }
})

vi.mock('./decodeImage', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./decodeImage')>()
  return {
    ...actual,
    decodeImage: mocks.decodeImage,
  }
})

vi.mock('../report/reportDocx', () => ({
  reportToDocx: mocks.reportToDocx,
}))

vi.mock('./imagesToPdf', () => ({
  imagesToPdf: mocks.imagesToPdf,
}))

vi.mock('./imagesToMarkdown', () => ({
  imagesToMarkdown: mocks.imagesToMarkdown,
}))

vi.mock('./imagesToSections', () => ({
  imagesToSections: mocks.imagesToSections,
}))

function makeFile(name: string, type = 'image/png'): File {
  return new File(['fake'], name, { type })
}

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

function getItemNames(container: HTMLElement): string[] {
  return Array.from(container.querySelectorAll('.img-name')).map((el) => el.textContent?.trim() ?? '')
}

async function selectFiles(container: HTMLElement, files: File[]) {
  const input = container.querySelector('input[type="file"]') as HTMLInputElement
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
  })
}

describe('imageList helpers', () => {
  it('filters supported images and sorts accepted files naturally', () => {
    const { accepted, rejected } = splitSupportedImages([
      makeFile('trang10.png'),
      makeFile('ghichu.txt', 'text/plain'),
      makeFile('trang2.JPG', 'image/jpeg'),
      makeFile('anh.heic', 'image/heic'),
      makeFile('trang1.webp', 'image/webp'),
    ])

    expect(accepted.map((f) => f.name)).toEqual(['trang1.webp', 'trang2.JPG', 'trang10.png'])
    expect(rejected.map((f) => f.name)).toEqual(['ghichu.txt', 'anh.heic'])
  })

  it('builds unsupported file messages with filenames and HEIC hint', () => {
    expect(unsupportedFilesMessage([])).toBe('')
    const msg = unsupportedFilesMessage([makeFile('tai-lieu.pdf', 'application/pdf'), makeFile('anh-chup.HEIC', 'image/heic')])
    expect(msg).toContain('tai-lieu.pdf')
    expect(msg).toContain('anh-chup.HEIC')
    expect(msg).toContain('HEIC')
    expect(msg).toContain('JPG')
  })

  it('formats output filenames for single and multiple images', () => {
    expect(outputFileName(['bien-ban.png'], '.pdf')).toBe('bien-ban.pdf')
    expect(outputFileName(['bien-ban.png'], '.md')).toBe('bien-ban.md')
    expect(outputFileName(['bien-ban.png', 'trang-2.jpg', 'trang-3.webp'], '.pdf')).toBe('bien-ban (3 ảnh).pdf')
    expect(outputFileName(['bien-ban.png', 'trang-2.jpg', 'trang-3.webp'], '.md')).toBe('bien-ban (3 ảnh).md')
  })

  it('moves items safely within bounds', () => {
    expect(moveItem(['a', 'b', 'c'], 0, -1)).toEqual(['a', 'b', 'c'])
    expect(moveItem(['a', 'b', 'c'], 2, 1)).toEqual(['a', 'b', 'c'])
    expect(moveItem(['a', 'b', 'c'], 1, -1)).toEqual(['b', 'a', 'c'])
    expect(moveItem(['a', 'b', 'c'], 0, 1)).toEqual(['b', 'a', 'c'])
  })
})

describe('ImageTab', () => {
  let container: HTMLDivElement
  let root: Root
  let createdUrls: string[]
  let revokedUrls: string[]
  let createObjectURLSpy: ReturnType<typeof vi.spyOn>
  let revokeObjectURLSpy: ReturnType<typeof vi.spyOn>
  let writeTextSpy: ReturnType<typeof vi.fn<(text: string) => Promise<void>>>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    mocks.download.mockReset()
    mocks.reportToDocx.mockReset()
    mocks.reportToDocx.mockResolvedValue(new Blob(['docx']))
    mocks.decodeImage.mockReset()
    mocks.imagesToPdf.mockReset()
    mocks.imagesToMarkdown.mockReset()
    mocks.imagesToSections.mockReset()

    createdUrls = []
    revokedUrls = []
    let seq = 1
    createObjectURLSpy = vi.spyOn(URL, 'createObjectURL').mockImplementation(() => {
      const url = `blob:mock-${seq++}`
      createdUrls.push(url)
      return url
    })
    revokeObjectURLSpy = vi.spyOn(URL, 'revokeObjectURL').mockImplementation((url) => {
      revokedUrls.push(url)
    })

    writeTextSpy = vi.fn<(text: string) => Promise<void>>().mockResolvedValue(undefined)
    Object.defineProperty(navigator, 'clipboard', {
      value: { writeText: writeTextSpy },
      configurable: true,
    })

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    act(() => {
      root.render(<ImageTab />)
    })
  })

  afterEach(() => {
    act(() => {
      root.unmount()
    })
    container.remove()
    createObjectURLSpy.mockRestore()
    revokeObjectURLSpy.mockRestore()
  })

  it('adds naturally sorted images, reports rejected files, appends new batches, and revokes URLs', async () => {
    await selectFiles(container, [
      makeFile('trang10.png'),
      makeFile('loi.heic', 'image/heic'),
      makeFile('trang2.jpg', 'image/jpeg'),
      makeFile('trang1.webp', 'image/webp'),
    ])

    expect(getItemNames(container)).toEqual(['1. trang1.webp', '2. trang2.jpg', '3. trang10.png'])
    expect(container.querySelector('.error')?.textContent).toContain('loi.heic')
    expect(createdUrls).toHaveLength(3)

    // Second batch is sorted naturally within itself and appended at the end
    await selectFiles(container, [makeFile('them2.png'), makeFile('them1.png')])
    expect(getItemNames(container)).toEqual([
      '1. trang1.webp',
      '2. trang2.jpg',
      '3. trang10.png',
      '4. them1.png',
      '5. them2.png',
    ])
    expect(container.querySelector('.error')).toBeNull()

    const upFirst = container.querySelector('button[aria-label="Đưa trang1.webp lên"]') as HTMLButtonElement
    const downLast = container.querySelector('button[aria-label="Đưa them2.png xuống"]') as HTMLButtonElement
    expect(upFirst.disabled).toBe(true)
    expect(downLast.disabled).toBe(true)

    const upSecond = container.querySelector('button[aria-label="Đưa trang2.jpg lên"]') as HTMLButtonElement
    await act(async () => {
      upSecond.click()
    })
    expect(getItemNames(container)[0]).toBe('1. trang2.jpg')
    expect(getItemNames(container)[1]).toBe('2. trang1.webp')

    const removeBtn = container.querySelector('button[aria-label="Xóa trang1.webp"]') as HTMLButtonElement
    await act(async () => {
      removeBtn.click()
    })
    expect(revokedUrls).toEqual(['blob:mock-1'])
    expect(getItemNames(container)).toHaveLength(4)

    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(getItemNames(container)).toHaveLength(0)
    expect(revokedUrls).toHaveLength(5)
  })

  it('revokes remaining object URLs on unmount', async () => {
    await selectFiles(container, [makeFile('a.png'), makeFile('b.png')])
    expect(revokedUrls).toHaveLength(0)

    act(() => {
      root.unmount()
    })
    expect(revokedUrls).toEqual(['blob:mock-1', 'blob:mock-2'])

    // Recreate empty root so afterEach unmount stays clean
    root = createRoot(container)
  })

  it('runs PDF export with locked controls, progress text, and expected filename', async () => {
    let resolvePdf!: (blob: Blob) => void
    let reportPdf!: (done: number, total: number) => void
    mocks.imagesToPdf.mockImplementation(
      (_files, onProgress) =>
        new Promise<Blob>((resolve) => {
          reportPdf = onProgress!
          resolvePdf = resolve
        }),
    )

    await selectFiles(container, [makeFile('bien-ban.png'), makeFile('trang-2.jpg', 'image/jpeg')])
    const pdfBtn = getButton(container, 'Tải PDF')
    const mdBtn = getButton(container, 'Đọc chữ')

    await act(async () => {
      pdfBtn.click()
    })

    expect(pdfBtn.disabled).toBe(true)
    expect(mdBtn.disabled).toBe(true)
    expect(getButton(container, 'Xóa tất cả').disabled).toBe(true)
    expect((container.querySelector('button[aria-label="Xóa bien-ban.png"]') as HTMLButtonElement).disabled).toBe(true)
    expect(container.querySelector('.progress')?.textContent).toContain('Ảnh 1/2')

    await act(async () => {
      reportPdf(1, 2)
    })
    expect(container.querySelector('.progress')?.textContent).toContain('Ảnh 2/2')

    const pdfBlob = new Blob(['%PDF-1.4'], { type: 'application/pdf' })
    await act(async () => {
      resolvePdf(pdfBlob)
    })

    expect(mocks.download).toHaveBeenCalledWith(pdfBlob, 'bien-ban (2 ảnh).pdf')
    expect(pdfBtn.disabled).toBe(false)
    expect(mdBtn.disabled).toBe(false)
    expect(container.querySelector('.progress')).toBeNull()
  })

  it('runs Markdown OCR, allows editing/downloading/copying, and clears result when list changes', async () => {
    let resolveMd!: (res: { markdown: string; avgConfidence: number }) => void
    let reportMd!: (p: ReadProgress) => void
    mocks.decodeImage.mockResolvedValue({ width: 100, height: 100, close: vi.fn() } as unknown as ImageBitmap)
    mocks.imagesToMarkdown.mockImplementation(
      async (sources, onProgress) => {
        reportMd = onProgress!
        await sources[0].decode()
        return new Promise((resolve) => {
          resolveMd = resolve
        })
      },
    )

    await selectFiles(container, [makeFile('ho-so-1.png'), makeFile('ho-so-2.png')])

    await act(async () => {
      getButton(container, 'Đọc chữ').click()
    })

    expect(mocks.decodeImage).toHaveBeenCalledTimes(1)
    expect(getButton(container, 'Tải PDF').disabled).toBe(true)
    expect(getButton(container, 'Xóa tất cả').disabled).toBe(true)
    expect(container.querySelector('.progress')?.textContent).toContain('Ảnh 1/2')

    await act(async () => {
      reportMd({ fileName: 'ho-so-2.png', stage: 'ocr-page', page: 2, totalPages: 2, detail: 'Đang nhận dạng' })
    })
    expect(container.querySelector('.progress')?.textContent).toContain('Ảnh 2/2')

    await act(async () => {
      resolveMd({ markdown: 'Nội dung ban đầu', avgConfidence: 87 })
    })

    const note = container.querySelector('.ocr-note')
    expect(note?.textContent).toContain('87%')

    const textarea = container.querySelector('textarea.md-out') as HTMLTextAreaElement
    expect(textarea.value).toBe('Nội dung ban đầu')

    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')?.set
      setter?.call(textarea, 'Nội dung đã sửa')
      textarea.dispatchEvent(new Event('input', { bubbles: true }))
    })
    expect(textarea.value).toBe('Nội dung đã sửa')

    await act(async () => {
      getButton(container, 'Tải Markdown').click()
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    const [dlBlob, dlName] = mocks.download.mock.calls[0]
    expect(dlName).toBe('ho-so-1 (2 ảnh).md')
    expect(await dlBlob.text()).toBe('Nội dung đã sửa')

    await act(async () => {
      getButton(container, 'Chép').click()
    })
    expect(writeTextSpy).toHaveBeenCalledWith('Nội dung đã sửa')
    expect(getButton(container, 'Đã chép')).toBeTruthy()

    // Changing the list clears the previous Markdown result
    const downFirst = container.querySelector('button[aria-label="Đưa ho-so-1.png xuống"]') as HTMLButtonElement
    await act(async () => {
      downFirst.click()
    })
    expect(container.querySelector('textarea.md-out')).toBeNull()
  })

  it('reads table sections to ReportPanel and clears result when image list changes', async () => {
    mocks.decodeImage.mockResolvedValue({ width: 100, height: 100, close: vi.fn() } as unknown as ImageBitmap)
    mocks.imagesToSections.mockImplementation(async (sources) => {
      await sources[0].decode()
      return {
        sections: [
          {
            title: 'I. Hình sự',
            tables: [
              [
                ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
                ['1', '10/2026/TLST-HS', 'HS', 'Nguyễn Văn A'],
              ],
            ],
          },
        ],
        info: { judge: 'Nguyễn Văn A' },
        ocr: { pagesOcred: sources.length, avgConfidence: 88 },
      }
    })

    await selectFiles(container, [makeFile('trang1.png'), makeFile('trang2.png')])

    await act(async () => {
      getButton(container, 'Lấy bảng ra Excel').click()
    })

    expect(mocks.imagesToSections).toHaveBeenCalledTimes(1)
    expect(mocks.imagesToSections.mock.calls[0][0].map((s) => s.name)).toEqual(['trang1.png', 'trang2.png'])
    expect(container.querySelector('section.card.merged')).toBeTruthy()
    expect(container.textContent).toContain('trang1 (2 ảnh)')
    expect(container.textContent).toContain('88%')

    // ReportPanel in Image tab also includes secondary "Tải báo cáo Word" beside "Tải Excel"
    const excelBtn = getButton(container, 'Tải Excel')
    const wordBtn = getButton(container, 'Tải báo cáo Word')
    expect(excelBtn.classList.contains('primary')).toBe(true)
    expect(wordBtn.classList.contains('primary')).toBe(false)
    expect(container.querySelectorAll('button.primary')).toHaveLength(1)
    await act(async () => {
      wordBtn.click()
    })
    expect(mocks.reportToDocx).toHaveBeenCalledWith('trang1 (2 ảnh)', expect.any(Array))
    expect(mocks.reportToDocx.mock.calls[0]).toHaveLength(2)
    expect(mocks.download).toHaveBeenCalledWith(expect.any(Blob), 'trang1 (2 ảnh).docx')

    // Changing image list clears the table report
    const downFirst = container.querySelector('button[aria-label="Đưa trang1.png xuống"]') as HTMLButtonElement
    await act(async () => {
      downFirst.click()
    })
    expect(container.querySelector('section.card.merged')).toBeNull()
  })
})
