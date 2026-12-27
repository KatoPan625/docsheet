// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ReadProgress } from '../extract'
import { CORRECTIONS_STORAGE_KEY } from '../report/corrections'
import { moveItem, outputFileName, splitSupportedImages, unsupportedFilesMessage } from './imageList'
import type { ImageSource } from './imagesToMarkdown'
import { ImageTab } from './ImageTab'
import type { Quad } from './photo'

const QUAD_A: Quad = [
  { x: 0.1, y: 0.1 },
  { x: 0.9, y: 0.1 },
  { x: 0.9, y: 0.9 },
  { x: 0.1, y: 0.9 },
]

const QUAD_B: Quad = [
  { x: 0.15, y: 0.12 },
  { x: 0.85, y: 0.14 },
  { x: 0.88, y: 0.88 },
  { x: 0.12, y: 0.86 },
]

const mocks = vi.hoisted(() => ({
  download: vi.fn<(blob: Blob, name: string) => void>(),
  reportToDocx: vi.fn<(title: string, sheets: unknown[], opts?: unknown) => Promise<Blob>>(),
  detectCorners: vi.fn<(file: File) => Promise<Quad | null>>(),
  decodePage: vi.fn<
    (
      file: File,
      corners?: Quad | null,
      opts?: { ocr?: boolean; onCorners?: (quad: Quad | null) => void },
    ) => Promise<ImageBitmap>
  >(),
  imagesToPdf: vi.fn<
    (
      files: File[],
      onProgress?: (done: number, total: number) => void,
      corners?: readonly (Quad | null | undefined)[],
    ) => Promise<Blob>
  >(),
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

vi.mock('./decodePage', () => ({
  detectCorners: mocks.detectCorners,
  decodePage: mocks.decodePage,
}))

vi.mock('../report/reportDocx', () => ({
  reportToDocx: mocks.reportToDocx,
}))

vi.mock('./imagesToPdf', () => ({
  imagesToPdf: mocks.imagesToPdf,
}))

vi.mock('./imagesToMarkdown', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./imagesToMarkdown')>()
  return {
    ...actual,
    imagesToMarkdown: mocks.imagesToMarkdown,
  }
})

vi.mock('./imagesToSections', () => ({
  imagesToSections: mocks.imagesToSections,
}))

function makeFile(name: string, type = 'image/png'): File {
  return new File(['fake'], name, { type })
}

function makeBitmap(width = 100, height = 100): ImageBitmap {
  return { width, height, close: vi.fn() } as unknown as ImageBitmap
}

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

function getItemNames(container: HTMLElement): string[] {
  return Array.from(container.querySelectorAll('.img-name')).map((el) => el.textContent?.trim() ?? '')
}

function getItemStatuses(container: HTMLElement): string[] {
  return Array.from(container.querySelectorAll('.img-status')).map((el) => el.textContent?.trim() ?? '')
}

function deferred<T>() {
  let resolve!: (value: T) => void
  let reject!: (reason?: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

async function selectFiles(container: HTMLElement, files: File[]) {
  const input = container.querySelector('input[type="file"]') as HTMLInputElement
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
  })
}

async function flush() {
  await act(async () => {
    await Promise.resolve()
    await Promise.resolve()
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
  let getContextSpy: ReturnType<typeof vi.spyOn>
  let toBlobSpy: ReturnType<typeof vi.spyOn>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    mocks.download.mockReset()
    mocks.reportToDocx.mockReset()
    mocks.reportToDocx.mockResolvedValue(new Blob(['docx']))
    mocks.detectCorners.mockReset()
    mocks.detectCorners.mockResolvedValue(null)
    mocks.decodePage.mockReset()
    mocks.decodePage.mockImplementation(async () => makeBitmap())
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

    const ctx = {
      drawImage: vi.fn(),
      fillRect: vi.fn(),
      fillStyle: '#fff',
    } as unknown as CanvasRenderingContext2D
    getContextSpy = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(ctx)
    toBlobSpy = vi
      .spyOn(HTMLCanvasElement.prototype, 'toBlob')
      .mockImplementation((cb) => cb(new Blob(['thumb'], { type: 'image/jpeg' })))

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
    getContextSpy.mockRestore()
    toBlobSpy.mockRestore()
    localStorage.clear()
    vi.restoreAllMocks()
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

  it('runs PDF export with locked controls (including edit corners), progress text, and expected filename', async () => {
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
    const editBtn = container.querySelector('button[aria-label="Chỉnh góc bien-ban.png"]') as HTMLButtonElement

    await act(async () => {
      pdfBtn.click()
    })

    expect(pdfBtn.disabled).toBe(true)
    expect(mdBtn.disabled).toBe(true)
    expect(editBtn.disabled).toBe(true)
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
    expect(editBtn.disabled).toBe(false)
    expect(container.querySelector('.progress')).toBeNull()
  })

  it('runs Markdown OCR, allows editing/downloading/copying, and clears result when list changes', async () => {
    let resolveMd!: (res: { markdown: string; avgConfidence: number }) => void
    let reportMd!: (p: ReadProgress) => void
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

    expect(mocks.decodePage).toHaveBeenCalledTimes(1)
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

  it('runs detectCorners sequentially in background without locking UI and updates status lines', async () => {
    const d1 = deferred<Quad | null>()
    const d2 = deferred<Quad | null>()
    mocks.detectCorners.mockImplementation((file) => {
      if (file.name === 'a.png') return d1.promise
      return d2.promise
    })

    await selectFiles(container, [makeFile('a.png'), makeFile('b.png')])
    expect(mocks.detectCorners).toHaveBeenCalledTimes(1)
    expect(mocks.detectCorners.mock.calls[0][0].name).toBe('a.png')
    expect(getButton(container, 'Tải PDF').disabled).toBe(false)
    expect(getItemStatuses(container)).toEqual(['Đang tìm góc…', 'Đang tìm góc…'])

    await act(async () => {
      d1.resolve(QUAD_A)
    })
    await flush()

    expect(mocks.detectCorners).toHaveBeenCalledTimes(2)
    expect(mocks.detectCorners.mock.calls[1][0].name).toBe('b.png')
    expect(getItemStatuses(container)).toEqual(['Đã nắn thẳng', 'Đang tìm góc…'])

    await act(async () => {
      d2.resolve(null)
    })
    await flush()
    expect(getItemStatuses(container)).toEqual(['Đã nắn thẳng', 'Giữ nguyên ảnh'])
  })

  it('leaves out an image that cannot be read and still handles the others', async () => {
    mocks.detectCorners.mockImplementation(async (file) => {
      if (file.name === 'hong.png') throw new Error('Không thể đọc ảnh')
      return null
    })
    vi.stubGlobal('createImageBitmap', vi.fn().mockRejectedValue(new Error('decode')))
    try {
      await selectFiles(container, [makeFile('a.png'), makeFile('hong.png')])
      for (let i = 0; i < 6; i++) await flush()
      expect(container.querySelector('.img-item .error')?.textContent).toContain('Không đọc được ảnh này')
      mocks.imagesToPdf.mockResolvedValue(new Blob(['pdf']))
      await act(async () => getButton(container, 'Tải PDF').click())
      expect(mocks.imagesToPdf.mock.lastCall![0].map((f) => f.name)).toEqual(['a.png'])
      expect(mocks.download).toHaveBeenLastCalledWith(expect.any(Blob), 'a.pdf')
      mocks.imagesToMarkdown.mockResolvedValueOnce({ markdown: 'abc', avgConfidence: 90 })
      await act(async () => getButton(container, 'Đọc chữ').click())
      expect(container.querySelector('.ocr-note')?.textContent).toContain('1 ảnh')
      // a table can run on over the missing page: the user decides first
      await act(async () => getButton(container, 'Lấy bảng ra Excel').click())
      expect(mocks.imagesToSections).not.toHaveBeenCalled()
      expect(container.textContent).toContain('Không đọc được ảnh: hong.png')
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('ignores late detectCorners results after deletion or manual full-image choice', async () => {
    const d1 = deferred<Quad | null>()
    const d2 = deferred<Quad | null>()
    mocks.detectCorners.mockImplementation((file) => {
      if (file.name === 'a.png') return d1.promise
      return d2.promise
    })

    await selectFiles(container, [makeFile('a.png'), makeFile('b.png')])

    // Delete first image before detectCorners resolves
    await act(async () => {
      ;(container.querySelector('button[aria-label="Xóa a.png"]') as HTMLButtonElement).click()
    })
    const callsBefore = mocks.decodePage.mock.calls.length
    await act(async () => {
      d1.resolve(QUAD_A)
    })
    await flush()
    expect(mocks.decodePage).toHaveBeenCalledTimes(callsBefore)

    // Choose "Dùng cả ảnh" on b.png before its detectCorners resolves
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc b.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Dùng cả ảnh').click()
    })
    expect(getItemStatuses(container)).toEqual(['Giữ nguyên ảnh'])

    await act(async () => {
      d2.resolve(QUAD_B)
    })
    await flush()
    expect(getItemStatuses(container)).toEqual(['Giữ nguyên ảnh'])
    expect(mocks.decodePage).toHaveBeenCalledTimes(callsBefore)
  })

  it('passes exact corners to PDF, Markdown, Excel, and cellCrop (using onCorners)', async () => {
    const d1 = deferred<Quad | null>()
    const d2 = deferred<Quad | null>()
    const d3 = deferred<Quad | null>()
    mocks.detectCorners.mockImplementation((file) => {
      if (file.name === '1.png') return d1.promise
      if (file.name === '2.png') return d2.promise
      return d3.promise
    })

    await selectFiles(container, [makeFile('1.png'), makeFile('2.png'), makeFile('3.png')])
    await act(async () => {
      d1.resolve(QUAD_A)
    })
    await flush()
    await act(async () => {
      d2.resolve(null)
    })
    await flush()
    // Leave 3.png as undefined while d3 is still pending
    expect(getItemStatuses(container)).toEqual(['Đã nắn thẳng', 'Giữ nguyên ảnh', 'Đang tìm góc…'])

    // 1) PDF path
    mocks.imagesToPdf.mockResolvedValueOnce(new Blob(['pdf'], { type: 'application/pdf' }))
    await act(async () => {
      getButton(container, 'Tải PDF').click()
    })
    expect(mocks.imagesToPdf.mock.calls[0][2]).toEqual([QUAD_A, null, undefined])

    // 2) Markdown path
    mocks.decodePage.mockClear()
    mocks.imagesToMarkdown.mockImplementationOnce(async (sources) => {
      for (const s of sources) await s.decode()
      return { markdown: 'abc', avgConfidence: 90 }
    })
    await act(async () => {
      getButton(container, 'Đọc chữ').click()
    })
    expect(mocks.decodePage).toHaveBeenCalledTimes(3)
    expect(mocks.decodePage.mock.calls[0].slice(1)).toEqual([QUAD_A, { ocr: true }])
    expect(mocks.decodePage.mock.calls[1].slice(1)).toEqual([null, { ocr: true }])
    expect(mocks.decodePage.mock.calls[2].slice(1)).toEqual([undefined, { ocr: true }])

    // 3) Excel path + CropSource.corners via onCorners
    mocks.decodePage.mockClear()
    mocks.decodePage.mockImplementation(async (file, _corners, opts) => {
      if (file.name === '1.png') opts?.onCorners?.(QUAD_A)
      else if (file.name === '2.png') opts?.onCorners?.(null)
      else if (file.name === '3.png') opts?.onCorners?.(QUAD_B)
      return makeBitmap(200, 100)
    })
    mocks.imagesToSections.mockImplementationOnce(async (sources) => {
      for (const s of sources) await s.decode()
      return {
        sections: [
          {
            title: 'I. Hình sự',
            tables: [
              [
                ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
                ['1', '12/2026/TLST-HS', 'HS', 'Lê Văn B'],
              ],
            ],
            confs: [
              [
                [],
                [
                  undefined,
                  {
                    conf: 60,
                    src: [{ page: 2, x: 30, y: 30, w: 20, h: 20 }],
                  },
                ],
              ],
            ],
          },
        ],
        info: {},
        ocr: { pagesOcred: 3, avgConfidence: 82 },
      }
    })
    await act(async () => {
      getButton(container, 'Lấy bảng ra Excel').click()
    })
    expect(mocks.decodePage).toHaveBeenCalledTimes(3)
    expect(mocks.decodePage.mock.calls[0][1]).toEqual(QUAD_A)
    expect(mocks.decodePage.mock.calls[1][1]).toBeNull()
    expect(mocks.decodePage.mock.calls[2][1]).toBeUndefined()
    expect(typeof mocks.decodePage.mock.calls[2][2]?.onCorners).toBe('function')

    // Open the sheet and click the OCR cell from page 2 (3.png) to trigger cropCellBoxes
    mocks.decodePage.mockClear()
    const summary = container.querySelector('.sheet-details > summary') as HTMLElement
    await act(async () => {
      summary.click()
    })
    const editableCell = container.querySelector('td.editable') as HTMLElement
    await act(async () => {
      editableCell.click()
    })
    await flush()
    expect(mocks.decodePage).toHaveBeenCalledTimes(1)
    expect(mocks.decodePage.mock.calls[0][0].name).toBe('3.png')
    expect(mocks.decodePage.mock.calls[0][1]).toEqual(QUAD_B)
  })

  it('shows warped thumbnails, revokes replaced/deleted/late thumbnail URLs', async () => {
    mocks.detectCorners.mockResolvedValueOnce(QUAD_A)
    await selectFiles(container, [makeFile('a.png')])
    await flush()

    const thumbImg = () => container.querySelector('img.img-thumb') as HTMLImageElement
    // createdUrls: [origUrl (mock-1), thumbUrl1 (mock-2)]
    expect(createdUrls).toEqual(['blob:mock-1', 'blob:mock-2'])
    expect(thumbImg().getAttribute('src')).toBe('blob:mock-2')

    // Edit corner to a new quad -> old thumbUrl revoked and replaced
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    const tl = container.querySelector('button[aria-label="Góc trên trái"]') as HTMLButtonElement
    act(() => {
      tl.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', shiftKey: true, bubbles: true, cancelable: true }))
    })
    await act(async () => {
      getButton(container, 'Xong').click()
    })
    await flush()
    expect(revokedUrls).toContain('blob:mock-2')
    expect(thumbImg().getAttribute('src')).toBe('blob:mock-3')

    // Select "Dùng cả ảnh" -> thumbUrl revoked and reverts to original url
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Dùng cả ảnh').click()
    })
    expect(revokedUrls).toContain('blob:mock-3')
    expect(thumbImg().getAttribute('src')).toBe('blob:mock-1')

    // Late thumbnail resolving after image deletion must be revoked immediately
    const slowThumb = deferred<ImageBitmap>()
    mocks.decodePage.mockImplementationOnce(() => slowThumb.promise)
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Xong').click()
    })
    await act(async () => {
      ;(container.querySelector('button[aria-label="Xóa a.png"]') as HTMLButtonElement).click()
    })
    expect(revokedUrls).toContain('blob:mock-1')

    await act(async () => {
      slowThumb.resolve(makeBitmap())
    })
    await flush()
    expect(createdUrls).toEqual(['blob:mock-1', 'blob:mock-2', 'blob:mock-3', 'blob:mock-4'])
    expect(revokedUrls).toContain('blob:mock-4')
  })

  it('clears results on corner change and confirms before discarding unsaved report edits', async () => {
    mocks.imagesToSections.mockResolvedValue({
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
      info: {},
      ocr: { pagesOcred: 1, avgConfidence: 85 },
    })
    mocks.imagesToMarkdown.mockResolvedValue({ markdown: 'Kết quả cũ', avgConfidence: 85 })

    await selectFiles(container, [makeFile('a.png')])

    // 1) Markdown result cleared immediately when corners change
    await act(async () => {
      getButton(container, 'Đọc chữ').click()
    })
    expect(container.querySelector('textarea.md-out')).toBeTruthy()

    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Xong').click()
    })
    expect(container.querySelector('textarea.md-out')).toBeNull()

    // 2) Dirty ReportPanel prompts before discarding on corner change
    await act(async () => {
      getButton(container, 'Lấy bảng ra Excel').click()
    })
    const summary = container.querySelector('.sheet-details > summary') as HTMLElement
    await act(async () => {
      summary.click()
    })
    const cell = container.querySelector('td.editable') as HTMLElement
    await act(async () => {
      cell.click()
    })
    const cellDialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    const cellInput = cellDialog.querySelector('textarea[aria-label="Giá trị ô"]') as HTMLTextAreaElement
    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')?.set
      setter?.call(cellInput, 'Đã sửa')
      cellInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    await act(async () => {
      getButton(cellDialog, 'Lưu').click()
    })
    expect(container.querySelector('td.editable')?.textContent).toBe('Đã sửa')
    expect(getItemStatuses(container)).toEqual(['Đã nắn thẳng'])

    const prevConfirm = Object.getOwnPropertyDescriptor(window, 'confirm')
    const confirmSpy = vi.fn().mockReturnValueOnce(false).mockReturnValueOnce(true)
    Object.defineProperty(window, 'confirm', { value: confirmSpy, configurable: true })

    try {
      await act(async () => {
        ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
      })
      await act(async () => {
        getButton(container, 'Dùng cả ảnh').click()
      })
      expect(confirmSpy).toHaveBeenCalledTimes(1)
      expect(container.querySelector('section.card.merged')).toBeTruthy()
      expect(getItemStatuses(container)).toEqual(['Đã nắn thẳng'])

      await act(async () => {
        getButton(container, 'Dùng cả ảnh').click()
      })
      expect(confirmSpy).toHaveBeenCalledTimes(2)
      expect(container.querySelector('section.card.merged')).toBeNull()
      expect(getItemStatuses(container)).toEqual(['Giữ nguyên ảnh'])
    } finally {
      if (prevConfirm) Object.defineProperty(window, 'confirm', prevConfirm)
      else Reflect.deleteProperty(window, 'confirm')
    }
  })

  it('treats quads with different curves as changed in sameCorners', async () => {
    const curvedQuadA: Quad = Object.assign(
      QUAD_A.map((p) => ({ x: p.x, y: p.y })) as [
        { x: number; y: number },
        { x: number; y: number },
        { x: number; y: number },
        { x: number; y: number },
      ],
      { curves: [0.02, 0, -0.01, 0] as [number, number, number, number] },
    )
    mocks.detectCorners.mockResolvedValueOnce(QUAD_A)
    mocks.imagesToMarkdown.mockResolvedValue({ markdown: 'Kết quả cũ', avgConfidence: 88 })
    mocks.imagesToPdf.mockResolvedValue(new Blob(['pdf'], { type: 'application/pdf' }))

    await selectFiles(container, [makeFile('a.png')])
    await flush()

    await act(async () => {
      getButton(container, 'Đọc chữ').click()
    })
    expect(container.querySelector('textarea.md-out')).toBeTruthy()

    // Redetect returns same 4 corner points with curves -> treated as changed
    const thumbBefore = (container.querySelector('img.img-thumb') as HTMLImageElement).getAttribute('src')
    mocks.detectCorners.mockResolvedValueOnce(curvedQuadA)
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Tự tìm lại').click()
    })
    await act(async () => {
      getButton(container, 'Xong').click()
    })
    await flush()

    expect(container.querySelector('textarea.md-out')).toBeNull()
    const thumbAfter = (container.querySelector('img.img-thumb') as HTMLImageElement).getAttribute('src')
    expect(thumbAfter).not.toBe(thumbBefore)

    await act(async () => {
      getButton(container, 'Tải PDF').click()
    })
    const pdfCorners = mocks.imagesToPdf.mock.calls[0][2]?.[0] as Quad
    expect(pdfCorners.curves).toEqual([0.02, 0, -0.01, 0])

    // Saving the exact same quad + curves keeps the Markdown result
    await act(async () => {
      getButton(container, 'Đọc chữ').click()
    })
    expect(container.querySelector('textarea.md-out')).toBeTruthy()
    await act(async () => {
      ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(container, 'Xong').click()
    })
    expect(container.querySelector('textarea.md-out')).toBeTruthy()
  })

  it('tracks ReportPanel unsaved state across Word export, bulk edit, and undo', async () => {
    mocks.imagesToSections.mockResolvedValue({
      sections: [
        {
          title: 'I. Hình sự',
          tables: [
            [
              ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
              ['1', '10/2026/TLST-HS', 'Hinh sự', 'Nguyễn Văn A'],
            ],
          ],
          confs: [
            [
              [],
              [undefined, undefined, { conf: 55, src: [{ page: 0, x: 10, y: 10, w: 20, h: 10 }] }],
            ],
          ],
        },
      ],
      info: {},
      ocr: { pagesOcred: 1, avgConfidence: 85 },
    })

    const prevConfirm = Object.getOwnPropertyDescriptor(window, 'confirm')
    const confirmSpy = vi.fn().mockReturnValue(false)
    Object.defineProperty(window, 'confirm', { value: confirmSpy, configurable: true })

    try {
      mocks.detectCorners.mockResolvedValueOnce(QUAD_A)
      await selectFiles(container, [makeFile('a.png')])
      await flush()

      // 1) Manual edit -> failed Word export keeps dirty -> successful Word export clears dirty
      await act(async () => {
        getButton(container, 'Lấy bảng ra Excel').click()
      })
      const summary = container.querySelector('.sheet-details > summary') as HTMLElement
      await act(async () => {
        summary.click()
      })
      const cell = container.querySelector('td.editable') as HTMLElement
      await act(async () => {
        cell.click()
      })
      const cellDialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
      const cellInput = cellDialog.querySelector('textarea[aria-label="Giá trị ô"]') as HTMLTextAreaElement
      await act(async () => {
        const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')?.set
        setter?.call(cellInput, 'Đã sửa')
        cellInput.dispatchEvent(new Event('input', { bubbles: true }))
      })
      await act(async () => {
        getButton(cellDialog, 'Lưu').click()
      })

      mocks.reportToDocx.mockRejectedValueOnce(new Error('Lỗi xuất Word'))
      await act(async () => {
        getButton(container, 'Tải báo cáo Word').click()
      })
      await act(async () => {
        ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
      })
      await act(async () => {
        getButton(container, 'Dùng cả ảnh').click()
      })
      expect(confirmSpy).toHaveBeenCalledTimes(1)
      expect(container.querySelector('section.card.merged')).toBeTruthy()

      mocks.reportToDocx.mockResolvedValueOnce(new Blob(['docx']))
      await act(async () => {
        getButton(container, 'Tải báo cáo Word').click()
      })
      expect(mocks.download).toHaveBeenCalledWith(expect.any(Blob), 'a.docx')

      confirmSpy.mockClear()
      await act(async () => {
        getButton(container, 'Dùng cả ảnh').click()
      })
      expect(confirmSpy).not.toHaveBeenCalled()
      expect(container.querySelector('section.card.merged')).toBeNull()

      // 2) Clean report -> bulk edit marks dirty -> undo restores clean state
      localStorage.setItem(CORRECTIONS_STORAGE_KEY, JSON.stringify([{ from: 'Hinh sự', to: 'Hình sự' }]))
      await act(async () => {
        getButton(container, 'Lấy bảng ra Excel').click()
      })
      await act(async () => {
        getButton(container, 'Xem').click()
      })
      const reviewDialog = container.querySelector('dialog.review-dialog') as HTMLDialogElement
      await act(async () => {
        getButton(reviewDialog, 'Sửa 1 ô đã chọn').click()
      })
      expect(container.textContent).toContain('Đã sửa 1 ô')

      await act(async () => {
        ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
      })
      await act(async () => {
        getButton(container, 'Xong').click()
      })
      expect(confirmSpy).toHaveBeenCalledTimes(1)
      expect(container.querySelector('section.card.merged')).toBeTruthy()

      await act(async () => {
        getButton(container, 'Hủy').click()
      })
      await act(async () => {
        getButton(container, 'Hoàn tác').click()
      })

      confirmSpy.mockClear()
      await act(async () => {
        ;(container.querySelector('button[aria-label="Chỉnh góc a.png"]') as HTMLButtonElement).click()
      })
      await act(async () => {
        getButton(container, 'Xong').click()
      })
      expect(confirmSpy).not.toHaveBeenCalled()
      expect(container.querySelector('section.card.merged')).toBeNull()
    } finally {
      if (prevConfirm) Object.defineProperty(window, 'confirm', prevConfirm)
      else Reflect.deleteProperty(window, 'confirm')
    }
  })
})
