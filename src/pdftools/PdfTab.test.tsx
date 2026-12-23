// @vitest-environment happy-dom
import { PDFDocument } from '@cantoo/pdf-lib'
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { PASSWORD_ERROR } from './pages'
import { PdfTab } from './PdfTab'

interface Deferred<T> {
  promise: Promise<T>
  resolve: (value: T) => void
  reject: (err: unknown) => void
}

function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void
  let reject!: (err: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

const mocks = vi.hoisted(() => ({
  xlsxToDocx: vi.fn(),
  renderWord: vi.fn(),
  printWord: vi.fn(),
  download: vi.fn<(blob: Blob, name: string) => void>(),
  getDocument: vi.fn(),
  workerSrc: '',
}))

vi.mock('../excel/xlsxToDocx', () => ({ xlsxToDocx: mocks.xlsxToDocx }))
vi.mock('./wordPrint', () => ({ renderWord: mocks.renderWord, printWord: mocks.printWord }))

vi.mock('../download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../download')>()
  return {
    ...actual,
    download: mocks.download,
  }
})

vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url', () => ({
  default: 'mock-pdf-worker.mjs',
}))

vi.mock('pdfjs-dist', () => ({
  GlobalWorkerOptions: {
    get workerSrc() {
      return mocks.workerSrc
    },
    set workerSrc(v: string) {
      mocks.workerSrc = v
    },
  },
  getDocument: mocks.getDocument,
}))

async function makePdfFile(name: string, sizes: Array<[number, number]>): Promise<File> {
  const doc = await PDFDocument.create()
  for (const [w, h] of sizes) doc.addPage([w, h])
  const bytes = await doc.save()
  return new File([bytes], name, { type: 'application/pdf' })
}

async function selectFiles(container: HTMLElement, files: File[]) {
  const input = container.querySelector('input[type="file"]') as HTMLInputElement
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await new Promise((r) => setTimeout(r, 20))
  })
}

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

async function flushTimers(ms = 20) {
  await act(async () => {
    await new Promise((r) => setTimeout(r, ms))
  })
}

function makeMockDoc(numPages: number, onRender?: (pageNum: number) => Promise<void>) {
  const destroy = vi.fn().mockResolvedValue(undefined)
  const cleanup = vi.fn().mockResolvedValue(undefined)
  return {
    destroy,
    cleanup,
    doc: {
      numPages,
      cleanup,
      destroy,
      getPage: vi.fn(async (pageNum: number) => ({
        getViewport: ({ scale }: { scale: number }) => ({ width: 400 * scale, height: 600 * scale }),
        render: () => ({ promise: onRender ? onRender(pageNum) : Promise.resolve() }),
        cleanup: vi.fn(),
      })),
    },
  }
}

describe('PdfTab', () => {
  let container: HTMLDivElement
  let root: Root
  let getContextSpy: ReturnType<typeof vi.spyOn>
  let toDataURLSpy: ReturnType<typeof vi.spyOn>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    mocks.download.mockReset()
    mocks.xlsxToDocx.mockReset()
    mocks.renderWord.mockReset()
    mocks.printWord.mockReset()
    mocks.getDocument.mockReset()
    mocks.workerSrc = ''

    getContextSpy = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      fillStyle: '#fff',
      fillRect: vi.fn(),
    } as unknown as CanvasRenderingContext2D)
    toDataURLSpy = vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/jpeg;base64,AA==')

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    act(() => {
      root.render(<PdfTab />)
    })
  })

  afterEach(() => {
    act(() => {
      root.unmount()
    })
    container.remove()
    getContextSpy.mockRestore()
    toDataURLSpy.mockRestore()
  })

  it('keeps PDF page order and selection across the Word switch', async () => {
    const { doc, destroy } = makeMockDoc(2)
    mocks.getDocument.mockReturnValue({ promise: Promise.resolve(doc), destroy })
    await selectFiles(container, [await makePdfFile('test.pdf', [[200, 300], [300, 200]])])
    await flushTimers()
    act(() => container.querySelector<HTMLInputElement>('.pdf-page input')!.click())
    act(() => container.querySelector<HTMLButtonElement>('[aria-label="Đưa trang 1 sang phải"]')!.click())
    act(() => getButton(container, 'Word, Excel sang PDF').click())
    expect(container.querySelector('input')?.accept).toBe('.docx,.xlsx')
    act(() => getButton(container, 'Tìm được chữ').click())
    expect(container.textContent).toContain('Làm PDF scan tìm được chữ')
    act(() => getButton(container, 'Tách, gộp trang').click())
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(2)
    expect(container.querySelector('.pdf-page.selected')?.textContent).toContain('Trang 2')
  })

  it('previews and downloads the same converted Word file', async () => {
    const blob = new Blob(['Bảng'])
    mocks.xlsxToDocx.mockResolvedValueOnce({ blob, notes: ['Một dòng ẩn'] })
    mocks.renderWord.mockResolvedValueOnce({ width: 800, note: 'Ghi chú in' })
    act(() => getButton(container, 'Word, Excel sang PDF').click())
    await selectFiles(container, [new File(['a'], 'Bang.01.XLSX')])
    const [file] = mocks.renderWord.mock.calls[0]
    expect(file.name).toBe('Bang.01.docx')
    expect(await file.text()).toBe('Bảng')
    expect(container.textContent).toContain('Một dòng ẩn Ghi chú in')
    act(() => getButton(container, 'Tải Word').click())
    expect(mocks.download.mock.calls[0][0]).toBe(blob)
    expect(mocks.download.mock.calls[0][1]).toBe(file.name)
  })

  it('ignores conversion after switching files and explains legacy xls', async () => {
    const first = deferred<{ blob: Blob, notes: string[] }>()
    mocks.xlsxToDocx.mockReturnValueOnce(first.promise)
    act(() => getButton(container, 'Word, Excel sang PDF').click())
    await selectFiles(container, [new File(['a'], 'a.xlsx')])
    expect(mocks.xlsxToDocx).toHaveBeenCalledOnce()
    await selectFiles(container, [new File(['b'], 'b.xls')])
    first.resolve({ blob: new Blob(), notes: [] })
    await flushTimers()
    expect(container.querySelector('[role=alert]')?.textContent).toContain('Hãy lưu thành .xlsx trong Excel')
    expect(mocks.renderWord).not.toHaveBeenCalled()
    expect(container.textContent).not.toContain('Tải Word')
  })

  it('prints the same iframe as the Word preview', async () => {
    mocks.renderWord.mockResolvedValueOnce({ width: 800, note: 'Bỏ qua ảnh đầu trang' })
    act(() => getButton(container, 'Word, Excel sang PDF').click())
    await selectFiles(container, [new File(['a'], 'a.docx')])
    const iframe = container.querySelector('iframe')
    expect(iframe).toBe(mocks.renderWord.mock.calls[0][1])
    expect(container.textContent).toContain('Bỏ qua ảnh đầu trang')
    act(() => getButton(container, 'Lưu thành PDF').click())
    expect(mocks.printWord).toHaveBeenCalledWith(iframe, 'a.docx')
  })

  it('ignores a late Word result after replacing the document', async () => {
    const first = deferred<{ width: number; note: string }>()
    mocks.renderWord.mockReturnValueOnce(first.promise).mockRejectedValueOnce(new Error('File mới bị hỏng'))
    act(() => getButton(container, 'Word, Excel sang PDF').click())
    await selectFiles(container, [new File(['a'], 'a.docx')])
    expect(container.querySelector('iframe')?.getAttribute('sandbox')).toBe('allow-same-origin allow-modals')
    await selectFiles(container, [new File(['b'], 'b.docx')])
    expect(mocks.renderWord.mock.calls[0][2].aborted).toBe(true)
    await act(async () => first.resolve({ width: 800, note: 'File cũ' }))
    expect(container.textContent).toContain('File mới bị hỏng')
    expect(container.textContent).not.toContain('File cũ')
    expect(container.querySelector('iframe')).toBeNull()
  })

  it('keeps processing valid PDFs when mixed with invalid, corrupt, or password-protected files', async () => {
    const valid = await makePdfFile('hop-le.pdf', [
      [200, 300],
      [250, 350],
    ])
    const locked = new File(['locked'], 'khoa.pdf', { type: 'application/pdf' })
    const bad = new File(['bad'], 'hong.pdf', { type: 'application/pdf' })
    const txt = new File(['note'], 'ghichu.txt', { type: 'text/plain' })
    const mockValid = makeMockDoc(2)

    mocks.getDocument
      .mockImplementationOnce(() => ({ promise: Promise.reject(Object.assign(new Error('pw'), { name: 'PasswordException' })), destroy: vi.fn() }))
      .mockImplementationOnce(() => ({ promise: Promise.reject(new Error('bad pdf')), destroy: vi.fn() }))
      .mockImplementationOnce(() => ({ promise: Promise.resolve(mockValid.doc), destroy: mockValid.destroy }))

    await selectFiles(container, [txt, locked, bad, valid])
    await flushTimers()

    const errorTexts = Array.from(container.querySelectorAll('.error')).map((el) => el.textContent ?? '')
    expect(errorTexts.some((t) => t.includes('ghichu.txt'))).toBe(true)
    expect(errorTexts.some((t) => t.includes('khoa.pdf') && t.includes(PASSWORD_ERROR))).toBe(true)
    expect(errorTexts.some((t) => t.includes('hong.pdf'))).toBe(true)
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(2)
    expect(mocks.workerSrc).toBe('mock-pdf-worker.mjs')
    expect(mockValid.destroy).toHaveBeenCalledTimes(1)
  })

  it('copies bytes for pdfjs, rotates thumbnails with CSS, reorders, selects ranges, splits, and exports PDF', async () => {
    const file = await makePdfFile('tai-lieu.pdf', [
      [200, 300],
      [320, 420],
      [440, 540],
    ])
    const mockDoc = makeMockDoc(3)
    mocks.getDocument.mockImplementation(({ data }: { data: Uint8Array }) => {
      // Simulate pdfjs mutating/detaching the buffer it receives.
      data.fill(0)
      return { promise: Promise.resolve(mockDoc.doc), destroy: mockDoc.destroy }
    })

    await selectFiles(container, [file])
    await flushTimers()

    expect(container.querySelectorAll('.pdf-page')).toHaveLength(3)

    // Rotate page 1 by 90 degrees via CSS
    const rotate1 = container.querySelector('button[aria-label="Xoay trang 1 90 độ"]') as HTMLButtonElement
    await act(async () => {
      rotate1.click()
    })
    const firstThumb = container.querySelector('.pdf-page img.pdf-thumb') as HTMLImageElement
    expect(firstThumb.style.transform).toBe('rotate(90deg)')

    // Move page 1 right so order becomes [page2, page1(90), page3]
    const moveRight1 = container.querySelector('button[aria-label="Đưa trang 1 sang phải"]') as HTMLButtonElement
    await act(async () => {
      moveRight1.click()
    })

    // Select range "2-" (pages 2 and 3 in current order: [page1(90), page3])
    const rangeInput = container.querySelector('input[aria-label="Khoảng trang cần chọn"]') as HTMLInputElement
    await act(async () => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set
      setter?.call(rangeInput, '2-')
      rangeInput.dispatchEvent(new Event('input', { bubbles: true }))
    })
    await act(async () => {
      getButton(container, 'Chọn').click()
    })

    // Split selected pages
    await act(async () => {
      getButton(container, 'Tách trang đã chọn').click()
      await new Promise((r) => setTimeout(r, 30))
    })

    expect(mocks.download).toHaveBeenCalledTimes(1)
    const [splitBlob, splitName] = mocks.download.mock.calls[0]
    expect(splitName).toBe('tai-lieu (tách 2 trang).pdf')
    const splitDoc = await PDFDocument.load(await splitBlob.arrayBuffer())
    expect(splitDoc.getPages().map((p) => [p.getWidth(), p.getHeight(), p.getRotation().angle])).toEqual([
      [200, 300, 90],
      [440, 540, 0],
    ])

    // Export all remaining pages
    await act(async () => {
      getButton(container, 'Tải PDF').click()
      await new Promise((r) => setTimeout(r, 30))
    })
    expect(mocks.download).toHaveBeenCalledTimes(2)
    expect(mocks.download.mock.calls[1][1]).toBe('tai-lieu.pdf')

    // Delete selected pages and then clear all
    await act(async () => {
      getButton(container, 'Xóa trang đã chọn').click()
    })
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(1)

    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(0)
  })

  it('ignores late thumbnail renders and destroys pdfjs document when cleared or unmounted', async () => {
    const file = await makePdfFile('cham.pdf', [
      [200, 300],
      [200, 300],
    ])
    const page1Render = deferred<void>()
    const mockDoc = makeMockDoc(2, (pageNum) => (pageNum === 1 ? page1Render.promise : Promise.resolve()))
    mocks.getDocument.mockImplementation(() => ({
      promise: Promise.resolve(mockDoc.doc),
      destroy: mockDoc.destroy,
    }))

    await selectFiles(container, [file])
    await flushTimers()
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(2)

    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    await act(async () => {
      page1Render.resolve()
      await new Promise((r) => setTimeout(r, 20))
    })

    expect(mockDoc.destroy).toHaveBeenCalled()
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(0)
  })

  it('keeps queued/opening PDF source when deleting all pages of an earlier PDF', async () => {
    const fileA = await makePdfFile('A.pdf', [[200, 300]])
    const fileB = await makePdfFile('B.pdf', [[250, 350]])
    const docA = makeMockDoc(1)
    const docB = makeMockDoc(1)
    const openB = deferred<typeof docB.doc>()

    mocks.getDocument
      .mockImplementationOnce(() => ({ promise: Promise.resolve(docA.doc), destroy: docA.destroy }))
      .mockImplementationOnce(() => ({ promise: openB.promise, destroy: docB.destroy }))

    await selectFiles(container, [fileA, fileB])
    await flushTimers()

    // A's page is in the grid while B is still opening (no pages in the grid yet)
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(1)
    expect(container.querySelector('.pdf-page-name')?.textContent).toBe('A.pdf')

    // Delete A's only page before B finishes opening
    const removeA = container.querySelector('button[aria-label="Xóa trang 1"]') as HTMLButtonElement
    await act(async () => {
      removeA.click()
    })
    expect(container.querySelectorAll('.pdf-page')).toHaveLength(0)

    // Finish opening B — B must not have been pruned silently
    await act(async () => {
      openB.resolve(docB.doc)
      await new Promise((r) => setTimeout(r, 30))
    })

    expect(container.querySelectorAll('.pdf-page')).toHaveLength(1)
    expect(container.querySelector('.pdf-page-name')?.textContent).toBe('B.pdf')

    // Export B to confirm its backing buffer was preserved
    await act(async () => {
      getButton(container, 'Tải PDF').click()
      await new Promise((r) => setTimeout(r, 30))
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    expect(mocks.download.mock.calls[0][1]).toBe('B.pdf')
  })
})
