// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import App from '../App'
import type { Item } from '../docx/parseDocx'
import type { Sheet } from '../excel/xlsx'
import { acceptOf } from '../extract'
import type { ReadPagesResult } from '../pdf/parsePdf'
import { HOME_EXTS } from '../tasks'

const mocks = vi.hoisted(() => ({
  readDocxItems: vi.fn<(data: ArrayBuffer) => Promise<Item[]>>(),
  readXlsx: vi.fn(),
  sheetsToXlsx: vi.fn<(sheets: Sheet[]) => Promise<Blob>>(),
  readPdfPages: vi.fn<(data: ArrayBuffer, fileName?: string, opts?: unknown) => Promise<ReadPagesResult>>(),
  download: vi.fn<(blob: Blob, name: string) => void>(),
}))

vi.mock('../docx/parseDocx', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../docx/parseDocx')>()
  return { ...actual, readDocxItems: mocks.readDocxItems }
})

vi.mock('../excel/xlsx', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../excel/xlsx')>()
  return { ...actual, readXlsx: mocks.readXlsx, sheetsToXlsx: mocks.sheetsToXlsx }
})

vi.mock('../pdf/parsePdf', () => ({
  readPdfPages: mocks.readPdfPages,
}))

vi.mock('../download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../download')>()
  return { ...actual, download: mocks.download }
})

vi.mock('../google/sheets', () => ({
  googleConfigured: () => false,
  pushToGoogleSheet: vi.fn(),
}))

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

async function setInputValue(el: HTMLInputElement, value: string) {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set
  await act(async () => {
    setter?.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

/** Several short waits: on a busy machine one long timer can fire before the work it waits for. */
async function pause() {
  for (let i = 0; i < 5; i++) await new Promise((r) => setTimeout(r, 4))
}

async function flush() {
  await act(async () => {
    await pause()
  })
}

async function chooseFiles(input: HTMLInputElement, files: File[]) {
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
  })
}

async function pickSearch(container: HTMLElement) {
  const job = Array.from(container.querySelectorAll<HTMLButtonElement>('.task-list button')).find(
    (b) => b.querySelector('.task-label')?.textContent === 'Tìm hồ sơ',
  )
  await act(async () => job!.click())
  await flush()
}

/** Give files to the home screen, then open the search with them. */
async function openSearch(container: HTMLElement, files: File[]) {
  await chooseFiles(container.querySelector(`input[accept="${acceptOf(HOME_EXTS)}"]`) as HTMLInputElement, files)
  await pickSearch(container)
}

async function dropEntry(panel: HTMLElement, entry: unknown) {
  await act(async () => {
    const ev = new Event('drop', { bubbles: true, cancelable: true })
    Object.defineProperty(ev, 'dataTransfer', {
      value: { files: [], items: [{ kind: 'file', webkitGetAsEntry: () => entry }] },
    })
    panel.querySelector('.drop')!.dispatchEvent(ev)
  })
  await flush()
}

function makeTableItems(rows: string[][]): Item[] {
  return [{ kind: 't', rows, spanRows: new Set() }]
}

function getActivePanel(container: HTMLElement): HTMLElement {
  const panels = Array.from(container.querySelectorAll('main > div')).filter(
    (el): el is HTMLElement => el instanceof HTMLElement && !el.hidden,
  )
  return panels[0] ?? container
}

describe('SearchTab (S2)', () => {
  let container: HTMLDivElement
  let root: Root

  beforeEach(async () => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    localStorage.clear()
    mocks.readDocxItems.mockReset()
    mocks.readXlsx.mockReset()
    mocks.sheetsToXlsx.mockReset()
    mocks.sheetsToXlsx.mockResolvedValue(new Blob(['xlsx']))
    mocks.readPdfPages.mockReset()
    mocks.download.mockReset()

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })
  })

  afterEach(() => {
    act(() => {
      root.unmount()
    })
    container.remove()
  })

  it('offers "Tìm hồ sơ" for a dropped folder with multi-batch readEntries, skips temp/unsupported/duplicates, focuses search, highlights, and expands rows', async () => {
    const makeFileEntry = (name: string, content = 'x', lastModified = 10) => {
      const f = new File([content], name, { lastModified })
      return { isFile: true, isDirectory: false, name, file: (cb: (file: File) => void) => cb(f) }
    }
    let batch = 0
    const dirEntry = {
      isFile: false,
      isDirectory: true,
      name: 'ho-so',
      createReader: () => ({
        readEntries: (cb: (entries: unknown[]) => void) => {
          if (batch === 0) {
            batch++
            cb([makeFileEntry('a.docx'), makeFileEntry('~$temp.docx')])
          } else if (batch === 1) {
            batch++
            cb([makeFileEntry('note.txt'), makeFileEntry('b.docx')])
          } else {
            cb([])
          }
        },
      }),
    }

    mocks.readDocxItems
      .mockResolvedValueOnce(
        makeTableItems([
          ['STT', 'Số thụ lý', 'Đương sự', 'Ghi chú'],
          ['1', '123/2026/TLST-DS', 'Nguyễn Văn Giả', 'Chi tiết mở rộng'],
        ]),
      )
      .mockResolvedValueOnce(
        makeTableItems([
          ['STT', 'Số thụ lý', 'Đương sự'],
          ['1', '456/2026/TLST-HS', 'Trần Thị Mẫu'],
        ]),
      )

    await dropEntry(getActivePanel(container), dirEntry)
    expect(container.textContent).toContain('Đã bỏ qua 2 file.')
    const jobs = Array.from(container.querySelectorAll('.task-list .task-label')).map((b) => b.textContent?.trim())
    expect(jobs).toEqual([
      'Chuyển sang Excel', 'Chỉnh định dạng Word', 'Chuyển sang PDF', 'Chuyển sang Markdown', 'So sánh hai danh sách', 'So sánh hai kỳ báo cáo', 'Tìm hồ sơ',
    ])

    // Dropping the same folder again on the home screen adds nothing
    batch = 0
    await dropEntry(getActivePanel(container), dirEntry)
    expect(container.querySelectorAll('.home-files li')).toHaveLength(2)

    await pickSearch(container)
    expect(container.textContent).toContain('Tìm hồ sơ trong nhiều file')
    const searchInput = container.querySelector('input.search-input') as HTMLInputElement
    expect(document.activeElement).toBe(searchInput)

    // Dropping it on the search tool skips temp, unsupported and duplicate files
    batch = 0
    await dropEntry(getActivePanel(container), dirEntry)
    expect(container.textContent).toContain('Đã bỏ qua 2 file không hỗ trợ hoặc file ẩn.')
    expect(container.textContent).toContain('Đã bỏ qua 2 file trùng.')

    // Search unfolded text
    await setInputValue(searchInput, 'nguyen van gia')
    expect(container.textContent).toContain('1 kết quả trong 1 file')
    expect(Array.from(container.querySelectorAll('mark.search-mark')).map((m) => m.textContent)).toEqual([
      'Nguyễn',
      'Văn',
      'Giả',
    ])

    // Expand hit to see full row
    const toggle = container.querySelector('button.search-hit-toggle') as HTMLButtonElement
    expect(toggle.getAttribute('aria-expanded')).toBe('false')
    await act(async () => toggle.click())
    expect(toggle.getAttribute('aria-expanded')).toBe('true')
    expect(container.querySelector('.search-expanded')?.textContent).toContain('Chi tiết mở rộng')

    // Empty result message
    await setInputValue(searchInput, 'khong-ton-tai-9999')
    expect(container.textContent).toContain('Không thấy. Thử gõ ít chữ hơn hoặc chỉ gõ số thụ lý.')
    expect(localStorage.length).toBe(0)
  })

  it('caps concurrent reads at 2, supports Stop, and isolates unreadable files', async () => {
    let active = 0
    let maxActive = 0
    const resolvers: (() => void)[] = []

    mocks.readDocxItems.mockImplementation(
      () =>
        new Promise<Item[]>((resolve, reject) => {
          active++
          maxActive = Math.max(maxActive, active)
          const idx = resolvers.length
          resolvers.push(() => {
            active--
            if (idx === 1) reject(new Error('File hỏng'))
            else resolve(makeTableItems([['STT', 'Tên'], ['1', 'An']]))
          })
        }),
    )

    const folderInput = () => getActivePanel(container).querySelector('input[type="file"][webkitdirectory]') as HTMLInputElement
    await chooseFiles(folderInput(), ['1.docx', '2.docx', '3.docx', '4.docx'].map((name) => new File(['x'], name)))
    await pickSearch(container)

    expect(maxActive).toBe(2)
    expect(container.textContent).toContain('Đã đọc 0/4 file')

    // Resolve first two -> file 2 fails without blocking; stop before file 4 completes
    await act(async () => {
      resolvers[0]()
      resolvers[1]()
      await pause()
    })
    expect(container.textContent).toContain('Đã đọc 2/4 file')
    expect(container.textContent).toContain('1 file không đọc được')

    await act(async () => {
      getButton(container, 'Dừng').click()
      resolvers[2]?.()
      resolvers[3]?.()
      await pause()
    })
    expect(container.querySelector('.search-progress')).toBeNull()

    // The tool's own folder picker still adds files
    await chooseFiles(folderInput(), [new File(['x'], '5.docx')])
    await flush()
    expect(container.textContent).toContain('Đã đọc 0/1 file')
  })

  it('defers OCR for scan PDFs, reminds on empty search, and runs sequential OCR when requested', async () => {
    mocks.readPdfPages.mockResolvedValueOnce({
      pages: [{ width: 595, height: 842, items: [], hLines: [], vLines: [] }],
      pagesUnread: 2,
    })

    await openSearch(container, [new File(['pdf'], 'scan.pdf')])

    expect(mocks.readPdfPages).toHaveBeenCalledWith(expect.any(ArrayBuffer), 'scan.pdf', { ocr: false })
    expect(container.textContent).toContain('1 file scan chưa đọc')

    const searchInput = container.querySelector('input.search-input') as HTMLInputElement
    await setInputValue(searchInput, '9001')
    expect(container.textContent).toContain('Không thấy. Thử gõ ít chữ hơn hoặc chỉ gõ số thụ lý.')
    expect(container.textContent).toContain('1 file scan chưa đọc')

    mocks.readPdfPages.mockResolvedValueOnce({
      pages: [
        {
          width: 595,
          height: 842,
          items: [{ str: 'Hồ sơ 9001', x: 50, y: 100, w: 90, h: 12, bold: false }],
          hLines: [],
          vLines: [],
        },
      ],
      ocr: { pagesOcred: 1, avgConfidence: 88 },
    })

    await act(async () => {
      getButton(container, 'Đọc bản scan (chậm)').click()
    })
    await flush()

    expect(mocks.readPdfPages).toHaveBeenLastCalledWith(
      expect.any(ArrayBuffer),
      'scan.pdf',
      expect.objectContaining({ ocr: true }),
    )
    expect(container.textContent).not.toContain('file scan chưa đọc')
    expect(container.textContent).toContain('1 kết quả trong 1 file')
  })

  it('caps display at 200 hits, exports all hits to Excel, and clears everything', async () => {
    const rows = [['STT', 'Số thụ lý', 'Đương sự']]
    for (let i = 1; i <= 205; i++) {
      rows.push([String(i), `${i}/2026/TLST-DS`, 'Phạm Văn Chung'])
    }
    mocks.readDocxItems.mockResolvedValueOnce(makeTableItems(rows))

    await openSearch(container, [new File(['x'], 'lon.docx')])

    const searchInput = container.querySelector('input.search-input') as HTMLInputElement
    await setInputValue(searchInput, 'chung')

    expect(container.textContent).toContain('205 kết quả trong 1 file')
    expect(container.textContent).toContain('Đang hiện 200 kết quả đầu trong tổng số 205 kết quả')
    expect(container.querySelectorAll('li.search-hit')).toHaveLength(200)

    const exportBtn = getButton(container, 'Tải Excel')
    expect(exportBtn.classList.contains('primary')).toBe(true)
    await act(async () => {
      exportBtn.click()
    })
    await flush()

    expect(mocks.sheetsToXlsx).toHaveBeenCalledTimes(1)
    const exportedSheet = mocks.sheetsToXlsx.mock.calls[0][0][0]
    expect(exportedSheet.rows).toHaveLength(206)
    expect(mocks.download).toHaveBeenCalledWith(expect.any(Blob), 'ket-qua-tim-kiem.xlsx')

    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(container.querySelector('input.search-input')).toBeNull()
    expect(localStorage.length).toBe(0)
  })
})
