// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import App from '../App'
import { acceptOf, type DocResult } from '../extract'
import { ImageTab } from '../image/ImageTab'
import { HOME_EXTS } from '../tasks'
import { CORRECTIONS_STORAGE_KEY } from './corrections'
import { createFakeIdb, type FakeIdbController } from './fakeIdb'
import {
  formatSessionDateTime,
  SESSION_DB_NAME,
  SESSION_PREF_KEY,
  SESSION_RECORD_KEY,
  SESSION_SCHEMA_VERSION,
  SESSION_STORE_NAME,
  SESSION_TTL_MS,
} from './sessionStore'

const mocks = vi.hoisted(() => ({
  readDocument: vi.fn<(file: File, allowed?: string[], opts?: unknown) => Promise<DocResult>>(),
  imagesToSections: vi.fn<() => Promise<DocResult>>(),
  decodeImage: vi.fn<() => Promise<ImageBitmap>>(),
  download: vi.fn(),
  cropCellBoxes: vi.fn<() => Promise<string[]>>(),
}))

vi.mock('../download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../download')>()
  return { ...actual, download: mocks.download }
})

vi.mock('../extract', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../extract')>()
  return { ...actual, readDocument: mocks.readDocument }
})

vi.mock('../image/decodeImage', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../image/decodeImage')>()
  return { ...actual, decodeImage: mocks.decodeImage }
})

vi.mock('../image/imagesToSections', () => ({
  imagesToSections: mocks.imagesToSections,
}))

vi.mock('./cellCrop', () => ({
  cropCellBoxes: mocks.cropCellBoxes,
}))

vi.mock('../google/sheets', () => ({
  googleConfigured: () => false,
  pushToGoogleSheet: vi.fn(),
}))

const box = [{ page: 0, x: 5, y: 5, w: 40, h: 16 }]

function makeOcrDoc(): DocResult {
  return {
    sections: [
      {
        title: 'I. Hình sự',
        tables: [
          [
            ['STT', 'Số thụ lý', 'Loại án', 'Ghi chú'],
            ['1', '01/2026/TLST-HS', 'Hinh sự', 'Loại Hinh sự sơ thẩm'],
            ['2', '02/2026/TLST-HS', 'Hinh sự', 'Bình thường'],
            ['3', '03/2026/TLST-HS', 'Án Hinh sự', 'Phúc thẩm'],
          ],
        ],
        confs: [
          [
            [],
            [undefined, { conf: 90, src: box }, { conf: 50, src: box }, { conf: 60, src: box }],
            [undefined, { conf: 90, src: box }, { conf: 55, src: box }, { conf: 90, src: box }],
            [undefined, { conf: 90, src: box }, { conf: 55, src: box }, { conf: 90, src: box }],
          ],
        ],
      },
    ],
    info: { judge: 'Nguyễn Văn Giả' },
    ocr: { pagesOcred: 1, avgConfidence: 60 },
  }
}

function makeJudgeScan(): DocResult {
  const [section] = makeOcrDoc().sections
  const [head, ...rows] = section.tables[0]
  return {
    ...makeOcrDoc(),
    info: {},
    sections: [{ ...section, tables: [[[...head, 'THẨM PHÁN'], ...rows.map((r, i) => [...r, i < 2 ? 'Lê Vãn Mẩu' : 'Trần Thị Thử'])]] }],
  }
}

function getButton(root: ParentNode, text: string): HTMLButtonElement {
  const btn = Array.from(root.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

async function setInputValue(el: HTMLInputElement | HTMLTextAreaElement, value: string) {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set
  await act(async () => {
    setter?.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

async function selectFiles(input: HTMLInputElement, files: File[]) {
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await Promise.resolve()
    await Promise.resolve()
  })
}

/** Give files to the home screen, then open the Excel job with them. */
async function openConvert(container: HTMLElement, files: File[]) {
  await selectFiles(container.querySelector(`input[accept="${acceptOf(HOME_EXTS)}"]`) as HTMLInputElement, files)
  const job = Array.from(container.querySelectorAll<HTMLButtonElement>('.task-list button')).find(
    (b) => b.querySelector('.task-label')?.textContent === 'Chuyển sang Excel',
  )
  await act(async () => job!.click())
  await act(async () => {
    if (vi.isFakeTimers()) vi.advanceTimersByTime(0)
    else await new Promise((r) => setTimeout(r, 0))
    await flushAsync()
  })
}

function fireBeforeUnload(): boolean {
  const ev = new Event('beforeunload', { cancelable: true })
  window.dispatchEvent(ev)
  return ev.defaultPrevented
}

async function flushAsync() {
  for (let i = 0; i < 6; i++) {
    await Promise.resolve()
  }
}

describe('X1 session persistence and X2 corrections UI', () => {
  let container: HTMLDivElement
  let root: Root
  let fakeIdb: FakeIdbController
  let origIdb: IDBFactory | undefined
  let confirmSpy: ReturnType<typeof vi.fn<() => boolean>>

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    localStorage.clear()
    fakeIdb = createFakeIdb()
    origIdb = globalThis.indexedDB
    Object.defineProperty(globalThis, 'indexedDB', {
      value: fakeIdb.factory,
      configurable: true,
      writable: true,
    })
    mocks.readDocument.mockReset()
    mocks.imagesToSections.mockReset()
    mocks.decodeImage.mockReset()
    mocks.download.mockReset()
    mocks.cropCellBoxes.mockReset()
    mocks.cropCellBoxes.mockResolvedValue([])
    confirmSpy = vi.fn().mockReturnValue(true)
    Object.defineProperty(window, 'confirm', { value: confirmSpy, configurable: true, writable: true })

    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    vi.useRealTimers()
    act(() => {
      root.unmount()
    })
    container.remove()
    Object.defineProperty(globalThis, 'indexedDB', {
      value: origIdb,
      configurable: true,
      writable: true,
    })
  })

  it('X1: defaults off, debounces 800ms, coordinates beforeunload, clears on uncheck and clear-all, and reports quota error', async () => {
    vi.useFakeTimers()
    act(() => {
      root.render(<App />)
    })
    await act(async () => {
      await flushAsync()
    })

    mocks.readDocument.mockResolvedValueOnce(makeOcrDoc())
    await openConvert(container, [new File(['pdf'], 'secret-case.pdf', { type: 'application/pdf' })])

    // Default off with warning copy
    const toggle = Array.from(container.querySelectorAll('.session-bar input[type="checkbox"]'))[0] as HTMLInputElement
    expect(toggle.checked).toBe(false)
    expect(container.textContent).toContain('Dữ liệu chỉ nằm trong trình duyệt này, tự xóa sau 7 ngày. Đừng bật trên máy dùng chung.')
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)

    // Enable saving -> waits 800ms before persisting
    await act(async () => {
      toggle.click()
    })
    expect(localStorage.getItem(SESSION_PREF_KEY)).toBe('1')
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)

    await act(async () => {
      vi.advanceTimersByTime(800)
      await flushAsync()
    })
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(true)
    expect(container.textContent).toMatch(/Đã lưu lúc \d{2}:\d{2}/)

    // Edit a cell -> beforeunload warns during 800ms debounce, clears after save completes
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:2"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, 'Hình sự')
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)

    await act(async () => {
      vi.advanceTimersByTime(799)
      await flushAsync()
    })
    expect(fireBeforeUnload()).toBe(true)

    await act(async () => {
      vi.advanceTimersByTime(1)
      await flushAsync()
    })
    expect(fireBeforeUnload()).toBe(false)

    // QuotaExceededError reports error and treats edits as NOT saved (beforeunload warns)
    const quotaErr = new Error('full')
    quotaErr.name = 'QuotaExceededError'
    fakeIdb.failPutError = quotaErr
    const cell2 = container.querySelector('td.editable[data-cell-key="1. Hình sự:4:2"]') as HTMLTableCellElement
    await act(async () => {
      cell2.click()
    })
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, 'Hình sự')
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    await act(async () => {
      vi.advanceTimersByTime(800)
      await flushAsync()
    })
    expect(container.querySelector('.session-bar [role="alert"]')?.textContent).toContain('đầy')
    expect(fireBeforeUnload()).toBe(true)

    // Unchecking deletes saved data immediately
    fakeIdb.failPutError = null
    await act(async () => {
      toggle.click()
      await flushAsync()
    })
    expect(localStorage.getItem(SESSION_PREF_KEY)).toBeNull()
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)

    // Re-enable, save, then "Xóa tất cả" deletes session too
    await act(async () => {
      toggle.click()
      vi.advanceTimersByTime(800)
      await flushAsync()
    })
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(true)
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
      await flushAsync()
    })
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)
  })

  it('X1: prompts reopen without showing filenames, handles expired/replace/keep, and stops on other-tab conflict', async () => {
    const savedAt = Date.now() - 60_000
    fakeIdb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, {
      version: SESSION_SCHEMA_VERSION,
      token: 'tab-old',
      savedAt,
      files: [
        {
          id: 1,
          name: 'mat-khau-bi-mat.pdf',
          sections: makeOcrDoc().sections,
          info: { judge: 'Nguyễn Văn Giả' },
        },
      ],
    })

    act(() => {
      root.render(<App />)
    })
    await act(async () => {
      await flushAsync()
    })

    // Shows banner without filename and does NOT auto-open
    const banner = container.querySelector('.session-banner') as HTMLElement
    expect(banner.textContent).toContain(`Phiên làm việc lúc ${formatSessionDateTime(savedAt)}, 1 file`)
    expect(container.textContent).not.toContain('mat-khau-bi-mat.pdf')
    expect(container.querySelector('section.card.merged')).toBeNull()

    // Dropping a new file while pending asks keep vs replace and does NOT overwrite IDB
    vi.useFakeTimers()
    localStorage.setItem(SESSION_PREF_KEY, '1')
    mocks.readDocument.mockResolvedValueOnce(makeOcrDoc())
    await openConvert(container, [new File(['new'], 'moi.pdf', { type: 'application/pdf' })])
    await act(async () => {
      vi.advanceTimersByTime(1000)
      await flushAsync()
    })
    expect(container.querySelector('.session-banner')?.textContent).toContain('Giữ phiên cũ hay thay bằng phiên mới?')
    expect(
      (fakeIdb.getRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY) as { token: string }).token,
    ).toBe('tab-old')

    // Keep old session preserves IDB and stops auto-save
    await act(async () => {
      getButton(container, 'Giữ phiên cũ').click()
      vi.advanceTimersByTime(1000)
      await flushAsync()
    })
    expect(
      (fakeIdb.getRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY) as { token: string }).token,
    ).toBe('tab-old')
    expect(container.textContent).toContain('Đang giữ phiên cũ nên phiên này không tự lưu.')

    // Unmount and test "Mở lại"
    act(() => {
      root.unmount()
    })
    vi.useRealTimers()
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })
    await act(async () => {
      await flushAsync()
    })
    await act(async () => {
      getButton(container, 'Mở lại').click()
      await flushAsync()
    })
    expect(container.querySelector('section.card.merged')).toBeTruthy()
    expect(container.textContent).toContain('mat-khau-bi-mat.pdf')

    // Simulate second tab taking over the token in IDB -> stops auto-save and warns
    fakeIdb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, {
      version: SESSION_SCHEMA_VERSION,
      token: 'other-tab-token',
      savedAt: Date.now(),
      files: [{ id: 99, name: 'other.pdf', sections: makeOcrDoc().sections, info: {} }],
    })
    vi.useFakeTimers()
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:2"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, 'Hình sự')
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    await act(async () => {
      vi.advanceTimersByTime(800)
      await flushAsync()
    })
    expect(container.querySelector('.session-bar [role="alert"]')?.textContent).toContain('tab khác')
    expect(
      (fakeIdb.getRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY) as { token: string }).token,
    ).toBe('other-tab-token')
    expect(fireBeforeUnload()).toBe(true)

    // Expired session > 7 days is silently deleted on load
    act(() => {
      root.unmount()
    })
    vi.useRealTimers()
    fakeIdb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, {
      version: SESSION_SCHEMA_VERSION,
      token: 'expired',
      savedAt: Date.now() - SESSION_TTL_MS - 10_000,
      files: [{ id: 1, name: 'old.pdf', sections: makeOcrDoc().sections, info: {} }],
    })
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })
    await act(async () => {
      await flushAsync()
    })
    expect(container.querySelector('.session-banner')).toBeNull()
    expect(fakeIdb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)
  })

  it('X2: suggests similar errors without blocking Save & Next, reviews with exact pre-checked, remembers, undoes, and hides undo after next edit', async () => {
    act(() => {
      root.render(<App />)
    })
    await act(async () => {
      await flushAsync()
    })
    mocks.readDocument.mockResolvedValueOnce(makeOcrDoc())
    await openConvert(container, [new File(['pdf'], 'ocr.pdf', { type: 'application/pdf' })])

    // Open row 1 col 2 ("Hinh sự"), change to "Hình sự", click "Lưu và xem ô tiếp"
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:2"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const cellDialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(cellDialog.querySelector('textarea') as HTMLTextAreaElement, 'Hình sự')
    await act(async () => {
      getButton(cellDialog, 'Lưu và xem ô tiếp').click()
    })

    // CellEditor advances immediately without interruption
    expect(cellDialog.open).toBe(true)
    expect(container.textContent).toContain('Còn 3 ô có “Hinh”. Xem và sửa thành “Hình”?')
    // Close CellEditor and review suggestions
    await act(async () => {
      cellDialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(container.querySelectorAll('button.primary')).toHaveLength(1)

    await act(async () => {
      getButton(container, 'Xem').click()
    })
    const reviewDialog = container.querySelector('dialog.review-dialog') as HTMLDialogElement
    expect(reviewDialog.open).toBe(true)
    // Still only 1 primary button on screen
    expect(container.querySelectorAll('button.primary')).toHaveLength(1)

    const checkboxes = Array.from(reviewDialog.querySelectorAll('table input[type="checkbox"]')) as HTMLInputElement[]
    expect(checkboxes).toHaveLength(3)
    // Only exact match ("Hinh sự") is pre-checked; partial matches ("Loại Hinh sự sơ thẩm", "Án Hinh sự") are unchecked
    expect(checkboxes.filter((c) => c.checked)).toHaveLength(1)

    const rememberCb = Array.from(reviewDialog.querySelectorAll('label.check input[type="checkbox"]'))[0] as HTMLInputElement
    expect(rememberCb.checked).toBe(false)
    await act(async () => {
      rememberCb.click()
    })

    await act(async () => {
      getButton(reviewDialog, 'Sửa 1 ô đã chọn').click()
    })
    expect(reviewDialog.open).toBe(false)
    expect(fireBeforeUnload()).toBe(true)
    expect(container.textContent).toContain('Đã sửa 1 ô')
    expect(localStorage.getItem(CORRECTIONS_STORAGE_KEY)).toContain('Hinh')

    // Undo restores original text AND OCR warning
    await act(async () => {
      getButton(container, 'Hoàn tác').click()
    })
    expect(container.textContent).not.toContain('Đã sửa 1 ô')
    expect(container.querySelector('details.issues')).toBeTruthy()
    expect(container.querySelector('td.editable[data-cell-key="1. Hình sự:4:2"]')?.textContent).toBe('Hinh sự')

    // Remembered rules section is visible and can delete rules
    expect(container.textContent).toContain('Lỗi đã nhớ')
    await act(async () => {
      getButton(container, 'Xóa hết').click()
    })
    expect(localStorage.getItem(CORRECTIONS_STORAGE_KEY)).toBeNull()
    expect(container.textContent).not.toContain('Lỗi đã nhớ')
  })

  it('suggests misread judge names from the saved list, fixes all their cases after review, and undoes', async () => {
    act(() => {
      root.render(<App />)
    })
    mocks.readDocument.mockResolvedValueOnce(makeJudgeScan())
    await openConvert(container, [new File(['pdf'], 'scan.pdf')])
    await act(flushAsync)
    expect(container.textContent).toContain('Lưu danh sách ở mục Tên thẩm phán')

    const row = Array.from(container.querySelectorAll('details')).find((d) => d.querySelector('summary')?.textContent?.startsWith('Tên thẩm phán'))!
    await setInputValue(row.querySelector('textarea') as HTMLTextAreaElement, 'Lê Văn Mẫu\nTrần Thị Thử\nghi chú')
    expect(row.textContent).toContain('sẽ bỏ khi lưu: ghi chú')
    await act(async () => getButton(row, 'Lưu').click())
    expect(row.textContent).toContain('Đã lưu 2 tên')

    const suggestion = () => container.querySelector('.review-suggestions')
    expect(suggestion()?.textContent).toContain('1 tên thẩm phán có thể đọc sai')
    expect(container.textContent).toContain('Lê Vãn Mẩu') // nothing changes before the review
    await act(async () => getButton(suggestion()!, 'Xem').click())
    const dialog = container.querySelector('dialog.review-dialog[open]') as HTMLDialogElement
    await act(async () => getButton(dialog, 'Sửa 1 tên đã chọn').click())
    expect(container.textContent).not.toContain('Lê Vãn Mẩu')
    expect(suggestion()?.textContent).toContain('Đã sửa 2 ô')

    await act(async () => getButton(suggestion()!, 'Hoàn tác').click())
    expect(suggestion()?.textContent).toContain('1 tên thẩm phán có thể đọc sai')
  })

  it('stops the first export at misread surnames, then lets the next one through', async () => {
    act(() => {
      root.render(<App />)
    })
    const doc = makeJudgeScan()
    doc.sections[0].tables[0].forEach((r) => r[r.length - 1] === 'Trần Thị Thử' && (r[r.length - 1] = 'Tràn Thị Thử'))
    mocks.readDocument.mockResolvedValueOnce(doc)
    await openConvert(container, [new File(['pdf'], 'scan.pdf')])
    await act(flushAsync)
    const dialog = () => container.querySelector('dialog.review-dialog[open]')
    await act(async () => getButton(container, 'Tải Excel').click())
    expect(dialog()?.textContent).toContain('Chưa xuất file')
    expect(mocks.download).not.toHaveBeenCalled()
    await act(async () => getButton(dialog()!, 'Hủy').click())
    expect(container.textContent).toContain('Tràn Thị Thử') // nothing changed without a yes
    await act(async () => {
      getButton(container, 'Tải Excel').click()
      await vi.waitFor(() => expect(mocks.download).toHaveBeenCalledTimes(1))
    })
    expect(dialog()).toBeNull()
  })

  it('compares a scan with an earlier file, changes only what is ticked, and undoes', async () => {
    act(() => {
      root.render(<App />)
    })
    const scan = makeOcrDoc()
    scan.sections[0].tables[0][1][3] = 'Nguyên Văn Giả'
    mocks.readDocument.mockResolvedValueOnce(scan)
    await openConvert(container, [new File(['pdf'], 'scan.pdf')])
    await act(flushAsync)

    const picker = container.querySelector('input[aria-label="File cũ để đối chiếu tên"]') as HTMLInputElement
    const old = (name: string): DocResult => ({
      sections: [{ title: 'Cũ', tables: [[['STT', 'Số thụ lý', 'Ghi chú'], ['8', '1/2026/TLST-HS', name]]] }],
      info: {},
    })
    mocks.readDocument.mockResolvedValueOnce(old('Nguyễn Văn Giả'))
    await selectFiles(picker, [new File(['docx'], 'cu.docx')])
    await act(flushAsync)
    expect(container.textContent).toContain('Khớp 1 / 3 hồ sơ scan')
    expect(container.querySelector('.review-suggestions')).toBeNull() // nothing changed yet
    const dialog = container.querySelector('dialog.review-dialog[open]') as HTMLDialogElement
    await act(async () => getButton(dialog, 'Sửa 1 chỗ đã chọn').click())
    expect(container.textContent).toContain('Nguyễn Văn Giả')
    expect(container.textContent).not.toContain('Nguyên Văn Giả')
    await act(async () => getButton(container, 'Hoàn tác').click())
    expect(container.textContent).toContain('Nguyên Văn Giả')
  })

  it('imports a settings file, and shows why another file is refused', async () => {
    act(() => {
      root.render(<App />)
    })
    mocks.readDocument.mockResolvedValueOnce(makeOcrDoc())
    await openConvert(container, [new File(['pdf'], 'scan.pdf')])
    await act(flushAsync)
    await act(async () => getButton(container, 'Xuất cài đặt').click())
    const [blob] = mocks.download.mock.lastCall as [Blob, string]
    const settings = { ...JSON.parse(await blob.text()), judges: ['Lê Văn Mẫu'] }

    const picker = container.querySelector('input[aria-label="File cài đặt DocSheet"]') as HTMLInputElement
    await selectFiles(picker, [new File(['{}'], 'khac.json')])
    await act(async () => { await new Promise((r) => setTimeout(r)) })
    expect(container.textContent).toContain('Đây không phải file cài đặt DocSheet')
    await selectFiles(picker, [new File([JSON.stringify(settings)], 'cai-dat.json')])
    await act(async () => { await new Promise((r) => setTimeout(r)) })
    expect(container.textContent).toContain('Đã thêm 1 tên thẩm phán, 0 lỗi đã nhớ. Mẫu báo cáo giữ nguyên.')
    expect([...container.querySelectorAll('textarea')].some((t) => t.value === 'Lê Văn Mẫu')).toBe(true)
  })

  it('X2: works inside ImageTab and hides Undo after editing another cell', async () => {
    mocks.decodeImage.mockResolvedValue({ width: 100, height: 100, close: vi.fn() } as unknown as ImageBitmap)
    mocks.imagesToSections.mockResolvedValueOnce(makeOcrDoc())
    act(() => {
      root.render(<ImageTab />)
    })

    const imgInput = container.querySelector('input[type="file"]') as HTMLInputElement
    await selectFiles(imgInput, [new File(['img'], 'scan.png', { type: 'image/png' })])
    await act(async () => {
      getButton(container, 'Lấy bảng ra Excel').click()
      await flushAsync()
    })

    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:2"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const cellDialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(cellDialog.querySelector('textarea') as HTMLTextAreaElement, 'Hình sự')
    await act(async () => {
      getButton(cellDialog, 'Lưu').click()
    })
    expect(container.textContent).toContain('Còn 3 ô có “Hinh”. Xem và sửa thành “Hình”?')

    await act(async () => {
      getButton(container, 'Xem').click()
    })
    const reviewDialog = container.querySelector('dialog.review-dialog') as HTMLDialogElement
    await act(async () => {
      getButton(reviewDialog, 'Sửa 1 ô đã chọn').click()
    })
    expect(container.textContent).toContain('Đã sửa 1 ô')

    // Editing another cell hides the Undo button
    const anotherCell = container.querySelector('td.editable[data-cell-key="1. Hình sự:5:2"]') as HTMLTableCellElement
    await act(async () => {
      anotherCell.click()
    })
    await setInputValue(cellDialog.querySelector('textarea') as HTMLTextAreaElement, 'Án khác')
    await act(async () => {
      getButton(cellDialog, 'Lưu').click()
    })
    expect(container.textContent).not.toContain('Đã sửa 1 ô')
  })
})
