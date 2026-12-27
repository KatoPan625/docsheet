// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import App from './App'
import { acceptOf, type DocResult } from './extract'
import { createFakeIdb } from './report/fakeIdb'
import { SESSION_DB_NAME, SESSION_RECORD_KEY, SESSION_SCHEMA_VERSION, SESSION_STORE_NAME } from './report/sessionStore'
import { COURT_CONFIG } from './report/template'
import { CORRUPT_NOTICE, STORAGE_KEY } from './report/templateStorage'
import { HOME_EXTS } from './tasks'

const mocks = vi.hoisted(() => ({
  documentToDocx: vi.fn<(file: File, opts?: unknown) => Promise<{ blob: Blob }>>(),
  reportToDocx: vi.fn<(title: string, sheets: unknown[], opts?: unknown) => Promise<Blob>>(),
  download: vi.fn<(blob: Blob, name: string) => void>(),
  readDocument: vi.fn<(file: File, allowed?: string[], opts?: unknown) => Promise<DocResult>>(),
  readReportXlsx: vi.fn<(data: ArrayBuffer, template?: unknown) => Promise<DocResult>>(),
  documentToMarkdown: vi.fn<(file: File, opts?: unknown) => Promise<{ markdown: string }>>(),
  pushToGoogleSheet: vi.fn<() => Promise<{ url: string }>>(),
  cropCellBoxes: vi.fn<(source: unknown, boxes: unknown[], signal?: AbortSignal) => Promise<string[]>>(),
}))

vi.mock('./download', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./download')>()
  return { ...actual, download: mocks.download }
})

vi.mock('./extract', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./extract')>()
  return { ...actual, readDocument: mocks.readDocument }
})

vi.mock('./excel/reportXlsx', () => ({
  readReportXlsx: mocks.readReportXlsx,
}))

vi.mock('./extract/documentToDocx', () => ({ documentToDocx: mocks.documentToDocx }))

vi.mock('./report/reportDocx', () => ({ reportToDocx: mocks.reportToDocx }))

vi.mock('./extract/documentToMarkdown', () => ({
  documentToMarkdown: mocks.documentToMarkdown,
}))

vi.mock('./report/cellCrop', () => ({
  cropCellBoxes: mocks.cropCellBoxes,
}))

vi.mock('./google/sheets', () => ({
  googleConfigured: () => true,
  pushToGoogleSheet: mocks.pushToGoogleSheet,
}))

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

/** Several short waits: on a busy machine one long timer can fire before the work it waits for. */
async function pause() {
  for (let i = 0; i < 5; i++) await new Promise((r) => setTimeout(r, 4))
}

async function until(check: () => void) {
  await vi.waitFor(async () => {
    await act(pause)
    check()
  })
}

async function selectFiles(input: HTMLInputElement, files: File[]) {
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await pause()
  })
}

const homeInput = (container: HTMLElement) =>
  container.querySelector(`input[accept="${acceptOf(HOME_EXTS)}"]`) as HTMLInputElement

const jobLabels = (container: HTMLElement) =>
  Array.from(container.querySelectorAll('.task-list .task-label')).map((el) => el.textContent)

async function pickJob(container: HTMLElement, label: string) {
  const job = Array.from(container.querySelectorAll<HTMLButtonElement>('.task-list button')).find(
    (b) => b.querySelector('.task-label')?.textContent === label,
  )
  if (!job) throw new Error(`Không tìm thấy việc "${label}"`)
  await act(async () => {
    job.click()
    await pause()
  })
}

/** Give files to the home screen, then open a job with them. */
async function openJob(container: HTMLElement, label: string, files: File[]) {
  await selectFiles(homeInput(container), files)
  await pickJob(container, label)
}

async function setInputValue(el: HTMLInputElement | HTMLTextAreaElement, value: string) {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set
  await act(async () => {
    setter?.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

async function editCaseNo(container: HTMLElement, value: string) {
  await act(async () => container.querySelector<HTMLElement>('td.editable[data-cell-key="1. Hình sự:3:1"]')!.click())
  const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
  await setInputValue(dialog.querySelector('textarea')!, value)
  await act(async () => getButton(dialog, 'Lưu').click())
}

function makeDocResult(caseNo: string, judge = 'Nguyễn Văn Giả', conf?: number, withSrc = false): DocResult {
  const ocrCell = withSrc
    ? ({ conf, src: [{ page: 0, x: 10, y: 20, w: 80, h: 20 }] } as { conf: number; src: { page: number; x: number; y: number; w: number; h: number }[] })
    : undefined
  return {
    sections: [
      {
        title: 'I. Hình sự',
        tables: [
          [
            ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
            ['1', caseNo, 'HS', judge],
          ],
        ],
        confs: withSrc ? [[[], [undefined, ocrCell, undefined, undefined]]] : undefined,
      },
    ],
    info: { judge },
    ...(withSrc ? { ocr: { pagesOcred: 1, avgConfidence: conf ?? 0 } } : {}),
  }
}

describe('App integrations (H2–H5)', () => {
  let container: HTMLDivElement
  let root: Root
  let confirmSpy: ReturnType<typeof vi.fn<() => boolean>>
  const convertInput = () => container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    localStorage.clear()
    mocks.download.mockReset()
    mocks.readDocument.mockReset()
    mocks.readReportXlsx.mockReset()
    mocks.documentToMarkdown.mockReset()
    mocks.documentToDocx.mockReset()
    mocks.reportToDocx.mockReset()
    mocks.pushToGoogleSheet.mockReset()
    mocks.pushToGoogleSheet.mockResolvedValue({ url: 'https://sheet.test/1' })
    mocks.reportToDocx.mockResolvedValue(new Blob(['docx']))
    mocks.cropCellBoxes.mockReset()
    mocks.cropCellBoxes.mockResolvedValue(['data:image/png;base64,AAAA'])
    confirmSpy = vi.fn().mockReturnValue(true)
    Object.defineProperty(window, 'confirm', { value: confirmSpy, configurable: true, writable: true })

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

  it('does not add the same file twice and says when an Excel file has no table', async () => {
    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    const file = new File(['x'], 'a.xlsx')
    await openJob(container, 'Lọc, gộp, thống kê', [file])
    const more = container.querySelector(`input[accept="${acceptOf(['docx', 'pdf', 'xlsx'])}"]`) as HTMLInputElement
    await selectFiles(more, [file])
    expect(mocks.readReportXlsx).toHaveBeenCalledTimes(1)
    expect(container.textContent).toContain('Đã có trong danh sách, không thêm lần nữa: a.xlsx')

    // another folder can hold another list with the same name, size and time
    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS'))
    await selectFiles(more, [new File(['z'], 'a.xlsx', { lastModified: file.lastModified })])
    expect(container.textContent).toContain('2 / 2 hồ sơ')
    expect(container.textContent).not.toContain('không thêm lần nữa')

    mocks.readReportXlsx.mockResolvedValueOnce({ sections: [{ title: 'Trống', tables: [] }], info: {} })
    await selectFiles(more, [new File(['y'], 'trong.xlsx')])
    expect(container.textContent).toContain('Không tìm thấy bảng nào')
  })

  it('closes an open filter on Escape and on a click outside', async () => {
    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await openJob(container, 'Lọc, gộp, thống kê', [new File(['x'], 'a.xlsx')])
    const menu = container.querySelector('details.pick') as HTMLDetailsElement
    menu.open = true
    menu.querySelector('input')!.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    expect(menu.open).toBe(true)
    document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    expect(menu.open).toBe(false)
    menu.open = true
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    expect(menu.open).toBe(false)
  })

  it('says when the pushed Google Sheet no longer has the data on screen', async () => {
    const link = () => container.querySelector('a[href="https://sheet.test/1"]')?.textContent
    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS')).mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS'))
    await openJob(container, 'Lọc, gộp, thống kê', [new File(['a'], 'a.xlsx')])
    expect(link()).toBeUndefined()
    await act(async () => getButton(container, 'Đẩy lên Google Sheet').click())
    expect(link()).toBe('Mở Google Sheet')
    await selectFiles(convertInput(), [new File(['b'], 'b.xlsx')])
    expect(link()).toBe('Mở bản đã đẩy trước đó')
    await act(async () => getButton(container, 'Đẩy lên Google Sheet').click())
    expect(link()).toBe('Mở Google Sheet')
  })

  it('H2: reads .xlsx via readReportXlsx and shows "Tải .md" for single file and tableless .docx', async () => {
    const xlsxFile = new File(['xlsx'], 'bao-cao-cu.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const docxFile = new File(['docx'], 'cong-van.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })

    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await openJob(container, 'Lọc, gộp, thống kê', [xlsxFile])
    expect(mocks.readReportXlsx).toHaveBeenCalledTimes(1)
    expect(container.querySelector('section.card.merged')?.textContent).toContain('bao-cao-cu.xlsx')

    // Clear and test single .docx file — "Tải .md" must still be visible inside ReportPanel
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    // Clearing the tool goes back to the home screen, which keeps its own file list
    expect(homeInput(container).closest('[hidden]')).toBeNull()
    expect(container.querySelector('.home-files')?.textContent).toContain('bao-cao-cu.xlsx')
    await act(async () => getButton(container, 'Bỏ hết file').click())
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS'))
    mocks.documentToMarkdown.mockResolvedValueOnce({ markdown: '# Công văn mẫu' })
    await openJob(container, 'Chuyển sang Excel', [docxFile])
    expect(Array.from(container.querySelectorAll('button'), (b) => b.textContent)).not.toContain('PDF sang Word')
    const mdBtnSingle = getButton(container, 'Tải Markdown')
    await act(async () => {
      mdBtnSingle.click()
      await pause()
    })
    expect(mocks.documentToMarkdown).toHaveBeenCalledWith(docxFile, expect.any(Object))
    expect(mocks.download).toHaveBeenCalledTimes(1)
    expect(mocks.download.mock.calls[0][1]).toBe('cong-van.md')

    // Add a tableless .docx — error is shown but "Tải Markdown" still works
    const noTableDocx = new File(['empty'], 'khong-bang.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
    mocks.readDocument.mockResolvedValueOnce({ sections: [], info: {} })
    mocks.documentToMarkdown.mockRejectedValueOnce(new Error('Lỗi đọc Markdown giả lập'))
    await selectFiles(convertInput(), [noTableDocx])
    const errorCard = Array.from(container.querySelectorAll('section.card')).find((c) =>
      c.textContent?.includes('khong-bang.docx'),
    ) as HTMLElement
    expect(errorCard.textContent).toContain('Không tìm thấy bảng nào')
    const mdBtnErr = getButton(errorCard, 'Tải Markdown')
    await act(async () => {
      mdBtnErr.click()
      await pause()
    })
    expect(errorCard.textContent).toContain('Lỗi đọc Markdown giả lập')
  })

  it('offers Word beside Markdown for a tableless PDF and allows retry', async () => {
    const file = new File([], 'mau.PDF')
    mocks.readDocument.mockRejectedValueOnce(new Error('Không tìm thấy bảng'))
    await openJob(container, 'Chuyển sang Excel', [file])
    expect(getButton(container, 'Tải Markdown')).toBeTruthy()
    const button = getButton(container, 'PDF sang Word')
    const blob = new Blob(['test'])
    let finish!: (value: { blob: Blob }) => void
    mocks.documentToDocx.mockRejectedValueOnce(new Error('Lỗi tạo Word'))
      .mockImplementationOnce(() => new Promise(resolve => { finish = resolve }))
    await act(async () => button.click())
    await until(() => expect(container.textContent).toContain('Lỗi tạo Word'))
    await act(async () => button.click())
    expect(getButton(container, 'Đang tạo Word…').disabled).toBe(true)
    await act(async () => finish({ blob }))
    expect(button.disabled).toBe(false)
    expect(mocks.documentToDocx).toHaveBeenCalledWith(file, expect.any(Object))
    expect(mocks.download).toHaveBeenCalledWith(blob, 'mau.docx')
  })

  it('H3: compares two report periods with multiple files, warnings, previews, and removal', async () => {
    // Both periods are read at the same time, in no fixed order: answer by content
    mocks.readReportXlsx.mockImplementation(async (data) =>
      new TextDecoder().decode(data) === 'b1'
        ? makeDocResult('01/2026/TLST-HS', 'Trần Thị A')
        : makeDocResult('02/2026/TLST-HS', 'Lê Văn B'),
    )
    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Hình sự',
          tables: [
            [
              ['STT', 'Số thụ lý khác', 'Loại án', 'Thẩm phán'],
              ['1', '99/2026/TLST-HS', 'HS', 'Phạm Văn C'],
            ],
          ],
        },
      ],
      info: { judge: 'Phạm Văn C' },
    })

    const beforeFile1 = new File(['b1'], 'ky-truoc-1.xlsx')
    const beforeFile2 = new File(['b2'], 'ky-truoc-2.docx')
    const afterFile = new File(['a1'], 'ky-sau.xlsx')

    await openJob(container, 'So sánh hai kỳ báo cáo', [beforeFile1, afterFile])
    const inputs = Array.from(container.querySelectorAll('.period-compare input[type="file"]')) as HTMLInputElement[]
    expect(inputs).toHaveLength(2)
    await selectFiles(inputs[0], [beforeFile2])

    await until(() => expect(container.textContent).toContain('Kỳ trước: ky-truoc-2.docx'))
    expect(container.textContent).toContain('Kết quả so sánh hai kỳ')
    expect(container.textContent).toContain('Hồ sơ mới: 1')

    // Remove one file from Kỳ trước — warning disappears and result updates
    const removeB2 = container.querySelector('button[aria-label="Xóa ky-truoc-2.docx khỏi Kỳ trước"]') as HTMLButtonElement
    await act(async () => {
      removeB2.click()
    })
    expect(container.textContent).not.toContain('Kỳ trước: ky-truoc-2.docx')
  })

  it('H4: edits cell from table or issues list, crops source image, clears OCR warning on unchanged save, handles Esc/Ctrl+Enter and confirm on clear', async () => {
    const pdf1 = new File(['pdf1'], 'scan-1.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-2.pdf', { type: 'application/pdf' })

    // conf = 50 triggers low-confidence OCR warning, src enables image crop
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('12/2026/TLST-HS', 'Ngô Văn D', 50, true))
      .mockResolvedValueOnce(makeDocResult('13/2026/TLST-HS', 'Đỗ Thị E', 95, true))

    await openJob(container, 'Chuyển sang Excel', [pdf1, pdf2])

    // Open the flagged row from "Kiểm tra dữ liệu"
    const issueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    expect(issueRow).toBeTruthy()
    await act(async () => {
      issueRow.click()
      await pause()
    })

    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    expect(mocks.cropCellBoxes).toHaveBeenCalledTimes(1)
    expect(dialog.querySelector('img')?.getAttribute('src')).toBe('data:image/png;base64,AAAA')

    // Escape cancels without clearing the warning
    await act(async () => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(dialog.open).toBe(false)
    expect(container.querySelector('details.issues')).toBeTruthy()

    // Re-open via Enter on the editable table cell and save unchanged value to confirm/clear OCR warning
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell.focus()
      cell.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
      await pause()
    })
    expect(dialog.open).toBe(true)
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    expect(container.textContent).toContain('Không phát hiện lỗi dữ liệu')
    expect(document.activeElement).toBe(container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]'))

    // Edit value via Ctrl+Enter and verify per-file card also shows updated value
    const cellAgain = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cellAgain.click()
      await pause()
    })
    const textarea = dialog.querySelector('textarea') as HTMLTextAreaElement
    await setInputValue(textarea, '12/2026/TLST-DS')
    await act(async () => {
      textarea.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }))
    })
    expect(container.textContent).toContain('12/2026/TLST-DS')
    const singleCard = Array.from(container.querySelectorAll('section.card')).find((c) =>
      c.textContent?.includes('scan-1.pdf') && !c.classList.contains('merged'),
    ) as HTMLElement
    expect(singleCard.textContent).toContain('12/2026/TLST-DS')

    // Clear all prompts confirm when there are unsaved edits
    confirmSpy.mockReturnValueOnce(false)
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(confirmSpy).toHaveBeenCalledTimes(1)
    expect(container.querySelector('section.card.merged')).toBeTruthy()
  })

  it('H5: recovers from corrupt localStorage template, saves/resets/exports/imports template config', async () => {
    act(() => {
      root.unmount()
    })
    localStorage.setItem(STORAGE_KEY, '{invalid-json')
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })

    mocks.readDocument.mockResolvedValueOnce(makeDocResult('05/2026/TLST-HS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'mau.docx')])

    expect(container.textContent).toContain(CORRUPT_NOTICE)
    expect(container.textContent).toContain(COURT_CONFIG.name)

    const templateDetails = container.querySelector('details.template-box') as HTMLDetailsElement
    const nameInput = templateDetails.querySelector('input[type="text"]') as HTMLInputElement
    await setInputValue(nameInput, 'Mẫu Tòa án tùy chỉnh')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(localStorage.getItem(STORAGE_KEY)).toContain('Mẫu Tòa án tùy chỉnh')
    expect(container.textContent).not.toContain(CORRUPT_NOTICE)

    await act(async () => {
      getButton(templateDetails, 'Xuất mẫu (.json)').click()
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    expect(mocks.download.mock.calls[0][1]).toBe('Mẫu Tòa án tùy chỉnh.json')

    await act(async () => {
      getButton(templateDetails, 'Khôi phục mặc định').click()
    })
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()
    expect(container.textContent).toContain(COURT_CONFIG.name)

    // Import valid JSON template
    const importInput = templateDetails.querySelector('input[type="file"]') as HTMLInputElement
    const customConfig = { ...COURT_CONFIG, name: 'Mẫu nhập từ file' }
    await selectFiles(importInput, [new File([JSON.stringify(customConfig)], 'custom.json', { type: 'application/json' })])
    expect(container.textContent).toContain('Mẫu nhập từ file')
  })

  it('K: CellEditor supports "Lưu và xem ô tiếp", "Lưu", "Bỏ qua" with dirty confirm, Ctrl+Enter, and last-issue mode', async () => {
    const pdf1 = new File(['pdf1'], 'scan-a.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-b.pdf', { type: 'application/pdf' })
    const pdf3 = new File(['pdf3'], 'scan-c.pdf', { type: 'application/pdf' })

    // All three have low-confidence OCR warning on col 1 (Số thụ lý)
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS', 'An', 40, true))
      .mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS', 'Bình', 45, true))
      .mockResolvedValueOnce(makeDocResult('03/2026/TLST-HS', 'Chi', 50, true))

    await openJob(container, 'Chuyển sang Excel', [pdf1, pdf2, pdf3])

    // Open row 1 (STT 1) from "Kiểm tra dữ liệu"
    const firstIssueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    await act(async () => {
      firstIssueRow.click()
      await pause()
    })

    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    const saveNextBtn = getButton(dialog, 'Lưu và xem ô tiếp')
    expect(saveNextBtn.classList.contains('primary')).toBe(true)
    expect(getButton(dialog, 'Lưu')).toBeTruthy()
    expect(getButton(dialog, 'Bỏ qua')).toBeTruthy()
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('01/2026/TLST-HS')

    // 1. Skip when unchanged — advances to row 2 without confirm
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
      await pause()
    })
    expect(confirmSpy).not.toHaveBeenCalled()
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-HS')

    // 2. Modify draft and click Skip: cancel keeps draft & stays on row 2
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '02/2026/TLST-DS')
    confirmSpy.mockReturnValueOnce(false)
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
    })
    expect(confirmSpy).toHaveBeenCalledTimes(1)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-DS')

    // Confirm Skip discards draft and moves to row 3
    confirmSpy.mockReturnValueOnce(true)
    await act(async () => {
      getButton(dialog, 'Bỏ qua').click()
      await pause()
    })
    expect(confirmSpy).toHaveBeenCalledTimes(2)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('03/2026/TLST-HS')
    expect(container.textContent).not.toContain('02/2026/TLST-DS')

    // 3. Ctrl+Enter saves row 3 with an invalid date (still flagged!) and wraps to row 1 (does NOT stay on row 3)
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '31/02/2026')
    await act(async () => {
      (dialog.querySelector('textarea') as HTMLTextAreaElement).dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
      )
      await pause()
    })
    expect(container.textContent).toContain('31/02/2026')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('01/2026/TLST-HS')

    // 4. "Lưu và xem ô tiếp" saves row 1 (clears warning) and moves to row 2
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '01/2026/TLST-DS')
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await pause()
    })
    expect(container.textContent).toContain('01/2026/TLST-DS')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-HS')

    // 5. Save row 2 (clears warning) -> only row 3 remains flagged
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await pause()
    })
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('31/02/2026')
    // Last flagged cell: only primary "Lưu" remains (no "Lưu và xem ô tiếp", no "Bỏ qua")
    const labels = Array.from(dialog.querySelectorAll('button')).map((b) => b.textContent?.trim())
    expect(labels).not.toContain('Lưu và xem ô tiếp')
    expect(labels).not.toContain('Bỏ qua')
    expect(getButton(dialog, 'Lưu').classList.contains('primary')).toBe(true)

    // Ctrl+Enter on the last flagged cell saves and closes
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '03/2026/TLST-HS')
    await act(async () => {
      (dialog.querySelector('textarea') as HTMLTextAreaElement).dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
      )
    })
    expect(dialog.open).toBe(false)
    expect(container.textContent).toContain('Không phát hiện lỗi dữ liệu')
  })

  it('U1: manages deadline rules, suggests exclude phrase, validates errors, preserves/exports/imports, and omits empty deadlines', async () => {
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-DS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'mau.docx')])

    const templateDetails = container.querySelector('details.template-box') as HTMLDetailsElement
    const deadlineBox = templateDetails.querySelector('fieldset.template-deadlines') as HTMLFieldSetElement
    expect(deadlineBox.textContent).toContain('Hạn xử lý')
    expect(deadlineBox.textContent).toContain('Tính từ ngày thụ lý. Hãy nhập thời hạn theo quy định đơn vị bạn áp dụng.')

    const warnInput = Array.from(deadlineBox.querySelectorAll('label')).find((l) =>
      l.textContent?.includes('Cảnh báo trước (ngày)'),
    )?.querySelector('input') as HTMLInputElement
    const excludeInput = deadlineBox.querySelector('textarea') as HTMLTextAreaElement
    expect(warnInput.value).toBe('30')
    expect(excludeInput.value).toBe('')
    expect(deadlineBox.querySelectorAll('.template-deadline-row')).toHaveLength(0)

    // First rule suggests "tạm đình chỉ" and leaves amount empty
    await act(async () => {
      getButton(deadlineBox, 'Thêm thời hạn').click()
    })
    expect(deadlineBox.querySelectorAll('.template-deadline-row')).toHaveLength(1)
    expect(excludeInput.value).toBe('tạm đình chỉ')
    const amount1 = deadlineBox.querySelector('input[aria-label="Số thời hạn dòng 1"]') as HTMLInputElement
    expect(amount1.value).toBe('')

    // Empty amount fails validation in place and does not persist
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(templateDetails.querySelector('p[role="alert"]')?.textContent).toBeTruthy()
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()

    // Duplicate code fails validation
    await setInputValue(amount1, '3')
    await act(async () => {
      getButton(deadlineBox, 'Thêm thời hạn').click()
    })
    const code2 = deadlineBox.querySelector('select[aria-label="Mã loại án thời hạn dòng 2"]') as HTMLSelectElement
    const amount2 = deadlineBox.querySelector('input[aria-label="Số thời hạn dòng 2"]') as HTMLInputElement
    await act(async () => {
      code2.value = 'DS'
      code2.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await setInputValue(amount2, '10')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    expect(templateDetails.querySelector('p[role="alert"]')?.textContent).toContain('trùng')
    expect(localStorage.getItem(STORAGE_KEY)).toBeNull()

    // Remove second rule, set unit to month, save valid config
    await act(async () => {
      (deadlineBox.querySelector('button[aria-label="Xóa thời hạn dòng 2"]') as HTMLButtonElement).click()
    })
    const unit1 = deadlineBox.querySelector('select[aria-label="Đơn vị thời hạn dòng 1"]') as HTMLSelectElement
    await act(async () => {
      unit1.value = 'month'
      unit1.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const saved1 = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(saved1.deadlines).toEqual({
      rules: [{ code: 'DS', amount: 3, unit: 'month' }],
      warnDays: 30,
      exclude: ['tạm đình chỉ'],
    })

    // Editing template name keeps deadlines intact
    const nameInput = templateDetails.querySelector('input[type="text"]') as HTMLInputElement
    await setInputValue(nameInput, 'Mẫu có hạn')
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const saved2 = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(saved2.name).toBe('Mẫu có hạn')
    expect(saved2.deadlines).toEqual(saved1.deadlines)

    // Export JSON includes deadlines
    await act(async () => {
      getButton(templateDetails, 'Xuất mẫu (.json)').click()
    })
    expect(mocks.download).toHaveBeenCalledTimes(1)
    const exportedJson = JSON.parse(await mocks.download.mock.calls[0][0].text())
    expect(exportedJson.deadlines).toEqual(saved1.deadlines)

    // Removing all rules omits deadlines field on save (re-query after TemplateForm remounts on save)
    const deadlineBoxAfter = templateDetails.querySelector('fieldset.template-deadlines') as HTMLFieldSetElement
    await act(async () => {
      (deadlineBoxAfter.querySelector('button[aria-label="Xóa thời hạn dòng 1"]') as HTMLButtonElement).click()
    })
    await act(async () => {
      getButton(templateDetails, 'Lưu').click()
    })
    const savedEmpty = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}')
    expect(Object.hasOwn(savedEmpty, 'deadlines')).toBe(false)

    // Import JSON restores deadlines
    const importInput = templateDetails.querySelector('input[type="file"]') as HTMLInputElement
    await selectFiles(importInput, [new File([JSON.stringify(exportedJson)], 'han.json', { type: 'application/json' })])
    expect(JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '{}').deadlines).toEqual(saved1.deadlines)
  })

  it('U2: shows asOf date and deadline summary only when rules exist, keeps asOf on clear filter, and opens issue cell', async () => {
    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Dân sự',
          tables: [
            [
              ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
              ['1', '1/2024 ngày 31/01/2024', 'DS', 'Nguyễn Văn Giả'],
              ['2', '2/2024 ngày 20/02/2024', 'HS', 'Trần Thị Giả'],
            ],
          ],
        },
      ],
      info: {},
    })
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'han.docx')])

    // No rules: no asOf control and no deadline summary
    expect(container.textContent).not.toContain('Tính đến ngày')
    expect(container.textContent).not.toContain('hồ sơ quá hạn')

    // Save template with DS 1 month, HS 5 days, warnDays 10
    act(() => {
      root.unmount()
    })
    localStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        ...COURT_CONFIG,
        deadlines: {
          rules: [
            { code: 'DS', amount: 1, unit: 'month' },
            { code: 'HS', amount: 5, unit: 'day' },
          ],
          warnDays: 10,
          exclude: ['tạm đình chỉ'],
        },
      }),
    )
    root = createRoot(container)
    act(() => {
      root.render(<App />)
    })

    mocks.readDocument.mockResolvedValueOnce({
      sections: [
        {
          title: 'I. Dân sự',
          tables: [
            [
              ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
              ['1', '1/2024 ngày 31/01/2024', 'DS', 'Nguyễn Văn Giả'],
              ['2', '2/2024 ngày 20/02/2024', 'HS', 'Trần Thị Giả'],
            ],
          ],
        },
      ],
      info: {},
    })
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'han.docx')])

    const dateInput = Array.from(container.querySelectorAll('.filters label')).find((l) =>
      l.textContent?.includes('Tính đến ngày'),
    )?.querySelector('input[type="date"]') as HTMLInputElement
    expect(dateInput).toBeTruthy()
    expect(dateInput.value).toBe(new Date().toLocaleDateString('sv-SE'))

    // Change asOf to 2024-03-01 -> DS due 29/02/2024 (overdue 1), HS due 25/02/2024 (overdue 5)
    await setInputValue(dateInput, '2024-03-01')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('2 hồ sơ quá hạn, 0 hồ sơ sắp đến hạn')

    // Change asOf to 2024-02-26 -> HS overdue 1, DS soon (3 days left)
    await setInputValue(dateInput, '2024-02-26')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('1 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')

    // Filter by case type DS, then click "Bỏ lọc" — asOf must stay 2024-02-26
    const dsCheckbox = Array.from(container.querySelectorAll('details.pick label')).find(
      (l) => l.textContent?.trim() === 'DS',
    )?.querySelector('input') as HTMLInputElement
    await act(async () => {
      dsCheckbox.click()
    })
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('0 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')
    await act(async () => {
      getButton(container, 'Bỏ lọc').click()
    })
    expect(dateInput.value).toBe('2024-02-26')
    expect(container.querySelector('.report-deadlines')?.textContent).toBe('1 hồ sơ quá hạn, 1 hồ sơ sắp đến hạn')

    // Deadline issue row is clickable by Enter and opens CellEditor on Số thụ lý
    const issueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    expect(issueRow.textContent).toContain('Còn 3 ngày đến hạn (29/02/2024)')
    await act(async () => {
      issueRow.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    expect(dialog.open).toBe(true)
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('1/2024 ngày 31/01/2024')
    await act(async () => {
      dialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })

    // Clearing the date resets to today
    await setInputValue(dateInput, '')
    expect(dateInput.value).toBe(new Date().toLocaleDateString('sv-SE'))
  })

  it('U3: exports summary Word report without asOf, shows busy/error states, and manages beforeunload', async () => {
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'tong-hop.docx')])

    // Only one primary button in the report export bar
    const wordBtn = getButton(container, 'Tải báo cáo Word')
    const excelBtn = getButton(container, 'Tải Excel')
    expect(excelBtn.classList.contains('primary')).toBe(true)
    expect(wordBtn.classList.contains('primary')).toBe(false)
    expect(excelBtn.nextElementSibling?.contains(wordBtn)).toBe(true)

    // No unsaved edits yet -> beforeunload is not prevented
    const fireBeforeUnload = () => {
      const ev = new Event('beforeunload', { cancelable: true })
      window.dispatchEvent(ev)
      return ev.defaultPrevented
    }
    expect(fireBeforeUnload()).toBe(false)

    // Edit a cell -> beforeunload warns
    const cell = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell.click()
    })
    const dialog = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '09/2026/TLST-HS')
    await act(async () => {
      getButton(dialog, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)

    // Word export failure shows error and keeps beforeunload active
    mocks.reportToDocx.mockRejectedValueOnce(new Error('Lỗi xuất báo cáo Word'))
    await act(async () => {
      wordBtn.click()
    })
    expect(container.querySelector('.report-export-bar [role="alert"]')?.textContent).toContain('Lỗi xuất báo cáo Word')
    expect(fireBeforeUnload()).toBe(true)

    // Retry Word export -> shows busy state, does not pass asOf, clears beforeunload on success
    let finishDocx!: (blob: Blob) => void
    mocks.reportToDocx.mockImplementationOnce(() => new Promise((resolve) => { finishDocx = resolve }))
    await act(async () => {
      wordBtn.click()
    })
    expect(getButton(container, 'Đang tạo báo cáo Word…').disabled).toBe(true)
    expect(mocks.reportToDocx).toHaveBeenLastCalledWith('tong-hop', expect.any(Array))
    expect(mocks.reportToDocx.mock.lastCall).toHaveLength(2)

    const blob = new Blob(['word'])
    await act(async () => {
      finishDocx(blob)
    })
    expect(mocks.download).toHaveBeenCalledWith(blob, 'tong-hop (báo cáo).docx')
    expect(getButton(container, 'Tải báo cáo Word').disabled).toBe(false)
    expect(fireBeforeUnload()).toBe(false)

    // Edit again and clear all -> removes beforeunload
    const cell2 = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell2.click()
    })
    const dialog2 = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog2.querySelector('textarea') as HTMLTextAreaElement, '10/2026/TLST-HS')
    await act(async () => {
      getButton(dialog2, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    expect(fireBeforeUnload()).toBe(false)

    // Edit again and unmount -> removes beforeunload
    await act(async () => getButton(container, 'Bỏ hết file').click())
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('11/2026/TLST-HS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['x'], 'unmount.docx')])
    const cell3 = container.querySelector('td.editable[data-cell-key="1. Hình sự:3:1"]') as HTMLTableCellElement
    await act(async () => {
      cell3.click()
    })
    const dialog3 = container.querySelector('dialog.cell-dialog') as HTMLDialogElement
    await setInputValue(dialog3.querySelector('textarea') as HTMLTextAreaElement, '12/2026/TLST-HS')
    await act(async () => {
      getButton(dialog3, 'Lưu').click()
    })
    expect(fireBeforeUnload()).toBe(true)
    act(() => {
      root.unmount()
    })
    expect(fireBeforeUnload()).toBe(false)
    root = createRoot(container)
  })
  it('offers only the jobs that fit, follows removals, skips old formats, and passes each job its own files', async () => {
    const word = new File(['w'], 'danh-sach.docx')
    await selectFiles(homeInput(container), [word, new File(['i'], 'anh.jpg'), new File(['d'], 'cu.doc'), new File(['h'], 'anh.heic')])
    expect(container.querySelector('.search-note')?.textContent).toContain('Đã bỏ qua 2 file.')
    expect(Array.from(container.querySelectorAll('.home-files .period-file-name')).map((el) => el.textContent)).toEqual(['danh-sach.docx', 'anh.jpg'])
    expect(jobLabels(container)).toEqual(expect.arrayContaining(['Chuyển sang Excel', 'Đọc ảnh chụp']))

    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await pickJob(container, 'Chuyển sang Excel')
    expect(mocks.readDocument.mock.calls.map(([f]) => f)).toEqual([word])
    expect(container.querySelector('section.card.merged')?.closest('[hidden]')).toBeNull()

    await act(async () => getButton(container, '← Chọn việc khác').click())
    expect(container.querySelector('section.card.merged')?.closest('[hidden]')).toBeTruthy()
    await act(async () => container.querySelector<HTMLButtonElement>('button[aria-label="Bỏ danh-sach.docx"]')!.click())
    expect(jobLabels(container)).toEqual(['Đọc ảnh chụp'])
  })

  it('keeps edited work for the same files and asks before replacing it for changed files', async () => {
    mocks.readDocument.mockImplementation(async (f) => makeDocResult(f.name === 'a.docx' ? '01/2026/TLST-HS' : '02/2026/TLST-HS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['a'], 'a.docx')])
    await editCaseNo(container, '77/2026/TLST-HS')
    const report = () => container.querySelector('section.card.merged')
    expect(report()?.textContent).toContain('77/2026/TLST-HS')

    // Same files: the work is still there, nothing is read or asked again
    await act(async () => getButton(container, '← Chọn việc khác').click())
    await pickJob(container, 'Chuyển sang Excel')
    expect(report()?.textContent).toContain('77/2026/TLST-HS')
    expect(mocks.readDocument).toHaveBeenCalledTimes(1)
    expect(confirmSpy).not.toHaveBeenCalled()

    // Changed files, declined: stay on the home screen with the work intact
    await act(async () => getButton(container, '← Chọn việc khác').click())
    confirmSpy.mockReturnValueOnce(false)
    await openJob(container, 'Chuyển sang Excel', [new File(['b'], 'b.docx')])
    expect(confirmSpy).toHaveBeenCalledTimes(1)
    expect(confirmSpy).toHaveBeenCalledWith('Bạn có thay đổi chưa tải về. Vẫn muốn bỏ và làm với các file mới?')
    expect(mocks.readDocument).toHaveBeenCalledTimes(1)
    expect(report()?.closest('[hidden]')).toBeTruthy()
    await act(async () => getButton(container, 'Quay lại: Chuyển sang Excel').click())
    expect(report()?.closest('[hidden]')).toBeNull()
    expect(report()?.textContent).toContain('77/2026/TLST-HS')

    // Accepted: the tool starts afresh with both files
    await act(async () => getButton(container, '← Chọn việc khác').click())
    await pickJob(container, 'Chuyển sang Excel')
    expect(confirmSpy).toHaveBeenCalledTimes(2)
    expect(mocks.readDocument).toHaveBeenCalledTimes(3)
    expect(report()?.textContent).toContain('01/2026/TLST-HS')
    expect(report()?.textContent).toContain('02/2026/TLST-HS')
    expect(container.textContent).not.toContain('77/2026/TLST-HS')
  })

  it('offers a saved session on the home screen and reopens it in the Excel tool', async () => {
    act(() => root.unmount())
    const idb = createFakeIdb()
    idb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, {
      version: SESSION_SCHEMA_VERSION,
      token: 'tab-cu',
      savedAt: Date.now() - 60_000,
      files: [{ id: 1, name: 'phien-cu.docx', ...makeDocResult('05/2026/TLST-HS') }],
    })
    vi.stubGlobal('indexedDB', idb.factory)
    try {
      root = createRoot(container)
      await act(async () => {
        root.render(<App />)
        await pause()
      })
      expect(container.querySelectorAll('.session-banner')).toHaveLength(1)
      expect(container.querySelector('.session-banner')?.closest('[hidden]')).toBeNull()
      await act(async () => {
        getButton(container, 'Mở lại').click()
        await pause()
      })
      const report = container.querySelector('section.card.merged')
      expect(report?.textContent).toContain('05/2026/TLST-HS')
      expect(report?.closest('[hidden]')).toBeNull()
      expect(homeInput(container).closest('[hidden]')).toBeTruthy()
      // saving is off here: clearing must still take the reopened cases off this computer
      vi.stubGlobal('confirm', () => true)
      await act(async () => {
        getButton(container, 'Xóa tất cả').click()
        await pause()
      })
      expect(idb.getRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBeUndefined()
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('puts the first of two files in A and the second in B', async () => {
    mocks.readDocument.mockImplementation(async (f) => ({ sections: [{ title: `Mục của ${f.name}`, tables: [[['STT', 'Họ tên'], ['1', 'An']]] }], info: {} }))
    await openJob(container, 'So sánh hai danh sách', [new File(['1'], 'mot.docx'), new File(['2'], 'hai.docx')])
    const sides = Array.from(container.querySelectorAll('.side'))
    expect(sides.map((el) => el.querySelector('h3')?.textContent)).toEqual(['File A', 'File B'])
    expect(sides.map((el) => el.querySelector('option')?.textContent)).toEqual(['Mục của mot.docx (2 dòng)', 'Mục của hai.docx (2 dòng)'])
  })

  it('swaps the two periods and recomputes the result', async () => {
    const later = makeDocResult('01/2026/TLST-HS')
    later.sections[0].tables[0].push(['2', '02/2026/TLST-HS', 'HS', 'Nguyễn Văn Giả'])
    mocks.readDocument.mockImplementation(async (f) => (f.name === 'ky-1.docx' ? makeDocResult('01/2026/TLST-HS') : later))
    await openJob(container, 'So sánh hai kỳ báo cáo', [new File(['1'], 'ky-1.docx'), new File(['2'], 'ky-2.docx')])
    const names = () => Array.from(container.querySelectorAll('.period-compare .period-file-name')).map((el) => el.getAttribute('title'))
    expect(names()).toEqual(['ky-1.docx', 'ky-2.docx'])
    expect(container.querySelector('.report-count')?.textContent).toContain('Hồ sơ mới: 1 · Không còn trong danh sách: 0')
    await act(async () => getButton(container, 'Đổi chỗ hai kỳ').click())
    expect(names()).toEqual(['ky-2.docx', 'ky-1.docx'])
    expect(container.querySelector('.report-count')?.textContent).toContain('Hồ sơ mới: 0 · Không còn trong danh sách: 1')
  })
  it('lists every open job on the home screen and goes back to the chosen one', async () => {
    mocks.readDocument.mockImplementation(async () => makeDocResult('01/2026/TLST-HS'))
    const openJobs = () => Array.from(container.querySelectorAll('nav[aria-label="Việc đang mở"] button')).map((b) => b.textContent)
    expect(openJobs()).toEqual([])
    await openJob(container, 'Chuyển sang Excel', [new File(['a'], 'a.docx')])
    await act(async () => getButton(container, '← Chọn việc khác').click())
    await pickJob(container, 'So sánh hai kỳ báo cáo')
    await act(async () => getButton(container, '← Chọn việc khác').click())
    expect(openJobs()).toEqual(['Quay lại: Chuyển sang Excel', 'Quay lại: So sánh hai kỳ báo cáo'])

    await act(async () => getButton(container, 'Quay lại: Chuyển sang Excel').click())
    expect(container.querySelector('section.card.merged')?.closest('[hidden]')).toBeNull()
    expect(container.querySelector('.period-compare')?.closest('[hidden]')).toBeTruthy()

    // A cleared job is no longer open
    await act(async () => getButton(container, 'Xóa tất cả').click())
    expect(openJobs()).toEqual(['Quay lại: So sánh hai kỳ báo cáo'])
  })

  it('still counts an edit made while an export was running as not exported', async () => {
    const warns = () => {
      const ev = new Event('beforeunload', { cancelable: true })
      window.dispatchEvent(ev)
      return ev.defaultPrevented
    }
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await openJob(container, 'Chuyển sang Excel', [new File(['a'], 'a.docx')])
    await editCaseNo(container, '02/2026/TLST-HS')
    let finish!: (r: { url: string }) => void
    mocks.pushToGoogleSheet.mockImplementationOnce(() => new Promise((resolve) => { finish = resolve }))
    await act(async () => getButton(container, 'Đẩy lên Google Sheet').click())
    await editCaseNo(container, '03/2026/TLST-HS')
    await act(async () => finish({ url: 'https://sheet.test/1' }))
    expect(warns()).toBe(true)

    // Nothing changed during the next push, so everything is exported
    await act(async () => getButton(container, 'Đẩy lên Google Sheet').click())
    expect(warns()).toBe(false)

    // The Word report follows the same rule
    let finishWord!: (b: Blob) => void
    mocks.reportToDocx.mockImplementationOnce(() => new Promise((resolve) => { finishWord = resolve }))
    await editCaseNo(container, '04/2026/TLST-HS')
    await act(async () => { getButton(container, 'Tải báo cáo Word').click(); await pause() })
    await editCaseNo(container, '05/2026/TLST-HS')
    await act(async () => { finishWord(new Blob(['docx'])); await pause() })
    expect(warns()).toBe(true)
    await act(async () => { getButton(container, 'Tải báo cáo Word').click(); await pause() })
    expect(warns()).toBe(false)
  })
})
