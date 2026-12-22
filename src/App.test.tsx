// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import App from './App'
import type { DocResult } from './extract'
import { COURT_CONFIG } from './report/template'
import { CORRUPT_NOTICE, STORAGE_KEY } from './report/templateStorage'

const mocks = vi.hoisted(() => ({
  documentToDocx: vi.fn<(file: File, opts?: unknown) => Promise<{ blob: Blob }>>(),
  download: vi.fn<(blob: Blob, name: string) => void>(),
  readDocument: vi.fn<(file: File, allowed?: string[], opts?: unknown) => Promise<DocResult>>(),
  readReportXlsx: vi.fn<(data: ArrayBuffer, template?: unknown) => Promise<DocResult>>(),
  documentToMarkdown: vi.fn<(file: File, opts?: unknown) => Promise<{ markdown: string }>>(),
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

vi.mock('./extract/documentToMarkdown', () => ({
  documentToMarkdown: mocks.documentToMarkdown,
}))

vi.mock('./report/cellCrop', () => ({
  cropCellBoxes: mocks.cropCellBoxes,
}))

vi.mock('./google/sheets', () => ({
  googleConfigured: () => false,
  pushToGoogleSheet: vi.fn(),
}))

function getButton(container: HTMLElement, text: string): HTMLButtonElement {
  const btn = Array.from(container.querySelectorAll('button')).find((b) => b.textContent?.trim() === text)
  if (!btn) throw new Error(`Không tìm thấy nút "${text}"`)
  return btn
}

async function selectFiles(input: HTMLInputElement, files: File[]) {
  Object.defineProperty(input, 'files', { value: files, configurable: true })
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }))
    await new Promise((r) => setTimeout(r, 15))
  })
}

async function setInputValue(el: HTMLInputElement | HTMLTextAreaElement, value: string) {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set
  await act(async () => {
    setter?.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })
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

  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    localStorage.clear()
    mocks.download.mockReset()
    mocks.readDocument.mockReset()
    mocks.readReportXlsx.mockReset()
    mocks.documentToMarkdown.mockReset()
    mocks.documentToDocx.mockReset()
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

  it('H2: reads .xlsx via readReportXlsx and shows "Tải .md" for single file and tableless .docx', async () => {
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const xlsxFile = new File(['xlsx'], 'bao-cao-cu.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const docxFile = new File(['docx'], 'cong-van.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })

    mocks.readReportXlsx.mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS'))
    await selectFiles(convertInput, [xlsxFile])
    expect(mocks.readReportXlsx).toHaveBeenCalledTimes(1)
    expect(container.querySelector('section.card.merged')?.textContent).toContain('bao-cao-cu.xlsx')

    // Clear and test single .docx file — "Tải .md" must still be visible inside ReportPanel
    await act(async () => {
      getButton(container, 'Xóa tất cả').click()
    })
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS'))
    mocks.documentToMarkdown.mockResolvedValueOnce({ markdown: '# Công văn mẫu' })
    await selectFiles(convertInput, [docxFile])
    expect(container.textContent).not.toContain('Tải Word')
    const mdBtnSingle = getButton(container, 'Tải Markdown')
    await act(async () => {
      mdBtnSingle.click()
      await new Promise((r) => setTimeout(r, 10))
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
    await selectFiles(convertInput, [noTableDocx])
    const errorCard = Array.from(container.querySelectorAll('section.card')).find((c) =>
      c.textContent?.includes('khong-bang.docx'),
    ) as HTMLElement
    expect(errorCard.textContent).toContain('Không tìm thấy bảng nào')
    const mdBtnErr = getButton(errorCard, 'Tải Markdown')
    await act(async () => {
      mdBtnErr.click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(errorCard.textContent).toContain('Lỗi đọc Markdown giả lập')
  })

  it('offers Word beside Markdown for a tableless PDF and allows retry', async () => {
    const input = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const file = new File([], 'mau.PDF')
    mocks.readDocument.mockRejectedValueOnce(new Error('Không tìm thấy bảng'))
    await selectFiles(input, [file])
    expect(getButton(container, 'Tải Markdown')).toBeTruthy()
    const button = getButton(container, 'Tải Word')
    const blob = new Blob(['test'])
    let finish!: (value: { blob: Blob }) => void
    mocks.documentToDocx.mockRejectedValueOnce(new Error('Lỗi tạo Word'))
      .mockImplementationOnce(() => new Promise(resolve => { finish = resolve }))
    await act(async () => button.click())
    expect(container.textContent).toContain('Lỗi tạo Word')
    await act(async () => button.click())
    expect(getButton(container, 'Đang tạo Word…').disabled).toBe(true)
    await act(async () => finish({ blob }))
    expect(button.disabled).toBe(false)
    expect(mocks.documentToDocx).toHaveBeenCalledWith(file, expect.any(Object))
    expect(mocks.download).toHaveBeenCalledWith(blob, 'mau.docx')
  })

  it('H3: compares two report periods with multiple files, warnings, previews, and removal', async () => {
    await act(async () => {
      getButton(container, 'So sánh').click()
    })
    await act(async () => {
      getButton(container, 'Hai kỳ báo cáo').click()
    })

    const inputs = Array.from(container.querySelectorAll('.period-compare input[type="file"]')) as HTMLInputElement[]
    expect(inputs).toHaveLength(2)

    mocks.readReportXlsx
      .mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS', 'Trần Thị A'))
      .mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS', 'Lê Văn B'))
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

    await selectFiles(inputs[0], [beforeFile1, beforeFile2])
    await selectFiles(inputs[1], [afterFile])

    expect(container.textContent).toContain('Kỳ trước: ky-truoc-2.docx')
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
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const pdf1 = new File(['pdf1'], 'scan-1.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-2.pdf', { type: 'application/pdf' })

    // conf = 50 triggers low-confidence OCR warning, src enables image crop
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('12/2026/TLST-HS', 'Ngô Văn D', 50, true))
      .mockResolvedValueOnce(makeDocResult('13/2026/TLST-HS', 'Đỗ Thị E', 95, true))

    await selectFiles(convertInput, [pdf1, pdf2])

    // Open the flagged row from "Kiểm tra dữ liệu"
    const issueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    expect(issueRow).toBeTruthy()
    await act(async () => {
      issueRow.click()
      await new Promise((r) => setTimeout(r, 15))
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
      await new Promise((r) => setTimeout(r, 15))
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
      await new Promise((r) => setTimeout(r, 10))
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

    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    mocks.readDocument.mockResolvedValueOnce(makeDocResult('05/2026/TLST-HS'))
    await selectFiles(convertInput, [new File(['x'], 'mau.docx')])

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
    const convertInput = container.querySelector('input[accept=".docx,.pdf,.xlsx"]') as HTMLInputElement
    const pdf1 = new File(['pdf1'], 'scan-a.pdf', { type: 'application/pdf' })
    const pdf2 = new File(['pdf2'], 'scan-b.pdf', { type: 'application/pdf' })
    const pdf3 = new File(['pdf3'], 'scan-c.pdf', { type: 'application/pdf' })

    // All three have low-confidence OCR warning on col 1 (Số thụ lý)
    mocks.readDocument
      .mockResolvedValueOnce(makeDocResult('01/2026/TLST-HS', 'An', 40, true))
      .mockResolvedValueOnce(makeDocResult('02/2026/TLST-HS', 'Bình', 45, true))
      .mockResolvedValueOnce(makeDocResult('03/2026/TLST-HS', 'Chi', 50, true))

    await selectFiles(convertInput, [pdf1, pdf2, pdf3])

    // Open row 1 (STT 1) from "Kiểm tra dữ liệu"
    const firstIssueRow = container.querySelector('details.issues tr.clickable') as HTMLTableRowElement
    await act(async () => {
      firstIssueRow.click()
      await new Promise((r) => setTimeout(r, 15))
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
      await new Promise((r) => setTimeout(r, 10))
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
      await new Promise((r) => setTimeout(r, 10))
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
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(container.textContent).toContain('31/02/2026')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('01/2026/TLST-HS')

    // 4. "Lưu và xem ô tiếp" saves row 1 (clears warning) and moves to row 2
    await setInputValue(dialog.querySelector('textarea') as HTMLTextAreaElement, '01/2026/TLST-DS')
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await new Promise((r) => setTimeout(r, 10))
    })
    expect(container.textContent).toContain('01/2026/TLST-DS')
    expect((dialog.querySelector('textarea') as HTMLTextAreaElement).value).toBe('02/2026/TLST-HS')

    // 5. Save row 2 (clears warning) -> only row 3 remains flagged
    await act(async () => {
      getButton(dialog, 'Lưu và xem ô tiếp').click()
      await new Promise((r) => setTimeout(r, 10))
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
})
