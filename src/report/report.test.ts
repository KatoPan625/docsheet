// @vitest-environment happy-dom
import { expect, it } from 'vitest'
import { reportInfo } from '../docx/parseDocx'
import { editCell } from '../merge/edit'
import { groupFiles } from '../merge/merge'
import { badDates, buildReport, caseKey, unslashedDates, type View } from './report'
import { caseTypeCode, detectRoles } from './template'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const para = (t: string) => `<?xml version="1.0"?><w:document ${W}><w:body><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:body></w:document>`

it('reads judge and unit from the report header line', () => {
  expect(reportInfo(para('Họ và tên Thẩm phán: Nguyễn Văn Mẫu        Đơn vị (1): Tòa án nhân dân Khu vực 1'))).toEqual({
    judge: 'Nguyễn Văn Mẫu',
    unit: 'Tòa án nhân dân Khu vực 1',
  })
  expect(reportInfo(para('Họ và tên Thẩm phán: Trần Thị Thử. Đơn vị (1): TAND KV1 – Tỉnh A.'))).toEqual({
    judge: 'Trần Thị Thử',
    unit: 'TAND KV1 – Tỉnh A',
  })
  expect(reportInfo(para('Họ và tên Thẩm phán: LÊ VĂN HOA'))).toEqual({ judge: 'Lê Văn Hoa', unit: undefined })
  expect(reportInfo(para('Không có dòng này'))).toEqual({})
})

it('detects role columns over a 2-line header and normalises case types', () => {
  expect(detectRoles([['STT', 'Số\nngày thụ lý', 'Loại án (2)', 'Tên vụ, việc', 'THẨM PHÁN']])).toEqual({ caseNo: 1, caseType: 2, judge: 4 })
  expect(detectRoles([['STT', 'Tên']])).toEqual({ caseNo: -1, caseType: -1, judge: -1 })
  expect(['Dân sự', 'DS', 'KDTM', 'Hôn nhân gia đình', 'XYZ'].map((v) => caseTypeCode(v))).toEqual(['DS', 'DS', 'KDTM', 'HNGĐ', 'XYZ'])
})

it('flags impossible dates only', () => {
  expect(badDates('ngày 16/4/2026, 29/02/2024')).toEqual([])
  expect(badDates('ngày 31/02/2026 và 15/13/2026, 01/01/1900')).toEqual(['31/02/2026', '15/13/2026', '01/01/1900'])
})

const H = ['STT', 'Số, ngày thụ lý', 'Loại án', 'Tên vụ', 'THẨM PHÁN']
const NO_B = '12/2025/TLST-DS\nngày 01/02/2025'
const { groups } = groupFiles([
  {
    name: 'A.docx',
    info: { judge: 'Trần An', unit: 'KV1' },
    sections: [
      {
        title: '1. Giải quyết',
        tables: [[H, ['1', '12/2025/TLST-DS ngày 01/02/2025', 'DS', 'a', 'Trần An'], ['2', '', 'HS', 'b', '']]],
      },
      { title: '2. Tạm đình chỉ', tables: [[H, ['1', '5/2020/TLST-DS ngày 31/02/2020', 'Dân sự', 'c', 'Trần An']]] },
    ],
  },
  {
    name: 'B.docx',
    info: { judge: 'Lê Bình', unit: 'KV2' },
    sections: [{ title: '1. Giải quyết', tables: [[H, ['1', NO_B, 'KDTM', 'd', 'Lê Bình']]] }],
  },
])
const view: View = { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: true }

it('builds section sheets + statistics and flags problems', () => {
  const r = buildReport(groups, view)
  expect(r.sheets.map((s) => s.name)).toEqual(['1. Giải quyết', '2. Tạm đình chỉ', 'Thống kê'])
  expect(r.total).toBe(4)
  // title, blank, header, 3 rows; info columns appended
  expect(r.sheets[0].rows[2]).toEqual([...H, 'Thẩm phán (theo báo cáo)', 'Đơn vị'])
  expect(r.sheets[0].rows[5]).toEqual(['3', NO_B, 'KDTM', 'd', 'Lê Bình', 'Lê Bình', 'KV2'])
  const msgs = r.issues.map((i) => `${i.sheet}|${i.stt}|${i.level}|${i.msg.split(':')[0]}`)
  expect(msgs).toContain('1. Giải quyết|2|error|Thiếu số, ngày thụ lý')
  expect(msgs).toContain('1. Giải quyết|2|warn|Ô thẩm phán trống (theo báo cáo')
  expect(msgs).toContain('2. Tạm đình chỉ|1|error|Ngày không hợp lệ')
  expect(msgs.filter((m) => m.includes('Trùng'))).toHaveLength(2) // same case in A and B
  const stats = r.sheets[2].rows
  expect(stats).toContainEqual(['Trần An', '2', '1', '3'])
  expect(stats).toContainEqual(['Lê Bình', '1', '0', '1'])
  expect(stats).toContainEqual(['DS', '1', '1', '2']) // "Dân sự" counted as DS
  expect(stats.filter((s) => s[0] === 'Tổng cộng')[0]).toEqual(['Tổng cộng', '3', '1', '4'])
})

it('filters and sorts before numbering', () => {
  const r = buildReport(groups, { ...view, judges: ['Lê Bình'] })
  expect(r.shown).toBe(1)
  expect(r.sheets[0].rows.slice(3)).toEqual([['1', NO_B, 'KDTM', 'd', 'Lê Bình', 'Lê Bình', 'KV2']])
  const byType = buildReport(groups, { ...view, sort: 'type', infoCols: false })
  expect(byType.sheets[0].rows.slice(3).map((x) => x[2])).toEqual(['DS', 'HS', 'KDTM'])
  expect(byType.sheets[0].rows.slice(3).map((x) => x[0])).toEqual(['1', '2', '3'])
  expect(r.options.years).toEqual(['2020', '2025', '(trống)'])
})

it('report signed by several judges: statistics use each row judge cell', () => {
  const { groups: g2 } = groupFiles([
    {
      name: 'C.docx',
      info: { judge: 'Ngô Minh Khang; Phan Thị Bích' },
      sections: [{ title: 'M', tables: [[H, ['1', '1/2025/TLST', 'DS', 'x', 'Ngô Minh Khang'], ['2', '2/2025/TLST', 'DS', 'y', 'Phan Thị Bích']]] }],
    },
  ])
  expect(buildReport(g2, view).options.judges).toEqual(['Ngô Minh Khang', 'Phan Thị Bích'])
})

it('detects date-like strings missing slashes without matching valid dates or longer digits', () => {
  expect(unslashedDates('05022025')).toEqual(['05022025'])
  expect(unslashedDates('0502/2025')).toEqual(['0502/2025'])
  expect(unslashedDates('05/022025')).toEqual(['05/022025'])
  expect(unslashedDates('5/022025')).toEqual(['5/022025'])
  expect(unslashedDates('15/42025')).toEqual(['15/42025'])
  expect(unslashedDates('ngày05022025')).toEqual(['05022025'])
  expect(unslashedDates('ngày0502/2025')).toEqual(['0502/2025'])
  expect(unslashedDates('ngày05/022025')).toEqual(['05/022025'])
  expect(unslashedDates('29022024 01011990 31122100')).toEqual(['29022024', '01011990', '31122100'])
  expect(unslashedDates('ngày05022025 và 0603/2025, 07/042025')).toEqual(['05022025', '0603/2025', '07/042025'])

  const ignored = [
    '05/02/2025',
    '16/4/2026',
    '31022025',
    '29022025',
    '05132025',
    '00022025',
    '05/002025',
    '05021989',
    '05022101',
    '12345678',
    '20250205',
    '105022025',
    '050220251',
    '0905022025',
    '001095001234',
    '10502/2025',
    '0502/20251',
    '105/022025',
    '05/0220251',
    '12/2025/TLST-DS',
    '123/2025/TLST-DS',
    '1205/2025/TLST-DS',
  ]
  for (const s of ignored) {
    expect(unslashedDates(s), s).toEqual([])
  }
})

it('warns on unconfirmed OCR cells with missing date slashes and never mutates cell text', () => {
  const box = [{ page: 0, x: 1, y: 1, w: 20, h: 10 }]
  const ocr = () => ({ conf: 92, src: box })
  const baseFiles = [
    {
      name: 'scan-mau.pdf',
      info: { judge: 'Phạm Văn Giả' },
      sections: [
        {
          title: '1. Giải quyết',
          tables: [
            [
              H,
              ['1', '1/2025/TLST-DS ngày05022025', 'DS', 'vụ 1', 'Phạm Văn Giả'],
              ['2', '2/2025/TLST-DS 0502/2025', 'DS', 'vụ 2', 'Phạm Văn Giả'],
              ['3', '3/2025/TLST-DS 05/022025', 'DS', 'vụ 3', 'Phạm Văn Giả'],
              ['4', '4/2025/TLST-DS ngày 05/02/2025', 'DS', 'vụ 4', 'Phạm Văn Giả'],
              ['5', '5/2025/TLST-DS 105022025', 'DS', 'vụ 5', 'Phạm Văn Giả'],
              ['6', '6/2025/TLST-DS 05022025', 'DS', 'vụ 6', 'Phạm Văn Giả'],
            ],
          ],
          confs: [
            [
              [],
              [undefined, ocr(), ocr(), ocr(), ocr()],
              [undefined, ocr(), ocr(), ocr(), ocr()],
              [undefined, ocr(), ocr(), ocr(), ocr()],
              [undefined, ocr(), ocr(), ocr(), ocr()],
              [undefined, ocr(), ocr(), ocr(), ocr()],
              [undefined, undefined, ocr(), ocr(), ocr()],
            ],
          ],
        },
      ],
    },
    {
      name: 'thuong-mau.docx',
      info: { judge: 'Đỗ Thị Giả' },
      sections: [
        {
          title: '1. Giải quyết',
          tables: [[H, ['1', '7/2025/TLST-DS 05022025', 'DS', 'vụ 7', 'Đỗ Thị Giả']]],
        },
      ],
    },
  ]

  const report = buildReport(groupFiles(baseFiles).groups, { ...view, infoCols: false })
  const slashWarns = report.issues.filter((i) => i.msg.startsWith('Ngày có thể thiếu dấu gạch:'))
  expect(slashWarns.map((i) => `${i.stt}|${i.level}|${i.msg}`)).toEqual([
    '1|warn|Ngày có thể thiếu dấu gạch: 05022025',
    '2|warn|Ngày có thể thiếu dấu gạch: 0502/2025',
    '3|warn|Ngày có thể thiếu dấu gạch: 05/022025',
  ])
  // Never auto-fix cell values
  expect(report.sheets[0].rows[3][1]).toBe('1/2025/TLST-DS ngày05022025')
  expect(report.sheets[0].rows[4][1]).toBe('2/2025/TLST-DS 0502/2025')
  expect(report.sheets[0].rows[5][1]).toBe('3/2025/TLST-DS 05/022025')

  // Confirmed/edited OCR cells (conf cleared, src preserved) stop warning
  const origin = { file: 0, section: 0, table: 0, row: 1 }
  const confirmedSame = editCell(baseFiles, origin, 1, '1/2025/TLST-DS ngày05022025')
  const confirmedFixed = editCell(confirmedSame, { ...origin, row: 2 }, 1, '2/2025/TLST-DS 05/02/2025')
  const afterReport = buildReport(groupFiles(confirmedFixed).groups, { ...view, infoCols: false })
  const afterSlashWarns = afterReport.issues.filter((i) => i.msg.startsWith('Ngày có thể thiếu dấu gạch:'))
  expect(afterSlashWarns.map((i) => `${i.stt}|${i.msg}`)).toEqual([
    '3|Ngày có thể thiếu dấu gạch: 05/022025',
  ])
})

it('has no case statistics for a list of something else', () => {
  const build = (header: string[]) =>
    buildReport(groupFiles([{ name: 'a.docx', sections: [{ title: 'Mục', tables: [[header, ['1', 'Nguyễn Văn Mẫu', 'Thư ký']]] }] }]).groups, view)
  const people = build(['STT', 'Họ và tên', 'Chức vụ'])
  expect([people.cases, people.info, people.sheets.map((s) => s.name)]).toEqual([false, false, ['1. Mục']])
  expect(people.sheets[0].cells?.[3][0]).toMatchObject({ col: 0 }) // its own STT can be edited
  const cases = build(['STT', 'Đương sự', 'Loại án'])
  expect([cases.cases, cases.sheets.length]).toEqual([true, 2])
})

it('checks years only where they are dates of a case', () => {
  const issues = (header: string[], row: string[]) =>
    buildReport(groupFiles([{ name: 'a.docx', sections: [{ title: 'Mẫu', tables: [[header, row]] }] }]).groups, view).issues.map((i) => i.msg)
  expect(issues(['STT', 'Họ và tên', 'Ngày sinh'], ['1', 'Nguyễn Văn Mẫu', '01/01/1970'])).toEqual([])
  expect(issues(['STT', 'Họ và tên', 'Ngày sinh'], ['1', 'Nguyễn Văn Mẫu', '31/02/1970'])).toEqual(['Ngày không hợp lệ: 31/02/1970'])
  expect(issues(['STT', 'Số thụ lý', 'Đương sự'], ['1', '12/2025/TLST-DS ngày 01/02/1925', 'Trần Thị Thử, sinh ngày 01/01/1960'])).toEqual(['Ngày không hợp lệ: 01/02/1925'])
})

it('counts only the cases when a list of people is opened with them', () => {
  const people = { name: 'nguoi.docx', sections: [{ title: 'Nhân sự', tables: [[['STT', 'Họ và tên'], ['1', 'Phạm Mẫu'], ['2', 'Võ Mẫu']]] }] }
  const r = buildReport([...groups, ...groupFiles([people]).groups], view)
  expect(r).toMatchObject({ shown: 4, total: 4, options: { judges: ['Lê Bình', 'Trần An'] } })
  expect(r.sheets.map((s) => s.name)).toEqual(['1. Giải quyết', '2. Tạm đình chỉ', '3. Nhân sự', 'Thống kê'])
  expect(r.sheets.at(-1)!.rows[2]).toEqual(['Thẩm phán', '1. Giải quyết', '2. Tạm đình chỉ', 'Tổng'])
})

it('counts a case list whose number heading it does not know', () => {
  const list = (title: string, heading: string, row: string[]) => ({ title, tables: [[['STT', heading, 'Đương sự'], row]] })
  const r = buildReport(groupFiles([{ name: 'a.docx', sections: [list('DS', 'Số thụ lý', ['1', '21/2026/TLST-DS', 'Mẫu']), list('HS', 'Số TL', ['2', '22/2026/TLST-HS', 'Thử']), list('HC', 'Số TL', ['3', '7', 'Giả']), { title: 'Khác', tables: [[['STT', 'Số', 'Tội danh'], ['4', '8/2026/tlst-hs', 'Mẫu']]] }] }]).groups, view)
  expect(r).toMatchObject({ shown: 4, total: 4 })
})

it('reads the same number and date with or without spaces', () => {
  expect(caseKey('7 ngày 12 / 03 / 2026')).toBe(caseKey('7 ngày 12/3/2026'))
  expect(caseKey('7ngày12/3/2026')).toBe(caseKey('7 ngày 12/3/2026'))
  expect(caseKey('1 ngày 12/3/2026')).not.toBe(caseKey('11 ngày 2/3/2026'))
})

it('counts a case list known only by its party headings', () => {
  const list = (title: string, ...tables: string[][]) => ({ title, tables: [tables] })
  const main = list('Án dân sự', ['STT', 'Số thụ lý', 'Đương sự'], ['1', '24/2026/TLST-DS', 'Mẫu A'])
  const total = (other: { title: string; tables: string[][][] }) => buildReport(groupFiles([{ name: 'a.xlsx', sections: [main, other] }]).groups, { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false }).total
  expect(total(list('Sheet2', ['STT', 'Số hồ sơ', 'Người khởi kiện', 'Người bị kiện'], ['1', '51/2026', 'Mẫu B', 'Mẫu C']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số hồ sơ', 'Vụ việc'], ['1', '22/2026', 'Mẫu B']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Tội danh', 'Tổng số'], ['1', 'Trộm cắp', '12']))).toBe(1)
  expect(total(list('Sheet2', ['STT', 'Số BA', 'Ngày xử', 'Tranh chấp'], ['1', '42', '18/3/2026', 'Vay tài sản']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số hồ sơ', 'Quan hệ pháp luật'], ['1', '23/DS', 'Hợp đồng vay']))).toBe(2)
  expect(total(list('Án đưa ra xét xử', ['STT', 'Số hồ sơ', 'Ngày xét xử', 'Nội dung'], ['1', '52/DS', '20/04/2026', 'Vay tài sản']))).toBe(2)
  expect(total(list('Lịch xét xử', ['STT', 'Ngày xét xử', 'Vụ kiện', 'Phòng xử'], ['1', '11/12/2026', 'Mẫu B - Mẫu C', '2']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số TLST', 'Họ tên'], ['1', '7', 'Mẫu B']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số án', 'Họ tên'], ['1', '7', 'Mẫu B']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số hồ sơ', 'Tranh chấp', 'Tổng số tiền'], ['1', '82/DS', 'Vay tài sản', '5000000']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số quyết định', 'Nội dung'], ['1', '83/QĐST-HNGĐ', 'Công nhận thuận tình ly hôn']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Số quyết định', 'Ngày ban hành', 'Lý do đình chỉ'], ['1', '84/2026', '15/03/2026', 'Rút đơn']))).toBe(2)
  expect(total(list('Sheet2', ['STT', 'Tranh chấp', 'Tổng số tiền'], ['1', 'Vay tài sản', '5000000']))).toBe(1)
  expect(total(list('Sheet2', ['STT', 'Người nhận', 'Nội dung'], ['1', 'Mẫu A', 'Giao 83/QĐST-DS']))).toBe(1)
  expect(total(list('Sheet2', ['STT', 'Số văn bản', 'Nội dung'], ['1', '12/KH-VKST', 'Kế hoạch mẫu']))).toBe(1)
  // a list left out of the total is named, never dropped silently
  expect(buildReport(groupFiles([{ name: 'a.xlsx', sections: [main, list('Cán bộ', ['STT', 'Họ tên'], ['1', 'Mẫu B'], ['2', 'Mẫu C'])] }]).groups, { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false }).uncounted).toEqual([{ name: '2. Cán bộ', rows: 2 }])
  // a score sheet names cases in its title only
  expect(total(list('Xét xử các vụ án hình sự', ['STT', 'Công việc', 'Điểm'], ['1', 'Mẫu B', '10']))).toBe(1)
  expect(total(list('Kết quả rà soát', ['STT', 'Nhóm vụ, việc', 'Tổng số'], ['1', 'Nhóm 1', '736']))).toBe(1)
  expect(total(list('Cán bộ Tòa án', ['STT', 'Họ tên', 'Chức vụ'], ['1', 'Mẫu B', 'Thư ký']))).toBe(1)
})

it('takes a year that a narrow cell cut as the same year', () => {
  expect(caseKey('9045| 10/10/202 6')).toBe(caseKey('9045 ngày 10/10/2026'))
  expect(caseKey('12/3/2026 5')).not.toBe(caseKey('12/3/2026'))
  expect(caseKey('1 12/3/20 26')).toBe(caseKey('1 12/3/2026'))
  expect(caseKey('1 12/3/20 26')).not.toBe(caseKey('11 2/3/20 26'))
  expect(caseKey('12/3/20 26/4/21')).not.toBe(caseKey('12/3/2026/4/21'))
  expect(caseKey('7/202 6/TLST-DS')).toBe(caseKey('7/2026/TLST-DS'))
  const { groups } = groupFiles([{ name: 'Mẫu.xlsx', sections: [{ title: 'Phụ lục', tables: [[['STT', 'Số thụ lý', 'Đương sự'], ['1', '9046 11/10/202 6', 'Mẫu A']]] }] }])
  expect(buildReport(groups, view).options.years).toEqual(['2026'])
})

it('names at most five of the other places of a repeated case number', () => {
  const rows = Array.from({ length: 40 }, (_, i) => [String(i + 1), '9/2026/TLST-DS', `Mẫu ${i + 1}`])
  const { groups } = groupFiles([{ name: 'Mẫu.xlsx', sections: [{ title: 'Phụ lục', tables: [[['STT', 'Số thụ lý', 'Đương sự'], ...rows]] }] }])
  const notes = buildReport(groups, view).sheets[0].marks!.map((m) => m.msg).filter((m) => m.startsWith('Trùng số'))
  expect(notes).toHaveLength(40)
  for (const note of [notes[0], notes[39]]) {
    expect(note.split('; ')).toHaveLength(6)
    expect(note).toContain('và 34 chỗ khác')
  }
})

it('names a column once when its heading spans several lines', () => {
  const table = [['STT', 'Số thụ lý', 'Kết quả'], ['STT', 'Số thụ lý', 'Tù'], ['1', '9/2026/TLST-HS ngày 31/02/2026', 'x']]
  const { groups } = groupFiles([{ name: 'Mẫu.xlsx', sections: [{ title: 'Phụ lục', tables: [table] }] }])
  expect(buildReport(groups, view).issues.map((i) => i.column)).toContain('Số thụ lý')
})

it('counts cases that appendices repeat once, and does not call them duplicates', () => {
  const list = (title: string, ...nos: string[]) => ({ title, tables: [[['STT', 'Số, ngày thụ lý', 'Thẩm phán'], ...nos.map((n, i) => [String(i + 1), `${n}/2026/TLST-DS`, 'Lê Mẫu'])]] })
  const view: View = { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false }
  const build = (...sections: ReturnType<typeof list>[]) => buildReport(groupFiles([{ name: 'a.pdf', sections }]).groups, view)
  const r = build(list('Danh sách chính', '9901', '9902', '9903'), list('Phụ lục 01 - Sở Mẫu', '9901', '9902'), list('Phụ lục 02 - Sở Thử', '9902', '9903', '9903'))
  expect(r.total).toBe(3)
  expect(r.uncounted).toEqual([{ name: '2 phụ lục lặp lại hồ sơ của danh sách chính', rows: 5 }])
  expect(r.issues.map((i) => [i.sheet[0], i.stt])).toEqual([['3', '2'], ['3', '3']]) // twice in one appendix is still a duplicate
  // a typed appendix with one more case is counted
  expect(build(list('Danh sách chính', '9901', '9902'), list('Phụ lục 01', '9901', '9909')).total).toBe(4)
  const noNumber = list('Phụ lục 01', '9901')
  noNumber.tables[0].push(['2', '', 'Trần Thử'])
  noNumber.tables[0].forEach((r, i) => r.push(i ? 'Mẫu A - Mẫu B' : 'Đương sự'))
  expect(build(list('Danh sách chính', '9901'), noNumber).total).toBe(3)
  // appendices with cases of their own are counted
  expect(build(list('Danh sách chính', '9901'), list('Phụ lục 01', '9902', '9903')).total).toBe(3)
  expect(build(list('Phụ lục 01', '9901'), list('Phụ lục 02', '9902')).total).toBe(2)
})

it('does not ask to look again at an unsure cell whose text the column repeats', () => {
  const src = [{ page: 0, x: 0, y: 0, w: 1, h: 1 }]
  const cells = [...Array(6).fill(['KV10', 90]), ['KV10', 30], ['KV16', 30]] as [string, number][]
  const section = {
    title: 'A', tables: [[['STT', 'Khu vực', 'Số, ngày thụ lý'], ...cells.map(([v], i) => [String(i + 1), v, `990${i}/2026/TLST-DS`])]],
    confs: [[[], ...cells.map(([, conf]) => [{ conf: 20, src }, { conf, src }])]],
  }
  const r = buildReport(groupFiles([{ name: 'a.pdf', sections: [section] }]).groups, { judges: [], caseTypes: [], years: [], sort: 'original', infoCols: false })
  expect(r.issues.map((i) => i.stt)).toEqual(['8'])
})
