// @vitest-environment happy-dom
import { expect, it } from 'vitest'
import { reportInfo } from '../docx/parseDocx'
import { editCell } from '../merge/edit'
import { groupFiles } from '../merge/merge'
import { badDates, buildReport, unslashedDates, type View } from './report'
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
