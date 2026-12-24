import { describe, expect, it } from 'vitest'
import type { SourceFile } from '../merge/merge'
import { applyJudgeFixes, closestJudge, findJudgeFixes, namesInTextFiles, parseJudgeNames } from './judgeNames'
import { COURT_REPORT } from './template'

const known = ['Lê Văn Mẫu', 'Trần Thị Thử', 'Nguyễn Văn Hùng', 'Nguyễn Văn Hưng']
const src = [{ page: 0, x: 1, y: 1, w: 9, h: 9 }]
const file = (judges: string[], info = {}, ocr = true) => ({
  name: 'mau.pdf',
  info,
  ...(ocr && { ocr: { pagesOcred: 1 } }),
  sections: [{
    title: 'Án',
    tables: [[['STT', 'Số thụ lý', 'Đương sự', 'THẨM PHÁN'], ...judges.map((j, i) => [String(i + 1), `0${i + 1}/2026`, 'Lê Văn Mâu', j])]],
    confs: ocr ? [[[], ...judges.map(() => [])]] : undefined,
  }],
}) as SourceFile & { ocr?: { pagesOcred: number } }

describe('closestJudge', () => {
  it('finds a name with wrong tone marks, or with one wrong letter', () => {
    expect(closestJudge('Lê  Vãn Mẩu', known)).toEqual({ name: 'Lê Văn Mẫu', marksOnly: true })
    expect(closestJudge('Trần Thi Thứ', known)).toEqual({ name: 'Trần Thị Thử', marksOnly: true })
    expect(closestJudge('Trần Thị Thừa', known)).toEqual({ name: 'Trần Thị Thử', marksOnly: false })
  })

  it('stays silent for a known name, another person, or two equally close names', () => {
    expect(['LÊ VĂN MẪU', 'Phạm Thị Lan', '', 'Nguyễn Văn Hung'].map((n) => closestJudge(n, known))).toEqual([undefined, undefined, undefined, undefined])
  })
})

it('reads a pasted list and drops what is not a full name', () => {
  expect(parseJudgeNames('1. Lê Văn Mẫu\nTHẨM PHÁN TRẦN THỊ THỬ\nlê văn mẫu\n\nLê Văn Mẫu; Phạm Lan\nTổng số 12')).toEqual(['Lê Văn Mẫu', 'Trần Thị Thử', 'Phạm Lan'])
})

it('fixes every case and the header line of a misread judge, in the judge column only', () => {
  const files = [file(['Lê Vãn Mẫu', 'Trần Thị Thử', 'Lê Vãn Mẫu'], { judge: 'Lê Vãn Mẫu; Trần Thị Thử' })]
  const fixes = findJudgeFixes(files, known, COURT_REPORT)
  expect(fixes).toMatchObject([{ from: 'Lê Vãn Mẫu', to: 'Lê Văn Mẫu', marksOnly: true, files: [0] }])
  expect(fixes[0].cells).toHaveLength(2)
  const [fixed] = applyJudgeFixes(files, fixes)
  expect(fixed.sections[0].tables[0].map((r) => r[3])).toEqual(['THẨM PHÁN', 'Lê Văn Mẫu', 'Trần Thị Thử', 'Lê Văn Mẫu'])
  expect(fixed.sections[0].tables[0][1][2]).toBe('Lê Văn Mâu')
  expect(fixed.info?.judge).toBe('Lê Văn Mẫu; Trần Thị Thử')
  expect(findJudgeFixes([fixed], known, COURT_REPORT)).toEqual([])
})

it('leaves text files and cells the user already edited alone', () => {
  const edited = file(['Lê Vãn Mẫu'])
  edited.sections[0].confs = [[[], [undefined, undefined, undefined, { src }]]]
  expect(findJudgeFixes([edited, file(['Lê Vãn Mẫu'], {}, false)], known, COURT_REPORT)).toEqual([])
})

it('takes names from text files, not from scans', () => {
  expect(namesInTextFiles([file(['Lê Văn Mẫu', 'Lê Văn Mẫu', ''], { judge: 'Trần Thị Thử' }, false), file(['Phạm Thị Lan'])], COURT_REPORT)).toEqual(['Trần Thị Thử', 'Lê Văn Mẫu'])
})
