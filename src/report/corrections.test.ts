import { describe, expect, it } from 'vitest'
import type { SourceFile } from '../merge/merge'
import {
  addRememberedRule,
  applyRule,
  correctionOf,
  describeMatchCell,
  findSimilar,
  MAX_REMEMBERED_RULES,
  parseRememberedRules,
  removeRememberedRule,
} from './corrections'

const box = [{ page: 0, x: 1, y: 2, w: 30, h: 12 }]

describe('correctionOf', () => {
  it('extracts 1–3 contiguous differing words with same word count and NFC normalization', () => {
    expect(correctionOf('Hinh sự', 'Hình sự')).toEqual({ from: 'Hinh', to: 'Hình' })
    expect(correctionOf('Toa an huyen', 'Tòa án huyện')).toEqual({ from: 'Toa an huyen', to: 'Tòa án huyện' })
    // NFD vs NFC representing the exact same text returns undefined
    const nfd = 'Hình sự'.normalize('NFD')
    const nfc = 'Hình sự'.normalize('NFC')
    expect(correctionOf(nfd, nfc)).toBeUndefined()
    // Case-sensitive
    expect(correctionOf('hình sự', 'Hình sự')).toEqual({ from: 'hình', to: 'Hình' })
    // Trims matching surrounding punctuation
    expect(correctionOf('Án (Hinh su).', 'Án (Hình sự).')).toEqual({ from: 'Hinh su', to: 'Hình sự' })
  })

  it('rejects unequal word count, >3 words, non-contiguous diffs, digits, empty, or whitespace-only changes', () => {
    expect(correctionOf('Hinh sự sơ thẩm', 'Hình sự')).toBeUndefined()
    expect(correctionOf('a b c d', 'A B C D')).toBeUndefined()
    expect(correctionOf('a x b', 'A x B')).toBeUndefined()
    expect(correctionOf('Hinh1 sự', 'Hình1 sự')).toBeUndefined()
    expect(correctionOf('Hinh sự', 'Hình2 sự')).toBeUndefined()
    expect(correctionOf('', 'Hình')).toBeUndefined()
    expect(correctionOf('Hình   sự', 'Hình sự')).toBeUndefined()
  })
})

describe('findSimilar and applyRule', () => {
  function makeFiles(): SourceFile[] {
    return [
      {
        name: 'mau.pdf',
        sections: [
          {
            title: 'I. Hình sự',
            tables: [
              [
                ['STT', 'Số thụ lý', 'Loại án', 'Ghi chú'],
                ['1', '01/2026/TLST-HS', 'Hinh', 'Tranh chấp Hinh sự'],
                ['2', '02/2026/TLST-HS', 'Hinh'.normalize('NFD'), 'Đã xác nhận Hinh'],
                ['3', '03/2026/TLST-HS', 'Không OCR Hinh', 'Án Hinh2 và 12/2026/Hinh'],
                ['4', '04/2026/TLST-HS', 'Bánh', 'Chứa (Hinh), tỉ lệ tỉnh Hinh 2026'],
                ['5', '05/2026/TLST-HS', 'Hinh', 'Án Hinh sự'],
              ],
            ],
            confs: [
              [
                [],
                [undefined, { conf: 80, src: box }, { conf: 60, src: box }, { conf: 70, src: box }],
                [undefined, { conf: 80, src: box }, { conf: 55, src: box }, { src: box }], // col 3 confirmed (no conf)
                [undefined, { conf: 80, src: box }, undefined, { conf: 60, src: box }], // col 2 not OCR, col 3 has digits
                [undefined, { conf: 80, src: box }, { conf: 60, src: box }, { conf: 60, src: box }],
                [undefined, { conf: 80, src: box }, { conf: 60, src: box }, { conf: 60, src: box }],
              ],
            ],
          },
        ],
      },
    ]
  }

  it('matches only unconfirmed OCR data cells on Unicode word boundaries and skips digit-attached spans', () => {
    const files = makeFiles()
    const matches = findSimilar(files, { from: 'Hinh', to: 'Hình' }, {
      origin: { file: 0, section: 0, table: 0, row: 1 },
      col: 2,
      cellText: 'Hinh',
    })

    const keys = matches.map((m) => `${m.origin.row}:${m.col}:${m.exact ? 'E' : 'P'}`)
    expect(keys).toEqual([
      '1:3:P', // "Tranh chấp Hinh sự"
      '2:2:E', // NFD "Hinh" matches NFC rule and is exact
      '4:3:P', // "(Hinh)" and "Hinh 2026" (digit separated by space)
      '5:2:E', // exact "Hinh"
      '5:3:P', // "Án Hinh sự"
    ])

    const spanMatch = matches.find((m) => m.origin.row === 4 && m.col === 3)!
    expect(spanMatch.after).toBe('Chứa (Hình), tỉ lệ tỉnh Hình 2026')
    expect(describeMatchCell(files, spanMatch)).toEqual({
      section: 'I. Hình sự',
      stt: '4',
      column: 'Ghi chú',
    })

    // Rule containing Unicode partial word must not match inside "tỉnh" or "Bánh",
    // while still matching standalone "tỉ" in "tỉ lệ".
    expect(findSimilar(files, { from: 'nh', to: 'n' })).toEqual([])
    const tiMatches = findSimilar(files, { from: 'tỉ', to: 'tị' })
    expect(tiMatches).toHaveLength(1)
    expect(tiMatches[0].after).toBe('Chứa (Hinh), tị lệ tỉnh Hinh 2026')
    // Rule containing digits returns empty
    expect(findSimilar(files, { from: 'Hinh2', to: 'Hình2' })).toEqual([])
  })

  it('applies selected matches immutably via editCell and clears conf while preserving src', () => {
    const files = makeFiles()
    const matches = findSimilar(files, { from: 'Hinh', to: 'Hình' })
    const exactOnly = matches.filter((m) => m.exact)
    expect(exactOnly.length).toBeGreaterThanOrEqual(2)

    const updated = applyRule(files, exactOnly)
    expect(updated).not.toBe(files)
    expect(files[0].sections[0].tables[0][5][2]).toBe('Hinh')
    expect(files[0].sections[0].confs?.[0][5][2]?.conf).toBe(60)
    expect(updated[0].sections[0].tables[0][5][2]).toBe('Hình')
    expect(updated[0].sections[0].confs?.[0][5][2]).toEqual({ src: box })
  })
})

describe('remembered rules storage helpers', () => {
  it('validates types, rejects digits/invalid JSON, deduplicates, and caps at 200 rules', () => {
    expect(parseRememberedRules('{broken')).toEqual([])
    expect(parseRememberedRules('{"from":"a","to":"b"}')).toEqual([])

    const mixed = JSON.stringify([
      { from: 'Hinh', to: 'Hình' },
      { from: 'Hinh1', to: 'Hình1' },
      { from: 'a', to: 123 },
      null,
      { from: 'Dan su', to: 'Dân sự' },
      { from: 'Hinh', to: 'Hình.' },
    ])
    expect(parseRememberedRules(mixed)).toEqual([
      { from: 'Dan su', to: 'Dân sự' },
      { from: 'Hinh', to: 'Hình.' },
    ])

    let rules = [{ from: 'a', to: 'b' }]
    for (let i = 0; i < MAX_REMEMBERED_RULES + 10; i++) {
      // Encode numbers using letters so rule validation accepts them
      const tag = String(i)
        .split('')
        .map((ch) => String.fromCharCode(97 + Number(ch)))
        .join('')
      rules = addRememberedRule(rules, { from: `tu${tag}`, to: `tư${tag}` })
    }
    expect(rules).toHaveLength(MAX_REMEMBERED_RULES)
    const afterRemove = removeRememberedRule(rules, rules[0].from)
    expect(afterRemove).toHaveLength(MAX_REMEMBERED_RULES - 1)
  })
})
