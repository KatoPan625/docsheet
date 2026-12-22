import { expect, it } from 'vitest'
import { pagesToItems, type PageLayout, type TextBox } from '../pdf/layout'
import { itemsToMarkdown } from './markdown'
import { orderImageText } from './orderImageText'

const word = (str: string, x: number, y: number, conf = 90): TextBox =>
  ({ str, x, y, h: 10, w: 12, bold: false, conf })
const page = (items: TextBox[]): PageLayout => ({ width: 300, height: 300, items, hLines: [], vLines: [] })
const read = (items: TextBox[]) =>
  itemsToMarkdown(pagesToItems([orderImageText(page(items))]), { choices: true })

it('keeps paired rows together even with an extra line on the right', () => {
  const pairs = [word('Mận', 30, 50), word('50', 180, 50), word('Lê', 30, 70), word('80', 180, 70)]
  expect(read(pairs)).toBe('Mận 50  \nLê 80')
  expect(read([...pairs, word('Cuối', 180, 90)])).toBe('Mận 50  \nLê 80  \nCuối')
})

it('uses the median word center when the first word is offset', () => {
  const items = [
    word('Mận', 30, 54), word('đỏ', 45, 50), word('50', 180, 50),
    word('Lê', 30, 70), word('80', 180, 70),
  ]
  expect(read(items)).toBe('Mận đỏ 50  \nLê 80')
})

it('keeps amounts on their rows when one name has no amount', () => {
  const names = ['Mận', 'Lê', 'Táo', 'Cam', 'Ổi'].map((name, i) => word(name, 30, 50 + i * 20))
  const amounts = [word('50', 180, 50), word('80', 180, 70), word('60', 180, 110), word('90', 180, 130)]
  expect(read([...names, ...amounts])).toBe('Mận 50  \nLê 80  \nTáo  \nCam 60  \nỔi 90')
})

it('uses the shorter column and includes the 60% and 0.35 height boundaries', () => {
  const names = ['Mận', 'Lê', 'Táo', 'Cam', 'Ổi', 'Đào'].map((name, i) => word(name, 30, 50 + i * 20))
  const amounts = (shift: number) => [50, 70, 90 + shift, 116, 136].map((y, i) => word(String(i), 180, y))
  expect(read([...names, ...amounts(3.5)])).toContain('Táo 2')
  expect(read([...names, ...amounts(4)])).toContain('Đào  \n0  \n1')
})

it('reads staggered independent columns from left to right', () => {
  const items = [word('Mận', 30, 50), word('50', 180, 56), word('Lê', 30, 70), word('80', 180, 76)]
  expect(read(items)).toBe('Mận  \nLê  \n50  \n80')
})

it('leaves ruled tables untouched', () => {
  const grid = {
    ...page([word('Cột', 30, 50)]),
    hLines: [30, 70, 110].map(y => ({ y, x1: 20, x2: 220 })),
    vLines: [20, 120, 220].map(x => ({ x, y1: 30, y2: 110 })),
  }
  expect(orderImageText(grid)).toBe(grid)
})

it('keeps weak labels and removes controls only in consecutive choices', () => {
  const rows = ['Oa', '© b..', '☐ c.', '1d.'].flatMap((s, i) =>
    [word(s, 30, 50 + i * 20, 12), word('Màu*', 55, 50 + i * 20)])
  expect(read(rows)).toBe(['a', 'b', 'c', 'd'].map(c => '- ' + c + '. Màu\\*').join('\n'))
  expect(read([word('O là chữ', 30, 50), word('a là biến', 30, 70), word('O b.. Lẻ', 30, 90)]))
    .toBe('O là chữ  \na là biến  \nO b.. Lẻ')
})

it('fills only one aligned gap between known labels', () => {
  const gap = (x: number, end: string) => read([
    word('a.', 30, 50), word('Tre', 55, 50), word('Trúc', x, 70),
    word(end, 30, 90), word('Mai', 55, 90),
  ])
  expect(gap(56, 'c.')).toBe('- a. Tre\n- b. Trúc\n- c. Mai')
  expect(gap(30, 'c.')).not.toContain('b.')
  expect(gap(55, 'd.')).not.toContain('b.')
})
