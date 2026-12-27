// @vitest-environment happy-dom
import { expect, it, vi } from 'vitest'
import { download } from './download'

it('takes a double click on a download button as one click', () => {
  vi.useFakeTimers()
  URL.createObjectURL = () => 'blob:mau'
  URL.revokeObjectURL = () => {}
  const click = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {})
  const blob = new Blob(['a'])
  document.body.innerHTML = '<button id="a">Tải Excel</button><button id="b">Xem</button>'
  let seen = 0
  document.body.addEventListener('click', () => seen++)
  const press = (id: string, detail: number) => document.getElementById(id)!.dispatchEvent(new MouseEvent('click', { detail, bubbles: true }))
  press('a', 1)
  press('a', 2)
  expect(seen).toBe(1)
  press('a', 1)
  press('b', 2) // other buttons may be pressed quickly
  expect(seen).toBe(3)
  // two files with one name are both saved
  download(blob, 'a.xlsx')
  download(blob, 'a.xlsx')
  expect(click).toHaveBeenCalledTimes(2)
  vi.useRealTimers()
})
