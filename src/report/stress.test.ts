// @vitest-environment happy-dom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, expect, it, vi } from 'vitest'
import App from '../App'
import { applyRule, correctionOf, findSimilar } from './corrections'
import { createFakeIdb } from './fakeIdb'
import type { Converted } from './ReportPanel'
import { createSessionStore, restoreFiles, saveSessionEnabled, validateStoredSession } from './sessionStore'
import { mergeLists, parseSettings, settingsToJson } from './settingsFile'
import { COURT_CONFIG } from './template'

afterEach(() => {
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
  localStorage.clear()
})

const rule = { from: 'Toa an', to: 'Tòa án' }
const backup = { kind: 'docsheet-settings', version: 1, template: COURT_CONFIG }

it('rejects a truncated backup and an oversized backup before importing names', () => {
  const json = settingsToJson(COURT_CONFIG)
  expect(() => parseSettings(json.slice(0, -1))).toThrow('không phải file cài đặt')
  expect(() => parseSettings(json + ' '.repeat(1_000_000))).toThrow('quá lớn')
})

it.each([
  [{ ...COURT_CONFIG, columns: { ...COURT_CONFIG.columns, judge: [null] } }, 'columns.judge'],
  [{ ...COURT_CONFIG, caseTypes: [{ code: 'HS', labels: ['*'] }] }, 'caseTypes'],
  [{ ...COURT_CONFIG, deadlines: { rules: [], warnDays: -1, exclude: [] } }, 'warnDays'],
] as const)('rejects a damaged nested template %#', (template, field) => {
  expect(() => parseSettings(JSON.stringify({ ...backup, template }))).toThrow(field)
})

it('keeps valid entries alongside broken items and collapses NFD duplicate names', () => {
  const name = 'Đỗ Thị Mẫu'
  const settings = parseSettings(JSON.stringify({
    ...backup,
    judges: [null, name, 14, name.normalize('NFD')],
    corrections: [false, rule, { from: 'Toa an', to: 'Tòa 5' }, { from: {}, to: null }],
  }))
  expect(settings.judges).toEqual([name])
  expect(settings.corrections).toEqual([rule])
})

it('reports a failed correction import when storage is full', () => {
  const settings = parseSettings(JSON.stringify({ ...backup, judges: [], corrections: [rule] }))
  vi.spyOn(Storage.prototype, 'setItem').mockImplementation(() => {
    throw new DOMException('Storage full', 'QuotaExceededError')
  })
  // SettingsBackup displays the returned count as the number actually added.
  expect(() => mergeLists(settings)).toThrow()
})

const src = [{ page: 0, x: 11, y: 22, w: 50, h: 14 }]
function sample(text: string, first = '1'): Converted {
  const tables = [[['STT', 'Số thụ lý', 'Ghi chú'], [first, '007/2026/TLST-HS', text], ['2', '008/2026/TLST-HS', 'Khác']]]
  const confs = [[[], [undefined, undefined, { conf: 0, src }], []]]
  return { id: 1, name: 'du-lieu-thu.pdf', sections: [{ title: 'I. Hình sự', tables, confs }], info: {}, sheets: [] }
}

it('preserves reviewed OCR edits and source boxes on reopen without suggesting more edits', async () => {
  const files = [sample('Toa\nan, Toa an-02, Toa an.')]
  const matches = findSimilar(files, rule)
  expect(matches.map(m => m.after)).toEqual(['Tòa án, Toa an-02, Tòa án.'])
  const store = createSessionStore({ idb: createFakeIdb().factory })
  await store.save(applyRule(files, matches), 'tab')
  const result = await store.load()
  if (result.status !== 'ok') throw new Error(result.status)
  const restored = restoreFiles(result.session.files)
  expect(restored[0].sheets[0].rows[3][2]).toBe(matches[0].after)
  expect(restored[0].sections[0].confs?.[0][1][2]).toEqual({ src })
  expect(findSimilar(restored, { from: 'Tòa', to: 'Tờ' })).toEqual([])
})

it('rejects damaged session coordinates and non-text cells', () => {
  const file = sample('Thử')
  const envelope = { version: 1, savedAt: 12, token: 'tab', files: [file] }
  expect(validateStoredSession(envelope)).not.toBeNull()
  const invalid = structuredClone(envelope)
  invalid.files[0].sections[0].confs![0][1][2]!.src[0].x = NaN
  expect(validateStoredSession(invalid)).toBeNull()
  expect(validateStoredSession({ ...envelope, files: [{ ...file, sections: [{ title: 'HS', tables: [[[9]]] }] }] })).toBeNull()
})

it('detects a correction in the first case when its STT is misread as l', () => {
  expect(findSimilar([sample('Toa an', 'l')], rule).map(m => m.after)).toEqual(['Tòa án'])
})

it('replays only the edited occurrence in an identical two-party cell', () => {
  const before = 'Ngô An và Lê An'
  const after = 'Ngô Ân và Lê An'
  const matches = findSimilar([sample(before)], correctionOf(before, after)!, { cellText: before })
  expect(matches.filter(m => m.exact).map(m => m.after)).toEqual([after])
})

// Share the same fake IndexedDB between the mounted tab and another tab using the real store.
async function withSession(check: (host: HTMLElement, store: ReturnType<typeof createSessionStore>) => Promise<void>) {
  const idb = createFakeIdb().factory
  vi.stubGlobal('indexedDB', idb)
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  saveSessionEnabled(true)
  const store = createSessionStore({ idb })
  await store.save([sample('Bản cũ')], 'A')
  const host = document.body.appendChild(document.createElement('div'))
  const root = createRoot(host)
  try {
    await act(async () => root.render(createElement(App)))
    expect(host.querySelector('.session-banner')).toBeTruthy()
    await check(host, store)
  } finally {
    act(() => root.unmount())
    host.remove()
  }
}

async function click(host: HTMLElement, label: string) {
  const button = Array.from(host.querySelectorAll('button')).find(b => b.textContent?.trim() === label)
  if (!button) throw new Error(label)
  await act(async () => button.click())
}

it('reopens the latest save made while the session banner was visible', async () => {
  await withSession(async (host, store) => {
    expect((await store.save([sample('Đã sửa')], 'A')).status).toBe('saved')
    await click(host, 'Mở lại')
    expect(host.querySelector('section.card.merged')?.textContent).toContain('Đã sửa')
  })
})

it('shows which files another tab has saved before opening them', async () => {
  await withSession(async (host, store) => {
    expect((await store.save([sample('Bản khác')], 'B', { force: true })).status).toBe('saved')
    await click(host, 'Mở lại')
    expect(host.querySelector('section.card.merged')).toBeNull()
    expect(host.textContent).toContain('vừa được tab khác thay đổi')
    await click(host, 'Mở lại')
    expect(host.querySelector('section.card.merged')?.textContent).toContain('Bản khác')
  })
})

it('clearing an old tab preserves another tab’s newly claimed session', async () => {
  await withSession(async (host, store) => {
    await click(host, 'Mở lại')
    const loaded = await store.load()
    if (loaded.status !== 'ok') throw new Error(loaded.status)
    expect((await store.claim(loaded.session.token, 'B')).status).toBe('claimed')
    expect((await store.save([sample('Đã sửa')], 'B')).status).toBe('saved')
    await click(host, 'Xóa tất cả')
    expect(await store.load()).toMatchObject({ status: 'ok', session: { token: 'B' } })
  })
})
