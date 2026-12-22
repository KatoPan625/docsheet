import { describe, expect, it } from 'vitest'
import { createFakeIdb } from './fakeIdb'
import type { Converted } from './ReportPanel'
import {
  createSessionStore,
  formatSessionDateTime,
  formatSessionTime,
  loadSessionEnabled,
  restoreFiles,
  saveSessionEnabled,
  SESSION_DB_NAME,
  SESSION_PREF_KEY,
  SESSION_RECORD_KEY,
  SESSION_SCHEMA_VERSION,
  SESSION_STORE_NAME,
  SESSION_TTL_MS,
  type StoredSession,
} from './sessionStore'

function makeSampleFile(id = 1): Converted {
  const file = new File(['mock-pdf'], 'ho-so-gia.pdf', { type: 'application/pdf' })
  return {
    id,
    name: 'ho-so-gia.pdf',
    sections: [
      {
        title: 'I. Hình sự',
        tables: [
          [
            ['STT', 'Số thụ lý', 'Loại án', 'Thẩm phán'],
            ['1', '01/2026/TLST-HS', 'HS', 'Nguyễn Văn A'],
          ],
        ],
        confs: [[[], [undefined, { conf: 65, src: [{ page: 0, x: 1, y: 2, w: 30, h: 12 }] }, undefined, undefined]]],
      },
    ],
    info: { judge: 'Nguyễn Văn A', unit: 'Đơn vị giả' },
    ocr: { pagesOcred: 1, avgConfidence: 65 },
    sheets: [{ name: 'ShouldNotBeSaved', rows: [['x']], headerRows: [0] }],
    file,
    source: { kind: 'pdf', file },
  }
}

function makeMemoryStorage(): Storage {
  const data = new Map<string, string>()
  return {
    get length() {
      return data.size
    },
    clear: () => data.clear(),
    getItem: (k: string) => data.get(k) ?? null,
    key: (i: number) => [...data.keys()][i] ?? null,
    removeItem: (k: string) => {
      data.delete(k)
    },
    setItem: (k: string, v: string) => {
      data.set(k, v)
    },
  }
}

describe('sessionStore', () => {
  it('saves required fields without sheets and restores sheets on read', async () => {
    const idb = createFakeIdb()
    const now = new Date(2026, 11, 22, 9, 5).getTime()
    const store = createSessionStore({ idb: idb.factory, now: () => now })
    const input = [makeSampleFile(1), { id: 2, name: 'loi.docx', sections: [], info: {}, sheets: [], error: 'Không có bảng' }]

    const saveRes = await store.save(input, 'tab-1')
    expect(saveRes).toEqual({ status: 'saved', savedAt: now, token: 'tab-1' })

    const raw = idb.getRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY) as StoredSession
    expect(raw.version).toBe(SESSION_SCHEMA_VERSION)
    expect(raw.token).toBe('tab-1')
    expect(Object.hasOwn(raw.files[0], 'sheets')).toBe(false)
    expect(raw.files[0].ocr).toEqual({ pagesOcred: 1, avgConfidence: 65 })
    expect(raw.files[0].file?.name).toBe('ho-so-gia.pdf')
    expect(raw.files[0].source?.kind).toBe('pdf')
    expect(raw.files[1].error).toBe('Không có bảng')

    const loadRes = await store.load()
    expect(loadRes.status).toBe('ok')
    if (loadRes.status === 'ok') {
      const restored = restoreFiles(loadRes.session.files)
      expect(restored[0].sheets.length).toBeGreaterThan(0)
      expect(restored[0].sheets[0].name).toBe('1. Hình sự')
      expect(restored[0].sections[0].confs?.[0][1][1]?.conf).toBe(65)
      expect(restored[1].sheets).toEqual([])
      expect(restored[1].error).toBe('Không có bảng')
    }
  })

  it('deletes corrupt or wrong-version records and returns corrupt status without throwing', async () => {
    const idb = createFakeIdb()
    const store = createSessionStore({ idb: idb.factory, now: () => 10_000 })

    idb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, {
      version: 99,
      token: 'old',
      savedAt: 5000,
      files: [],
    })
    const res1 = await store.load()
    expect(res1.status).toBe('corrupt')
    expect(idb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)

    idb.setRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY, 'not-an-object')
    const res2 = await store.load()
    expect(res2.status).toBe('corrupt')
    expect(idb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)
  })

  it('auto-deletes sessions older than 7 days', async () => {
    const idb = createFakeIdb()
    const base = 1_700_000_000_000
    const writer = createSessionStore({ idb: idb.factory, now: () => base })
    await writer.save([makeSampleFile()], 'tab-1')

    const readerOk = createSessionStore({ idb: idb.factory, now: () => base + SESSION_TTL_MS })
    expect((await readerOk.load()).status).toBe('ok')

    const readerExpired = createSessionStore({ idb: idb.factory, now: () => base + SESSION_TTL_MS + 1 })
    expect((await readerExpired.load()).status).toBe('expired')
    expect(idb.hasRecord(SESSION_DB_NAME, SESSION_STORE_NAME, SESSION_RECORD_KEY)).toBe(false)
  })

  it('prevents a second tab from silently overwriting another tab session and supports claim', async () => {
    const idb = createFakeIdb()
    const now = 1_700_000_000_000
    const store = createSessionStore({ idb: idb.factory, now: () => now })

    expect((await store.save([makeSampleFile(1)], 'tab-a')).status).toBe('saved')
    expect((await store.save([makeSampleFile(2)], 'tab-b')).status).toBe('conflict')

    const loaded = await store.load()
    expect(loaded.status).toBe('ok')
    if (loaded.status === 'ok') {
      expect(loaded.session.token).toBe('tab-a')
      expect(loaded.session.files[0].id).toBe(1)
    }

    expect((await store.claim('wrong-token', 'tab-b')).status).toBe('conflict')
    expect((await store.claim('tab-a', 'tab-b')).status).toBe('claimed')
    expect((await store.save([makeSampleFile(2)], 'tab-b')).status).toBe('saved')
    expect((await store.save([makeSampleFile(3)], 'tab-a')).status).toBe('conflict')

    // Force overwrite replaces the old session intentionally
    expect((await store.save([makeSampleFile(3)], 'tab-a', { force: true })).status).toBe('saved')
  })

  it('reports clear errors on QuotaExceededError and unavailable IndexedDB', async () => {
    const idb = createFakeIdb()
    const quotaErr = new Error('quota')
    quotaErr.name = 'QuotaExceededError'
    idb.failPutError = quotaErr
    const store = createSessionStore({ idb: idb.factory, now: () => 10_000 })
    const res = await store.save([makeSampleFile()], 'tab-1')
    expect(res.status).toBe('error')
    if (res.status === 'error') expect(res.message).toContain('đầy')

    const noIdb = createSessionStore({ idb: null, now: () => 10_000 })
    expect((await noIdb.load()).status).toBe('empty')
    const noIdbSave = await noIdb.save([makeSampleFile()], 'tab-1')
    expect(noIdbSave.status).toBe('error')
  })

  it('defaults preference to disabled and persists toggle in localStorage', () => {
    const storage = makeMemoryStorage()
    expect(loadSessionEnabled(storage)).toBe(false)
    saveSessionEnabled(true, storage)
    expect(storage.getItem(SESSION_PREF_KEY)).toBe('1')
    expect(loadSessionEnabled(storage)).toBe(true)
    saveSessionEnabled(false, storage)
    expect(storage.getItem(SESSION_PREF_KEY)).toBeNull()
    expect(loadSessionEnabled(storage)).toBe(false)
  })

  it('formats hh:mm and hh:mm dd/mm correctly', () => {
    const ts = new Date(2026, 0, 5, 7, 9).getTime()
    expect(formatSessionTime(ts)).toBe('07:09')
    expect(formatSessionDateTime(ts)).toBe('07:09 05/01')
  })
})
