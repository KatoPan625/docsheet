import type { CellOcr, ReportInfo, Section, Table, TableConfs } from '../docx/parseDocx'
import { sectionsToSheets } from '../excel/xlsx'
import type { OcrSummary } from '../extract'
import { isQuad } from '../image/photo'
import type { CropSource } from './cellCrop'
import type { Converted } from './ReportPanel'

export const SESSION_DB_NAME = 'docsheet.session'
export const SESSION_DB_VERSION = 1
export const SESSION_STORE_NAME = 'session'
export const SESSION_RECORD_KEY = 'current'
export const SESSION_SCHEMA_VERSION = 1
export const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000
export const SESSION_PREF_KEY = 'docsheet.session.enabled.v1'

const CORRUPT_MESSAGE = 'Phiên làm việc đã lưu không tương thích hoặc bị hỏng nên đã được xóa.'
const NO_IDB_MESSAGE = 'Trình duyệt không hỗ trợ lưu phiên (có thể đang ở chế độ ẩn danh). Dữ liệu hiện chưa được lưu.'

export interface StoredFile {
  id: number
  name: string
  sections: Section[]
  info: ReportInfo
  ocr?: OcrSummary
  file?: File
  source?: CropSource
  error?: string
  note?: string
}

export interface StoredSession {
  version: number
  token: string
  savedAt: number
  files: StoredFile[]
}

export type SessionLoadResult =
  | { status: 'empty' }
  | { status: 'expired' }
  | { status: 'corrupt'; message: string }
  | { status: 'error'; message: string }
  | { status: 'ok'; session: StoredSession }

export type SessionSaveResult =
  | { status: 'saved'; savedAt: number; token: string }
  | { status: 'conflict' }
  | { status: 'error'; message: string }

export type SessionClaimResult =
  | { status: 'claimed'; token: string; session: StoredSession }
  | { status: 'conflict' }
  | { status: 'empty' }
  | { status: 'error'; message: string }

export interface SessionStore {
  load: () => Promise<SessionLoadResult>
  save: (files: Converted[], token: string, opts?: { force?: boolean }) => Promise<SessionSaveResult>
  claim: (expectedToken: string, newToken: string) => Promise<SessionClaimResult>
  clear: (expectedToken?: string) => Promise<void>
}

export function loadSessionEnabled(storage?: Storage): boolean {
  let target = storage
  if (!target) {
    try {
      target = typeof localStorage !== 'undefined' ? localStorage : undefined
    } catch {
      return false
    }
  }
  if (!target) return false
  try {
    return target.getItem(SESSION_PREF_KEY) === '1'
  } catch {
    return false
  }
}

export function saveSessionEnabled(enabled: boolean, storage?: Storage): void {
  let target = storage
  if (!target) {
    try {
      target = typeof localStorage !== 'undefined' ? localStorage : undefined
    } catch {
      return
    }
  }
  if (!target) return
  try {
    if (enabled) target.setItem(SESSION_PREF_KEY, '1')
    else target.removeItem(SESSION_PREF_KEY)
  } catch {
    // ignore storage quota/privacy failures
  }
}

export function createSessionToken(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID()
  }
  return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`
}

const pad2 = (n: number) => String(n).padStart(2, '0')

export function formatSessionTime(ts: number): string {
  const d = new Date(ts)
  return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`
}

export function formatSessionDateTime(ts: number): string {
  const d = new Date(ts)
  return `${pad2(d.getHours())}:${pad2(d.getMinutes())} ${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}`
}

export function serializeFiles(files: Converted[]): StoredFile[] {
  return files.map((f) => {
    const out: StoredFile = {
      id: f.id,
      name: f.name,
      sections: f.sections,
      info: f.info,
    }
    if (f.ocr !== undefined) out.ocr = f.ocr
    if (f.file !== undefined) out.file = f.file
    if (f.source !== undefined) out.source = f.source
    if (f.error !== undefined) out.error = f.error
    if (f.note !== undefined) out.note = f.note
    return out
  })
}

export function restoreFiles(stored: StoredFile[]): Converted[] {
  return stored.map((f) => ({
    ...f,
    sheets: f.error ? [] : sectionsToSheets(f.sections),
  }))
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

const isFiniteNumber = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)

function isFileLike(v: unknown): v is File {
  if (typeof v !== 'object' || v === null) return false
  const rec = v as Record<string, unknown>
  return typeof rec.name === 'string' && typeof rec.arrayBuffer === 'function'
}

function validateSource(raw: unknown): CropSource | undefined {
  if (raw === undefined) return undefined
  if (!isRecord(raw)) return undefined
  if (raw.kind === 'pdf' && isFileLike(raw.file)) return { kind: 'pdf', file: raw.file }
  if (raw.kind === 'file' && isFileLike(raw.file)) return { kind: 'file', file: raw.file }
  if (raw.kind === 'images' && Array.isArray(raw.files) && raw.files.every(isFileLike)) {
    // Sessions saved before page detection used the original image coordinates.
    const corners = raw.corners === undefined ? raw.files.map(() => null) : raw.corners
    if (!Array.isArray(corners) || corners.length !== raw.files.length
      || !corners.every(q => q === null || q === undefined || isQuad(q))) return undefined
    return { kind: 'images', files: raw.files, corners }
  }
  return undefined
}

function validateCellOcr(raw: unknown): CellOcr | undefined | null {
  if (raw === undefined || raw === null) return undefined
  if (!isRecord(raw)) return null
  if (raw.conf !== undefined && !isFiniteNumber(raw.conf)) return null
  if (!Array.isArray(raw.src)) return null
  const src: CellOcr['src'] = []
  for (const box of raw.src) {
    if (!isRecord(box)) return null
    if (
      !isFiniteNumber(box.page) ||
      !isFiniteNumber(box.x) ||
      !isFiniteNumber(box.y) ||
      !isFiniteNumber(box.w) ||
      !isFiniteNumber(box.h)
    ) {
      return null
    }
    src.push({ page: box.page, x: box.x, y: box.y, w: box.w, h: box.h })
  }
  return raw.conf === undefined ? { src } : { conf: raw.conf, src }
}

function validateTableConfs(raw: unknown): TableConfs | null {
  if (!Array.isArray(raw)) return null
  const rows: TableConfs = []
  for (const row of raw) {
    if (!Array.isArray(row)) return null
    const cells: TableConfs[number] = []
    for (const cell of row) {
      const checked = validateCellOcr(cell)
      if (checked === null) return null
      cells.push(checked)
    }
    rows.push(cells)
  }
  return rows
}

function validateSection(raw: unknown): Section | null {
  if (!isRecord(raw) || typeof raw.title !== 'string' || !Array.isArray(raw.tables)) return null
  const tables: Table[] = []
  for (const tbl of raw.tables) {
    if (!Array.isArray(tbl)) return null
    const rows: Table = []
    for (const r of tbl) {
      if (!Array.isArray(r) || !r.every((c) => typeof c === 'string')) return null
      rows.push(r)
    }
    tables.push(rows)
  }
  if (raw.confs === undefined) return { title: raw.title, tables }
  if (!Array.isArray(raw.confs)) return null
  const confs: TableConfs[] = []
  for (const tc of raw.confs) {
    const checked = validateTableConfs(tc)
    if (!checked) return null
    confs.push(checked)
  }
  return { title: raw.title, tables, confs }
}

function validateStoredFile(raw: unknown): StoredFile | null {
  if (!isRecord(raw)) return null
  if (typeof raw.id !== 'number' || !Number.isSafeInteger(raw.id)) return null
  if (typeof raw.name !== 'string') return null
  if (!Array.isArray(raw.sections)) return null
  const sections: Section[] = []
  for (const s of raw.sections) {
    const checked = validateSection(s)
    if (!checked) return null
    sections.push(checked)
  }
  if (!isRecord(raw.info)) return null
  if (raw.info.judge !== undefined && typeof raw.info.judge !== 'string') return null
  if (raw.info.unit !== undefined && typeof raw.info.unit !== 'string') return null
  const info: ReportInfo = {
    ...(raw.info.judge !== undefined ? { judge: raw.info.judge } : {}),
    ...(raw.info.unit !== undefined ? { unit: raw.info.unit } : {}),
  }

  let ocr: OcrSummary | undefined
  if (raw.ocr !== undefined) {
    if (!isRecord(raw.ocr) || !isFiniteNumber(raw.ocr.pagesOcred) || !isFiniteNumber(raw.ocr.avgConfidence)) {
      return null
    }
    ocr = { pagesOcred: raw.ocr.pagesOcred, avgConfidence: raw.ocr.avgConfidence }
  }

  if (raw.error !== undefined && typeof raw.error !== 'string') return null
  if (raw.file !== undefined && !isFileLike(raw.file)) return null
  const source = validateSource(raw.source)
  if (raw.source !== undefined && !source) return null

  const out: StoredFile = { id: raw.id, name: raw.name, sections, info }
  if (ocr !== undefined) out.ocr = ocr
  if (raw.file !== undefined) out.file = raw.file
  if (source !== undefined) out.source = source
  if (raw.error !== undefined) out.error = raw.error
  if (typeof raw.note === 'string') out.note = raw.note
  return out
}

export function validateStoredSession(raw: unknown): StoredSession | null {
  if (!isRecord(raw)) return null
  if (raw.version !== SESSION_SCHEMA_VERSION) return null
  if (typeof raw.token !== 'string' || !raw.token.trim()) return null
  if (!isFiniteNumber(raw.savedAt) || raw.savedAt <= 0) return null
  if (!Array.isArray(raw.files) || raw.files.length === 0) return null
  const files: StoredFile[] = []
  for (const f of raw.files) {
    const checked = validateStoredFile(f)
    if (!checked) return null
    files.push(checked)
  }
  return { version: raw.version, token: raw.token, savedAt: raw.savedAt, files }
}

function formatStorageError(err: unknown): string {
  const name = err && typeof err === 'object' && 'name' in err ? String((err as { name: unknown }).name) : ''
  if (name === 'QuotaExceededError') {
    return 'Bộ nhớ trình duyệt đã đầy nên chưa lưu được phiên làm việc.'
  }
  return 'Không lưu được phiên làm việc (có thể đang ở chế độ ẩn danh hoặc trình duyệt chặn lưu trữ). Dữ liệu hiện chưa được lưu.'
}

function openSessionDb(idb: IDBFactory): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    let req: IDBOpenDBRequest
    try {
      req = idb.open(SESSION_DB_NAME, SESSION_DB_VERSION)
    } catch (e) {
      reject(e)
      return
    }
    req.onupgradeneeded = () => {
      const db = req.result
      if (!db.objectStoreNames.contains(SESSION_STORE_NAME)) {
        db.createObjectStore(SESSION_STORE_NAME)
      }
    }
    req.onsuccess = () => resolve(req.result)
    req.onerror = () => reject(req.error ?? new Error('Không mở được IndexedDB'))
    req.onblocked = () => reject(new Error('IndexedDB đang bị tab khác chặn'))
  })
}

function deleteRecordSafe(db: IDBDatabase, expectedToken?: string): Promise<void> {
  return new Promise((resolve) => {
    try {
      const tx = db.transaction(SESSION_STORE_NAME, 'readwrite')
      const store = tx.objectStore(SESSION_STORE_NAME)
      if (expectedToken === undefined) store.delete(SESSION_RECORD_KEY)
      else {
        // Another tab can claim the session before this transaction starts.
        const req = store.get(SESSION_RECORD_KEY)
        req.onsuccess = () => {
          if (req.result?.token === expectedToken) store.delete(SESSION_RECORD_KEY)
        }
      }
      tx.oncomplete = () => resolve()
      tx.onerror = () => resolve()
      tx.onabort = () => resolve()
    } catch {
      resolve()
    }
  })
}

export function createSessionStore(opts?: { idb?: IDBFactory | null; now?: () => number }): SessionStore {
  const getIdb = (): IDBFactory | null => {
    if (opts && 'idb' in opts) return opts.idb ?? null
    try {
      return typeof indexedDB !== 'undefined' ? indexedDB : null
    } catch {
      return null
    }
  }
  const now = opts?.now ?? (() => Date.now())

  const load = async (): Promise<SessionLoadResult> => {
    const idb = getIdb()
    if (!idb) return { status: 'empty' }
    let db: IDBDatabase | null = null
    try {
      db = await openSessionDb(idb)
      const raw = await new Promise<unknown>((resolve, reject) => {
        const tx = db!.transaction(SESSION_STORE_NAME, 'readonly')
        const req = tx.objectStore(SESSION_STORE_NAME).get(SESSION_RECORD_KEY)
        req.onsuccess = () => resolve(req.result)
        req.onerror = () => reject(req.error ?? new Error('Không đọc được phiên'))
        tx.onerror = () => reject(tx.error ?? new Error('Không đọc được phiên'))
      })
      if (raw === undefined || raw === null) return { status: 'empty' }
      const session = validateStoredSession(raw)
      if (!session) {
        await deleteRecordSafe(db)
        return { status: 'corrupt', message: CORRUPT_MESSAGE }
      }
      if (now() - session.savedAt > SESSION_TTL_MS) {
        await deleteRecordSafe(db)
        return { status: 'expired' }
      }
      return { status: 'ok', session }
    } catch (e) {
      return { status: 'error', message: formatStorageError(e) }
    } finally {
      db?.close()
    }
  }

  const save = async (
    files: Converted[],
    token: string,
    saveOpts?: { force?: boolean },
  ): Promise<SessionSaveResult> => {
    const idb = getIdb()
    if (!idb) return { status: 'error', message: NO_IDB_MESSAGE }
    let db: IDBDatabase | null = null
    try {
      db = await openSessionDb(idb)
      const ts = now()
      const record: StoredSession = {
        version: SESSION_SCHEMA_VERSION,
        token,
        savedAt: ts,
        files: serializeFiles(files),
      }
      return await new Promise<SessionSaveResult>((resolve) => {
        let result: SessionSaveResult | null = null
        let tx: IDBTransaction
        try {
          tx = db!.transaction(SESSION_STORE_NAME, 'readwrite')
        } catch (e) {
          resolve({ status: 'error', message: formatStorageError(e) })
          return
        }
        const store = tx.objectStore(SESSION_STORE_NAME)
        let getReq: IDBRequest<unknown>
        try {
          getReq = store.get(SESSION_RECORD_KEY)
        } catch (e) {
          resolve({ status: 'error', message: formatStorageError(e) })
          return
        }
        getReq.onsuccess = () => {
          if (!saveOpts?.force) {
            const existing = validateStoredSession(getReq.result)
            if (existing && ts - existing.savedAt <= SESSION_TTL_MS && existing.token !== token) {
              result = { status: 'conflict' }
              return
            }
          }
          try {
            const putReq = store.put(record, SESSION_RECORD_KEY)
            putReq.onerror = () => {
              result = { status: 'error', message: formatStorageError(putReq.error) }
            }
          } catch (e) {
            result = { status: 'error', message: formatStorageError(e) }
          }
        }
        getReq.onerror = () => {
          result = { status: 'error', message: formatStorageError(getReq.error) }
        }
        tx.oncomplete = () => {
          resolve(result ?? { status: 'saved', savedAt: ts, token })
        }
        tx.onerror = () => {
          resolve(result ?? { status: 'error', message: formatStorageError(tx.error) })
        }
        tx.onabort = () => {
          resolve(result ?? { status: 'error', message: formatStorageError(tx.error) })
        }
      })
    } catch (e) {
      return { status: 'error', message: formatStorageError(e) }
    } finally {
      db?.close()
    }
  }

  const claim = async (expectedToken: string, newToken: string): Promise<SessionClaimResult> => {
    const idb = getIdb()
    if (!idb) return { status: 'error', message: NO_IDB_MESSAGE }
    let db: IDBDatabase | null = null
    try {
      db = await openSessionDb(idb)
      const ts = now()
      return await new Promise<SessionClaimResult>((resolve) => {
        let result: SessionClaimResult | null = null
        let session: StoredSession | undefined
        let tx: IDBTransaction
        try {
          tx = db!.transaction(SESSION_STORE_NAME, 'readwrite')
        } catch (e) {
          resolve({ status: 'error', message: formatStorageError(e) })
          return
        }
        const store = tx.objectStore(SESSION_STORE_NAME)
        const getReq = store.get(SESSION_RECORD_KEY)
        getReq.onsuccess = () => {
          const existing = validateStoredSession(getReq.result)
          if (!existing || ts - existing.savedAt > SESSION_TTL_MS) {
            result = { status: 'empty' }
            return
          }
          if (existing.token !== expectedToken) {
            result = { status: 'conflict' }
            return
          }
          try {
            session = { ...existing, token: newToken }
            const putReq = store.put(session, SESSION_RECORD_KEY)
            putReq.onerror = () => {
              result = { status: 'error', message: formatStorageError(putReq.error) }
            }
          } catch (e) {
            result = { status: 'error', message: formatStorageError(e) }
          }
        }
        getReq.onerror = () => {
          result = { status: 'error', message: formatStorageError(getReq.error) }
        }
        tx.oncomplete = () => {
          if (result) resolve(result)
          else if (session) resolve({ status: 'claimed', token: newToken, session })
          else resolve({ status: 'error', message: formatStorageError(tx.error) })
        }
        tx.onerror = () => {
          resolve(result ?? { status: 'error', message: formatStorageError(tx.error) })
        }
        tx.onabort = () => {
          resolve(result ?? { status: 'error', message: formatStorageError(tx.error) })
        }
      })
    } catch (e) {
      return { status: 'error', message: formatStorageError(e) }
    } finally {
      db?.close()
    }
  }

  const clear = async (expectedToken?: string): Promise<void> => {
    const idb = getIdb()
    if (!idb) return
    let db: IDBDatabase | null = null
    try {
      db = await openSessionDb(idb)
      await deleteRecordSafe(db, expectedToken)
    } catch {
      // ignore unavailable IndexedDB on clear
    } finally {
      db?.close()
    }
  }

  return { load, save, claim, clear }
}
