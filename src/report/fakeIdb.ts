/** Tiny in-memory IndexedDB fake for unit and UI tests. */
export interface FakeIdbController {
  factory: IDBFactory
  databases: Map<string, Map<string, Map<IDBValidKey, unknown>>>
  failOpenError: Error | null
  failPutError: Error | null
  getRecord: (dbName: string, storeName: string, key: IDBValidKey) => unknown
  setRecord: (dbName: string, storeName: string, key: IDBValidKey, value: unknown) => void
  hasRecord: (dbName: string, storeName: string, key: IDBValidKey) => boolean
}

function makeReq<T = unknown>() {
  return {
    result: undefined as T,
    error: null as DOMException | null,
    onsuccess: null as ((ev: Event) => void) | null,
    onerror: null as ((ev: Event) => void) | null,
  }
}

export function createFakeIdb(): FakeIdbController {
  const databases = new Map<string, Map<string, Map<IDBValidKey, unknown>>>()
  const controller: FakeIdbController = {
    databases,
    failOpenError: null,
    failPutError: null,
    getRecord(dbName, storeName, key) {
      return databases.get(dbName)?.get(storeName)?.get(key)
    },
    setRecord(dbName, storeName, key, value) {
      let db = databases.get(dbName)
      if (!db) {
        db = new Map()
        databases.set(dbName, db)
      }
      let store = db.get(storeName)
      if (!store) {
        store = new Map()
        db.set(storeName, store)
      }
      store.set(key, value)
    },
    hasRecord(dbName, storeName, key) {
      return databases.get(dbName)?.get(storeName)?.has(key) ?? false
    },
    factory: null as unknown as IDBFactory,
  }

  controller.factory = {
    open(name: string) {
      const req = {
        ...makeReq<IDBDatabase>(),
        onupgradeneeded: null as ((ev: IDBVersionChangeEvent) => void) | null,
        onblocked: null as ((ev: Event) => void) | null,
      }
      queueMicrotask(() => {
        if (controller.failOpenError) {
          req.error = controller.failOpenError as unknown as DOMException
          req.onerror?.(new Event('error'))
          return
        }
        const existed = databases.has(name)
        let dbMap = databases.get(name)
        if (!dbMap) {
          dbMap = new Map()
          databases.set(name, dbMap)
        }
        const db = {
          objectStoreNames: {
            contains: (storeName: string) => dbMap!.has(storeName),
          },
          createObjectStore: (storeName: string) => {
            if (!dbMap!.has(storeName)) dbMap!.set(storeName, new Map())
            return {} as IDBObjectStore
          },
          close: () => {},
          transaction: (storeName: string, mode: IDBTransactionMode = 'readonly') => {
            const storeMap = dbMap!.get(storeName)
            if (!storeMap) throw new Error(`Missing objectStore ${storeName}`)
            let pending = 0
            let failed = false
            let completed = false
            const tx = {
              error: null as DOMException | null,
              oncomplete: null as ((ev: Event) => void) | null,
              onerror: null as ((ev: Event) => void) | null,
              onabort: null as ((ev: Event) => void) | null,
              objectStore: () => ({
                get: (key: IDBValidKey) => {
                  const r = makeReq<unknown>()
                  pending++
                  queueMicrotask(() => {
                    if (failed) return
                    r.result = storeMap.get(key)
                    r.onsuccess?.(new Event('success'))
                    pending--
                    if (pending === 0 && !failed && !completed) {
                      completed = true
                      tx.oncomplete?.(new Event('complete'))
                    }
                  })
                  return r
                },
                put: (value: unknown, key: IDBValidKey) => {
                  if (mode === 'readonly') throw new Error('ReadOnlyError')
                  const r = makeReq<IDBValidKey>()
                  pending++
                  queueMicrotask(() => {
                    if (controller.failPutError) {
                      failed = true
                      r.error = controller.failPutError as unknown as DOMException
                      tx.error = r.error
                      r.onerror?.(new Event('error'))
                      tx.onerror?.(new Event('error'))
                      return
                    }
                    storeMap.set(key, value)
                    r.result = key
                    r.onsuccess?.(new Event('success'))
                    pending--
                    if (pending === 0 && !failed && !completed) {
                      completed = true
                      tx.oncomplete?.(new Event('complete'))
                    }
                  })
                  return r
                },
                delete: (key: IDBValidKey) => {
                  if (mode === 'readonly') throw new Error('ReadOnlyError')
                  const r = makeReq<undefined>()
                  pending++
                  queueMicrotask(() => {
                    storeMap.delete(key)
                    r.result = undefined
                    r.onsuccess?.(new Event('success'))
                    pending--
                    if (pending === 0 && !failed && !completed) {
                      completed = true
                      tx.oncomplete?.(new Event('complete'))
                    }
                  })
                  return r
                },
              }),
            }
            // Empty transaction auto-completes on next microtask
            queueMicrotask(() => {
              if (pending === 0 && !failed && !completed) {
                completed = true
                tx.oncomplete?.(new Event('complete'))
              }
            })
            return tx as unknown as IDBTransaction
          },
        } as unknown as IDBDatabase

        req.result = db
        if (!existed) {
          req.onupgradeneeded?.(new Event('upgradeneeded') as unknown as IDBVersionChangeEvent)
        }
        req.onsuccess?.(new Event('success'))
      })
      return req as unknown as IDBOpenDBRequest
    },
  } as unknown as IDBFactory

  return controller
}
