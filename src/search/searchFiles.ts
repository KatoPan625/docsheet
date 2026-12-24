export const SUPPORTED_EXTS = ['docx', 'pdf', 'xlsx'] as const

export interface CollectedFile {
  path: string
  file: File
}

export interface CollectResult {
  files: CollectedFile[]
  skippedCount: number
}

export interface FileSystemEntryLike {
  isFile: boolean
  isDirectory: boolean
  name: string
  fullPath?: string
}

export interface FileSystemFileEntryLike extends FileSystemEntryLike {
  isFile: true
  file: (success: (file: File) => void, error?: (err: unknown) => void) => void
}

export interface FileSystemDirectoryReaderLike {
  readEntries: (success: (entries: FileSystemEntryLike[]) => void, error?: (err: unknown) => void) => void
}

export interface FileSystemDirectoryEntryLike extends FileSystemEntryLike {
  isDirectory: true
  createReader: () => FileSystemDirectoryReaderLike
}

export function normalizeRelativePath(raw: string): string {
  return raw.replace(/\\/g, '/').replace(/^(\.\/|\/)+/, '')
}

export function isSupportedPath(rawPath: string, exts: readonly string[] = SUPPORTED_EXTS): boolean {
  const path = normalizeRelativePath(rawPath)
  if (!path) return false
  const parts = path.split('/').filter(Boolean)
  if (!parts.length) return false
  if (parts.some((seg) => seg.startsWith('.'))) return false
  const base = parts[parts.length - 1]
  if (base.startsWith('~$')) return false
  const dot = base.lastIndexOf('.')
  if (dot < 0) return false
  const ext = base.slice(dot + 1).toLowerCase()
  return exts.includes(ext)
}

export function fileKey(path: string, file: Pick<File, 'size' | 'lastModified'>): string {
  return `${normalizeRelativePath(path)}\0${file.size}\0${file.lastModified}`
}

export function collectFromFileList(list: File[], exts?: readonly string[]): CollectResult {
  const files: CollectedFile[] = []
  let skippedCount = 0
  for (const file of list) {
    const withRel = file as File & { webkitRelativePath?: string }
    const path = normalizeRelativePath(withRel.webkitRelativePath || file.name)
    if (isSupportedPath(path, exts)) files.push({ path, file })
    else skippedCount++
  }
  return { files, skippedCount }
}

function readAllDirectoryEntries(dir: FileSystemDirectoryEntryLike): Promise<FileSystemEntryLike[]> {
  return new Promise((resolve, reject) => {
    const reader = dir.createReader()
    const all: FileSystemEntryLike[] = []
    const readBatch = () => {
      reader.readEntries(
        (batch) => {
          // readEntries returns chunks; loop until empty to collect every file in large folders.
          if (!batch.length) resolve(all)
          else {
            all.push(...batch)
            readBatch()
          }
        },
        (err) => reject(err),
      )
    }
    readBatch()
  })
}

function readFileEntry(entry: FileSystemFileEntryLike): Promise<File> {
  return new Promise((resolve, reject) => entry.file(resolve, reject))
}

export async function collectFromEntries(entries: FileSystemEntryLike[], exts?: readonly string[]): Promise<CollectResult> {
  const files: CollectedFile[] = []
  let skippedCount = 0

  const walk = async (entry: FileSystemEntryLike, parentPath: string) => {
    const relPath = normalizeRelativePath(parentPath ? `${parentPath}/${entry.name}` : entry.name)
    if (entry.name.startsWith('.') || entry.name.startsWith('~$')) {
      skippedCount++
      return
    }
    if (entry.isFile) {
      if (!isSupportedPath(relPath, exts)) {
        skippedCount++
        return
      }
      const file = await readFileEntry(entry as FileSystemFileEntryLike)
      files.push({ path: relPath, file })
      return
    }
    if (entry.isDirectory) {
      const children = await readAllDirectoryEntries(entry as FileSystemDirectoryEntryLike)
      for (const child of children) {
        await walk(child, relPath)
      }
    }
  }

  for (const entry of entries) {
    await walk(entry, '')
  }

  return { files, skippedCount }
}

export interface DropSource {
  entries: FileSystemEntryLike[]
  files: File[]
}

/** Capture webkitGetAsEntry synchronously inside the drop handler before DataTransfer clears. */
export function extractDropSource(dt: DataTransfer): DropSource {
  const entries: FileSystemEntryLike[] = []
  const items = dt.items ? Array.from(dt.items) : []
  for (const item of items) {
    if (item.kind !== 'file') continue
    const getter = (item as DataTransferItem & { webkitGetAsEntry?: () => FileSystemEntryLike | null })
      .webkitGetAsEntry
    const entry = getter?.call(item)
    if (entry) entries.push(entry)
  }
  return { entries, files: Array.from(dt.files ?? []) }
}

export function dedupeFiles(
  incoming: CollectedFile[],
  existingKeys: Set<string>,
): { unique: CollectedFile[]; duplicateCount: number } {
  const seen = new Set(existingKeys)
  const unique: CollectedFile[] = []
  let duplicateCount = 0
  for (const item of incoming) {
    const key = fileKey(item.path, item.file)
    if (seen.has(key)) {
      duplicateCount++
      continue
    }
    seen.add(key)
    unique.push(item)
  }
  return { unique, duplicateCount }
}
