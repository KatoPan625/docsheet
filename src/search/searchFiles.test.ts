import { describe, expect, it } from 'vitest'
import {
  collectFromEntries,
  collectFromFileList,
  dedupeFiles,
  fileKey,
  isSupportedPath,
  type FileSystemDirectoryEntryLike,
  type FileSystemEntryLike,
  type FileSystemFileEntryLike,
} from './searchFiles'

function mockFileEntry(name: string, size = 10, lastModified = 100): FileSystemFileEntryLike {
  const f = new File([new Uint8Array(size)], name, { lastModified })
  return {
    isFile: true,
    isDirectory: false,
    name,
    file: (ok) => ok(f),
  }
}

function mockDirEntry(name: string, batches: FileSystemEntryLike[][]): FileSystemDirectoryEntryLike {
  let idx = 0
  return {
    isFile: false,
    isDirectory: true,
    name,
    createReader: () => ({
      readEntries: (ok) => {
        if (idx < batches.length) ok(batches[idx++])
        else ok([])
      },
    }),
  }
}

describe('searchFiles', () => {
  it('filters supported extensions and skips temp (~$) and hidden files/folders', () => {
    expect(isSupportedPath('a/b/bao-cao.DOCX')).toBe(true)
    expect(isSupportedPath('a/scan.pdf')).toBe(true)
    expect(isSupportedPath('a/data.xlsx')).toBe(true)
    expect(isSupportedPath('a/~$temp.docx')).toBe(false)
    expect(isSupportedPath('a/.hidden.pdf')).toBe(false)
    expect(isSupportedPath('.git/config.xlsx')).toBe(false)
    expect(isSupportedPath('a/note.txt')).toBe(false)
    expect(isSupportedPath('a/old.doc')).toBe(false)
  })

  it('recursively collects files across multiple readEntries batches and preserves relative paths', async () => {
    const subDir = mockDirEntry('sub', [[mockFileEntry('trung-ten.docx'), mockFileEntry('~$lock.xlsx')]])
    const rootDir = mockDirEntry('thu-muc', [
      [mockFileEntry('trung-ten.docx'), mockFileEntry('skip.txt')],
      [mockFileEntry('ke-hoach.PDF'), mockFileEntry('.DS_Store'), subDir],
      [mockDirEntry('.secret', [[mockFileEntry('an.pdf')]])],
    ])

    const res = await collectFromEntries([rootDir])
    expect(res.files.map((x) => x.path)).toEqual([
      'thu-muc/trung-ten.docx',
      'thu-muc/ke-hoach.PDF',
      'thu-muc/sub/trung-ten.docx',
    ])
    // skip.txt, .DS_Store, ~$lock.xlsx, .secret
    expect(res.skippedCount).toBe(4)
  })

  it('uses webkitRelativePath and deduplicates by path + size + lastModified', () => {
    const f1 = new File(['abc'], 'bao-cao.docx', { lastModified: 1000 })
    Object.defineProperty(f1, 'webkitRelativePath', { value: 'dir-a/bao-cao.docx' })
    const f2 = new File(['abc'], 'bao-cao.docx', { lastModified: 1000 })
    Object.defineProperty(f2, 'webkitRelativePath', { value: 'dir-b/bao-cao.docx' })
    const f3 = new File(['abc'], 'bao-cao.docx', { lastModified: 1000 })
    Object.defineProperty(f3, 'webkitRelativePath', { value: 'dir-a/bao-cao.docx' })
    const f4 = new File(['abcd'], 'bao-cao.docx', { lastModified: 1000 })
    Object.defineProperty(f4, 'webkitRelativePath', { value: 'dir-a/bao-cao.docx' })

    const collected = collectFromFileList([f1, f2, f3, f4])
    expect(collected.skippedCount).toBe(0)
    const { unique, duplicateCount } = dedupeFiles(collected.files, new Set())
    expect(duplicateCount).toBe(1)
    expect(unique.map((u) => u.path)).toEqual(['dir-a/bao-cao.docx', 'dir-b/bao-cao.docx', 'dir-a/bao-cao.docx'])

    // Existing key check
    const existing = new Set([fileKey('dir-a/bao-cao.docx', f1)])
    const next = dedupeFiles([{ path: 'dir-a/bao-cao.docx', file: f1 }], existing)
    expect(next.unique).toHaveLength(0)
    expect(next.duplicateCount).toBe(1)
  })
})
