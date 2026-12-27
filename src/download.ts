export const baseName = (f: string) => f.replace(/\.[^.]+$/, '')

/** The second click of a double click on a "Tải …" button would save the same file twice. */
globalThis.addEventListener?.('click', (e) => {
  if (e.detail > 1 && e.target instanceof Element && e.target.closest('button')?.textContent?.trim().startsWith('Tải')) e.stopImmediatePropagation()
}, true)

export function download(blob: Blob, name: string) {
  const a = document.createElement('a')
  a.href = URL.createObjectURL(blob)
  a.download = name
  a.click()
  setTimeout(() => URL.revokeObjectURL(a.href), 1000)
}
