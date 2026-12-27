import { useEffect, useState } from 'react'

/** A tab left open on a phone keeps running the version it was opened with: say so once the site has a newer one. */
export function NewVersion() {
  const [found, setFound] = useState(false)
  useEffect(() => {
    const running = document.querySelector('script[type="module"][src]')?.getAttribute('src')
    if (!running) return
    const check = async () => {
      if (document.visibilityState !== 'visible') return
      try {
        const res = await fetch('/', { cache: 'no-store' })
        const html = res.ok ? await res.text() : ''
        if (html.includes('id="root"') && !html.includes(running)) setFound(true)
      } catch {
        // offline: ask again next time
      }
    }
    void check()
    document.addEventListener('visibilitychange', check)
    return () => document.removeEventListener('visibilitychange', check)
  }, [])

  if (!found) return null
  return (
    <p role="status" className="warn content-narrow">
      DocSheet đã có bản mới. Tải kết quả đang làm về máy trước, rồi bấm{' '}
      <button type="button" onClick={() => location.reload()}>
        Tải lại trang
      </button>
    </p>
  )
}
