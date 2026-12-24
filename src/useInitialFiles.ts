import { useEffect, useEffectEvent } from 'react'

/** Give a tool the files chosen on the home screen, once. The timer survives StrictMode's extra unmount. */
export function useInitialFiles<T>(files: T[] | undefined, add: (files: T[]) => void) {
  const start = useEffectEvent(() => {
    if (files?.length) add(files)
  })
  useEffect(() => {
    const timer = setTimeout(() => start(), 0)
    return () => clearTimeout(timer)
  }, [])
}
