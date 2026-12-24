import { useMemo, useSyncExternalStore } from 'react'
import { JUDGES_CHANGE_EVENT, loadJudgeText, parseJudgeNames } from './judgeNames'

function subscribe(onChange: () => void) {
  window.addEventListener(JUDGES_CHANGE_EVENT, onChange)
  window.addEventListener('storage', onChange)
  return () => {
    window.removeEventListener(JUDGES_CHANGE_EVENT, onChange)
    window.removeEventListener('storage', onChange)
  }
}

export function useJudgeNames(): string[] {
  const text = useSyncExternalStore(subscribe, loadJudgeText)
  return useMemo(() => parseJudgeNames(text), [text])
}
