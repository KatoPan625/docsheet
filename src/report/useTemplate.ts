import { createContext, useCallback, useContext, useMemo, useState } from 'react'
import { compileTemplate, COURT_CONFIG, type Template, type TemplateConfig } from './template'
import { loadTemplateConfig, removeStoredTemplate, saveTemplateConfig } from './templateStorage'

export interface TemplateContextValue {
  config: TemplateConfig
  template: Template
  notice: string
  save: (next: TemplateConfig) => TemplateConfig
  reset: () => void
  clearNotice: () => void
}

export const TemplateContext = createContext<TemplateContextValue | null>(null)

export function useTemplateState(): TemplateContextValue {
  const [state, setState] = useState(() => loadTemplateConfig())
  const template = useMemo(() => compileTemplate(state.config), [state.config])

  const save = useCallback((next: TemplateConfig) => {
    const validated = saveTemplateConfig(next)
    setState({ config: validated, notice: '' })
    return validated
  }, [])

  const reset = useCallback(() => {
    removeStoredTemplate()
    setState({ config: COURT_CONFIG, notice: '' })
  }, [])

  const clearNotice = useCallback(() => {
    setState((prev) => (prev.notice ? { ...prev, notice: '' } : prev))
  }, [])

  return useMemo(
    () => ({ config: state.config, template, notice: state.notice, save, reset, clearNotice }),
    [state.config, state.notice, template, save, reset, clearNotice],
  )
}

export function useTemplate(): TemplateContextValue {
  const ctx = useContext(TemplateContext)
  const fallback = useTemplateState()
  return ctx ?? fallback
}
