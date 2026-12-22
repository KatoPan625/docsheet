import type { ReactNode } from 'react'
import { TemplateContext, useTemplateState } from './useTemplate'

export function TemplateProvider({ children }: { children: ReactNode }) {
  const value = useTemplateState()
  return <TemplateContext.Provider value={value}>{children}</TemplateContext.Provider>
}
