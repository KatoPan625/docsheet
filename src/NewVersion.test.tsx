// @vitest-environment happy-dom
import { act } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { NewVersion } from './NewVersion'

const page = (script: string) => `<div id="root"></div><script type="module" src="${script}"></script>`
let root: Root
let answer: () => Response

const back = () => act(async () => void document.dispatchEvent(new Event('visibilitychange')))

beforeEach(async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal('fetch', vi.fn(async () => answer()))
  answer = () => new Response(page('/assets/index-old.js'))
  document.body.innerHTML = '<div id="app"></div>'
  const script = document.createElement('script')
  script.setAttribute('type', 'module')
  // set as text only: happy-dom must not load it
  script.getAttribute = (name) => (name === 'src' ? '/assets/index-old.js' : null)
  vi.spyOn(document, 'querySelector').mockReturnValue(script)
  root = createRoot(document.getElementById('app')!)
  await act(async () => root.render(<NewVersion />))
})

afterEach(async () => {
  await act(async () => root.unmount())
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

it('tells a tab opened earlier that the site has a newer version', async () => {
  expect(document.body.textContent).toBe('')
  answer = () => new Response(page('/assets/index-new.js'))
  await back()
  expect(document.body.textContent).toContain('đã có bản mới')
})

it('says nothing without a network, on a server error or behind a login page', async () => {
  answer = () => {
    throw new TypeError('Failed to fetch')
  }
  await back()
  answer = () => new Response(page('/assets/index-new.js'), { status: 500 })
  await back()
  answer = () => new Response('<h1>Wi-Fi login</h1>')
  await back()
  expect(document.body.textContent).toBe('')
})
