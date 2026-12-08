import { createElement } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { expect, it, vi } from 'vitest'
import { SlideSizeDialog } from '../src/renderer/components/SlideSizeDialog'

it('keeps exact untouched dimensions across units and rejects invalid custom input', () => {
  // jsdom does not implement native dialog opening and closing.
  const dialogMethods = { showModal: () => {}, close: () => {} }
  for (const [method, fn] of Object.entries(dialogMethods)) {
    Object.defineProperty(HTMLDialogElement.prototype, method, { configurable: true, value: fn })
  }
  const container = document.body.appendChild(document.createElement('div'))
  const root = createRoot(container)
  const onApply = vi.fn()
  const initial = { cx: 10374001, cy: 7464007 }
  flushSync(() =>
    root.render(
      createElement(SlideSizeDialog, {
        initial,
        defaultUnit: 'in',
        onClose: vi.fn(),
        onApply,
      }),
    ),
  )
  try {
    const unit = container.querySelector('select')!
    const width = container.querySelector('input')!
    const ok = container.querySelector<HTMLButtonElement>('button.primary')!
    flushSync(() => {
      unit.value = 'mm'
      unit.dispatchEvent(new Event('change', { bubbles: true }))
    })
    expect(width.value).toBe('288.2')
    ok.click()
    expect(onApply).toHaveBeenLastCalledWith(initial.cx, initial.cy)
    const setInput = (value: string) =>
      flushSync(() => {
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
          width,
          value,
        )
        width.dispatchEvent(new Event('input', { bubbles: true }))
      })
    setInput('1')
    expect(ok.disabled).toBe(true)
    expect(width.getAttribute('aria-invalid')).toBe('true')
    setInput('299,25')
    expect(ok.disabled).toBe(false)
    ok.click()
    expect(onApply).toHaveBeenLastCalledWith(10773000, initial.cy)
  } finally {
    root.unmount()
    container.remove()
    for (const method of Object.keys(dialogMethods))
      Reflect.deleteProperty(HTMLDialogElement.prototype, method)
  }
})
