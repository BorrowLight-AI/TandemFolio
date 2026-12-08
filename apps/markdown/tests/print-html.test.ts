/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { expect, it } from 'vitest'
import { buildPrintHtml } from '../src/renderer/export/printHtml'

it('allows a printed table to continue on the next page between rows', () => {
  const html = buildPrintHtml(document.createElement('div'), 'Notes')
  const protectedRows = [...html.matchAll(/([^{}]+)\{([^{}]*)\}/g)]
    .filter(([, , css]) => /break-inside:\s*avoid/.test(css))
    .flatMap(([, selectors]) => selectors.split(',').map((tag) => tag.trim()))
  expect(protectedRows).toContain('tr')
  expect(protectedRows).not.toContain('table')
})

it('uses physical page margins and retains highlights and images on paper', () => {
  const html = buildPrintHtml(document.createElement('div'), 'Paper')
  expect(html).toMatch(/@page\s*\{[^}]*margin:\s*2cm/)
  expect(html).toMatch(/@media print[\s\S]*?print-color-adjust:\s*exact/)
  expect(html).toMatch(/img\s*\{[^}]*break-inside:\s*avoid/)
})
