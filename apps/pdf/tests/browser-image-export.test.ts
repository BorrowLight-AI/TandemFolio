/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { afterEach, expect, it, vi } from 'vitest'
import { createBrowserPdfHost } from '../src/renderer/host/browser-pdf-api'

afterEach(() => vi.restoreAllMocks())

it('downloads each rasterized page with the selected JPEG type, page number and filename', async () => {
  const urls = vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:test')
  vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => {})
  const names: string[] = []
  vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
    this: HTMLAnchorElement,
  ) {
    names.push(this.download)
  })
  const result = await createBrowserPdfHost().api.exportImages({
    images: ['/9j/2Q=='],
    pageNumbers: [3],
    baseName: 'April',
    format: 'jpg',
  })
  expect(result).toMatchObject({ ok: true, count: 1 })
  expect(names).toEqual(['April-3.jpg'])
  expect(urls.mock.calls[0]?.[0]).toMatchObject({ type: 'image/jpeg' })
})
