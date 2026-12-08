/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { webcrypto } from 'node:crypto'
import { afterEach, expect, it, vi } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { installBrowserDesktop } from '../src/renderer/host/browser-desktop'
import { compareWithFile } from '../src/renderer/review-actions'

afterEach(() => vi.unstubAllGlobals())

it('compares a second identically named file without redirecting Save to it', async () => {
  const original = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Original</w:t></w:r></w:p>' })
  const revised = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Revised</w:t></w:r></w:p>' })
  const handle = (bytes: Uint8Array) => {
    const write = vi.fn()
    return {
      getFile: async () => ({
        name: 'report.docx',
        lastModified: 1,
        arrayBuffer: async () => bytes.slice().buffer,
      }),
      createWritable: async () => ({ write, close: vi.fn() }),
      write,
    }
  }
  const first = handle(original)
  const other = handle(revised)
  vi.stubGlobal('crypto', webcrypto)
  vi.stubGlobal(
    'showOpenFilePicker',
    vi.fn().mockResolvedValueOnce([first]).mockResolvedValueOnce([other]),
  )
  installBrowserDesktop()
  const opened = (await window.desktop.openDocx())!
  const ctx = {
    doc: { parsed: await parseDocx(original) },
    setCompareResult: vi.fn(),
    setStatus: vi.fn(),
  }
  await compareWithFile(
    ctx as unknown as Parameters<typeof compareWithFile>[0],
    async () => ctx.doc.parsed,
  )
  expect(ctx.setCompareResult).toHaveBeenCalledOnce()
  const edited = Uint8Array.of(1, 2, 3).buffer
  expect(await window.desktop.saveDocx(opened.path, edited)).toMatchObject({ ok: true })
  expect(first.write).toHaveBeenCalledWith(edited)
  expect(other.write).not.toHaveBeenCalled()
})
