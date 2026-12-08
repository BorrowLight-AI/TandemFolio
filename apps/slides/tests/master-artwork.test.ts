// @vitest-environment node
import { readFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { createBrowserSlidesHost } from '../src/renderer/host/browser-slides-api'

it('adds artwork to the addressed master and layout with shared Undo, and reopens the native parts', async () => {
  const original = await readFile(
    new URL(
      '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
      import.meta.url,
    ),
  )
  const host = createBrowserSlidesHost()
  async function load(data: Uint8Array) {
    return host.adapter.execute({
      commandId: 'load',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: {
        blobId: 'file',
        name: 'master.pptx',
        size: data.byteLength,
        data: Uint8Array.from(data).buffer,
      },
    })
  }
  await load(original)
  const parts = (await host.api.masterEnter(1280))!.items
  const master = parts.find((item) => item.kind === 'master')!
  const layout = parts.find((item) => item.kind === 'layout')!
  const extra = { xEmu: 100000, yEmu: 120000, widthEmu: 2100000, heightEmu: 500000 }
  const add = (partPath: string, kind: string, props: Record<string, unknown> = {}) =>
    host.adapter.execute({
      commandId: kind,
      baseRevision: 1,
      operation: 'pptx.master.object.add',
      arguments: { partPath, kind, ...extra, ...props },
    })
  expect(await add(master.partPath, 'textbox', { text: 'Master artwork' })).toMatchObject({
    ok: true,
    output: { added: true, partPath: master.partPath },
  })
  expect(await add(layout.partPath, 'ellipse', { fillColor: '#ABCDEF' })).toMatchObject({
    ok: true,
    output: { partPath: layout.partPath },
  })
  const initialLayout = await host.api.masterOpen(layout.partPath)
  const arrow = await add(layout.partPath, 'lineArrow', { heightEmu: 0 })
  expect(arrow).toMatchObject({ ok: true })
  expect((await host.api.masterOpen(layout.partPath))!.nodes).toHaveLength(
    initialLayout!.nodes.length + 1,
  )
  await host.api.undo()
  expect((await host.api.masterOpen(layout.partPath))!.nodes).toHaveLength(
    initialLayout!.nodes.length,
  )
  await host.api.redo()
  const recovery = await host.adapter.recoverySnapshot!()
  const saved = await JSZip.loadAsync(recovery!.data)
  expect(await saved.file(master.partPath)!.async('string')).toContain('Master artwork')
  const layoutXml = await saved.file(layout.partPath)!.async('string')
  expect(layoutXml).toContain('prst="ellipse"')
  expect(layoutXml).toContain('val="ABCDEF"')
  expect(layoutXml).toContain('<p:cxnSp>')
  await load(new Uint8Array(recovery!.data))
  expect((await host.api.masterOpen(layout.partPath))!.nodes).toHaveLength(
    initialLayout!.nodes.length + 1,
  )
})
