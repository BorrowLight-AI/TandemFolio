// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { executePptxOperation } from '../src/renderer/operations/registry'
import { expect, it } from 'vitest'
import { nativeDiagramFixture } from '../../../packages/pptx-engine/tests/fixtures/native-diagram'
import { BrowserPresentation } from '../src/renderer/host/browser-presentation'

it('edits the selected native diagram hierarchy, layout and colours through ordinary presentation undo and save', async () => {
  const bytes = await nativeDiagramFixture()
  const pres = await BrowserPresentation.open('diagram.pptx', Uint8Array.from(bytes).buffer)
  const id = pres.render(0).nodes.at(-1)!.sourceId
  expect(
    await pres.editNativeSmartArt(0, id, { action: 'addAfter', path: [0], text: 'Review' }),
  ).toBeTruthy()
  expect(await pres.editNativeSmartArt(0, id, { action: 'demote', path: [1] })).toBeTruthy()
  expect((await pres.nativeSmartArt(0, id))?.items[0]).toMatchObject({
    text: 'Plan',
    children: [{ text: 'Review' }],
  })
  expect(
    await pres.editNativeSmartArt(0, id, { action: 'setLayout', layout: 'organizationChart' }),
  ).toBeTruthy()
  expect(
    await pres.editNativeSmartArt(0, id, { action: 'setColors', colors: 'colorful' }),
  ).toBeTruthy()
  expect(await pres.editNativeSmartArt(0, id, { action: 'delete', path: [0, 0] })).toBeTruthy()
  expect(await pres.undo()).toBe(true)
  const reopened = await BrowserPresentation.open(
    'saved.pptx',
    Uint8Array.from(await pres.save()).buffer,
  )
  const nextId = reopened.render(0).nodes.at(-1)!.sourceId
  expect(await reopened.nativeSmartArt(0, nextId)).toMatchObject({
    layout: 'organizationChart',
    colors: 'colorful',
    items: [{ text: 'Plan', children: [{ text: 'Review' }] }, { text: 'Ship' }],
  })
})

it('lists editable node paths from the mounted diagram via the typed command', async () => {
  const bytes = await nativeDiagramFixture(),
    pres = await BrowserPresentation.open('diagram.pptx', Uint8Array.from(bytes).buffer)
  const objectId = pres.render(0).nodes.at(-1)!.sourceId
  const result = await executePptxOperation(
    { operation: 'pptx.smartart.inspect', arguments: { slideIndex: 0, objectId } },
    {
      loadStaged: async () => {
        throw new Error('unused')
      },
      save: async () => {
        throw new Error('unused')
      },
      getNativeSmartArt: (slideIndex, id) => pres.nativeSmartArt(slideIndex, id),
    },
  )
  expect(result).toMatchObject({
    ok: true,
    output: {
      nodes: [
        { path: [0], text: 'Plan' },
        { path: [1], text: 'Ship' },
      ],
      textOnly: false,
    },
  })
})
