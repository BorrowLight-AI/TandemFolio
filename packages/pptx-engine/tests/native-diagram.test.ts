// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { expect, it } from 'vitest'
import { openPptx, savePptx, inspectNativeDiagram, editNativeDiagram } from '../src/index'
import { nativeDiagramFixture } from './fixtures/native-diagram'

it('edits an imported diagram node, regenerates its drawing and reopens the editable native frame', async () => {
  const opened = await openPptx(await nativeDiagramFixture())
  const frame = opened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  )!
  expect(frame).toBeDefined()
  expect(inspectNativeDiagram(opened, 0, frame.id)).toMatchObject({
    layout: 'basicProcess',
    items: [{ text: 'Plan' }, { text: 'Ship' }],
  })
  expect(
    editNativeDiagram(opened, 0, frame.id, { action: 'setText', path: [0], text: 'Design' }),
  ).toBeTruthy()
  const reopened = await openPptx(await savePptx(opened))
  const next = reopened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  )!
  expect(inspectNativeDiagram(reopened, 0, next.id)?.items[0]?.text).toBe('Design')
  expect(reopened.archive.readText('ppt/diagrams/drawing1.xml')).toContain('Design')
})

it('keeps the other slide’s native data and cached drawing intact when two slides share diagram parts', async () => {
  const { duplicateSlide } = await import('../src/index')
  const opened = await openPptx(await nativeDiagramFixture())
  const copy = duplicateSlide(opened, 0)!
  const frame = copy.elements.find((e) => e.type === 'passthrough' && e.kind === 'smartart')!
  const before = opened.archive.readText('ppt/diagrams/drawing1.xml')
  expect(
    editNativeDiagram(opened, 1, frame.id, { action: 'setText', path: [1], text: 'Deploy' }),
  ).toBeTruthy()
  const reread = await openPptx(await savePptx(opened))
  const items = reread.deck.slides.map(
    (slide, i) =>
      inspectNativeDiagram(
        reread,
        i,
        slide.elements.find((e) => e.type === 'passthrough' && e.kind === 'smartart')!.id,
      )?.items,
  )
  expect(items.map((nodes) => nodes?.[1]?.text)).toEqual(['Ship', 'Deploy'])
  expect(reread.archive.readText('ppt/diagrams/drawing1.xml')).toBe(before)
})
