// @vitest-environment node
import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  getSlideAdvanceTime,
  narrationSpids,
} from '@genoffice/pptx-engine'
import { narrationWav } from '../../../packages/pptx-engine/tests/fixtures/narration-audio'
import { createBrowserSlidesHost } from '../src/renderer/host/browser-slides-api'

function presentation() {
  const host = createBrowserSlidesHost()
  let sequence = 0
  const execute = (operation: string, args: Record<string, unknown> = {}) =>
    host.adapter.execute({
      commandId: String(++sequence),
      baseRevision: sequence - 1,
      operation,
      arguments: args,
    })
  return { host, execute }
}

describe('mounted slide narration', () => {
  it('keeps separate undo steps when the presenter and an MCP command save recordings on different slides together', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const data = narrationWav(200).toString('base64')
    const [presenter, agent] = await Promise.all([
      host.api.setNarration([{ slideIndex: 0, data }]),
      execute('pptx.narration.set', { slides: [{ slideIndex: 1, data }] }),
    ])
    expect(presenter).toBe(1)
    expect(agent).toMatchObject({ ok: true, output: { changedSlides: 1 } })
    await host.api.restoreHistory('undo')
    expect(await host.api.getNarration(0)).toMatchObject({ recordings: [{ durationMs: 200 }] })
    expect(await host.api.getNarration(1)).toMatchObject({ recordings: [] })
    await host.api.restoreHistory('undo')
    expect(await host.api.getNarration(0)).toMatchObject({ recordings: [] })
  })

  it('rejects a pending take when a deleted slide part name is reused by a different slide', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const target = host.api.getNarrationTarget()!
    await execute('pptx.slide.delete', { slideIndex: 1 })
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    expect(
      await host.api.setNarration(
        [{ slideIndex: 1, data: narrationWav(150).toString('base64') }],
        target,
      ),
    ).toBeNull()
    expect(await host.api.getNarration(1)).toMatchObject({ recordings: [] })
  })

  it('preserves the presenter’s selected shape when recording materializes the slide', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    const added = await execute('pptx.object.add', {
      slideIndex: 0,
      kind: 'rect',
      xEmu: 20,
      yEmu: 30,
      widthEmu: 2000,
      heightEmu: 1000,
    })
    expect(added.ok).toBe(true)
    if (!added.ok) throw new Error('shape missing')
    expect(
      await execute('pptx.selection.set', { slideIndex: 0, objectIds: [added.output?.objectId] }),
    ).toMatchObject({ ok: true })
    const selectedShape = () =>
      (
        host.adapter.snapshot(1).selection as { selectedObjects: { type: string }[] }
      ).selectedObjects.map((n) => n.type)
    expect(selectedShape()).toEqual(['shape'])
    await execute('pptx.narration.set', {
      slides: [{ slideIndex: 0, data: narrationWav(500).toString('base64') }],
    })
    expect(selectedShape()).toEqual(['shape'])
  })

  it('preserves the whole presentation and its redo branch when any recording in a batch is invalid', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const data = narrationWav(310).toString('base64')
    const valid = { slideIndex: 0, data }
    await execute('pptx.narration.set', { slides: [valid] })
    await host.api.restoreHistory('undo')
    for (const second of [
      { ...valid },
      { slideIndex: 2, data },
      { slideIndex: 1, data: narrationWav(310).subarray(0, 70).toString('base64') },
    ]) {
      const rejected = await execute('pptx.narration.set', { slides: [valid, second] })
      expect(rejected).toMatchObject({ ok: false, error: 'invalid_arguments' })
      expect(rejected).not.toHaveProperty('recovery')
      expect(await host.api.getNarration(0)).toMatchObject({ advanceMs: null, recordings: [] })
    }
    expect(await host.api.restoreHistory('redo')).toBeTruthy()
    expect(await host.api.getNarration(0)).toMatchObject({
      advanceMs: 310,
      recordings: [{ durationMs: 310 }],
    })
  })

  it('keeps a pending take attached to the recorded slide after insertion and rejects it in a replacement deck', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const target = host.api.getNarrationTarget()!
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const recorded = [{ slideIndex: 1, data: narrationWav(180).toString('base64') }]
    expect(await host.api.setNarration(recorded, target)).toBe(1)
    expect(await host.api.getNarration(1)).toMatchObject({ recordings: [] })
    expect(await host.api.getNarration(2)).toMatchObject({ recordings: [{ durationMs: 180 }] })
    const data = Uint8Array.from(await createBlankPptx()).buffer
    expect(
      await execute('pptx.document.load_staged', {
        name: 'Second.pptx',
        blobId: 'replacement',
        size: data.byteLength,
        data,
      }),
    ).toMatchObject({ ok: true })
    expect(await host.api.setNarration([{ ...recorded[0]!, slideIndex: 0 }], target)).toBeNull()
    expect(await host.api.getNarration(0)).toMatchObject({ recordings: [] })
  })

  it('clears only recorded audio, retaining advance time, ordinary audio and the other slide until one undo', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const data = narrationWav(220).toString('base64')
    const ordinary = await execute('pptx.media.add_bytes', {
      slideIndex: 0,
      kind: 'audio',
      name: 'Song',
      extension: 'wav',
      data,
      xEmu: 10,
      yEmu: 10,
      widthEmu: 1000,
      heightEmu: 1000,
    })
    expect(ordinary.ok).toBe(true)
    await execute('pptx.narration.set', {
      slides: [0, 1].map((slideIndex) => ({ slideIndex, data })),
    })
    const clear = () => execute('pptx.narration.clear', { slideIndexes: [0] })
    expect(await clear()).toMatchObject({ ok: true, output: { changedSlides: 1 } })
    const emptyClear = await clear()
    expect(emptyClear).toMatchObject({ ok: true, output: { changedSlides: 0 } })
    expect(emptyClear).not.toHaveProperty('recovery')
    expect(await host.api.getNarration(0)).toMatchObject({ recordings: [], advanceMs: 220 })
    expect(await host.api.getNarration(1)).toMatchObject({ recordings: [{ durationMs: 220 }] })
    const song = (await host.api.getRenderSlides())?.[0]?.nodes.find(
      (n) => n.type === 'picture' && n.name === 'Song',
    )
    expect(song).toBeDefined()
    expect(await host.api.getMediaData(0, song!.sourceId)).toEqual({
      kind: 'audio',
      dataUrl: 'data:audio/wav;base64,' + data,
    })
    await host.api.restoreHistory('undo')
    expect(await host.api.getNarration(0)).toMatchObject({ recordings: [{ durationMs: 220 }] })
  })

  it('writes one recording per page, saves native timings and undoes both pages together', async () => {
    const { host, execute } = presentation()
    await execute('pptx.document.create_blank')
    await execute('pptx.slide.add_blank', { afterSlideIndex: 0 })
    const slides = [
      { slideIndex: 0, data: narrationWav(350).toString('base64'), advanceMs: 600 },
      { slideIndex: 1, data: narrationWav(280, 780).toString('base64') },
    ]
    const written = await execute('pptx.narration.set', { slides })
    expect(written).toMatchObject({ ok: true, output: { changedSlides: 2 } })
    if (!written.ok || !written.recovery) throw new Error('missing presentation checkpoint')
    const reopened = await openPptx(new Uint8Array(written.recovery.data))
    expect(reopened.deck.slides.map(getSlideAdvanceTime)).toEqual([600, 280])
    expect(reopened.deck.slides.map((slide) => narrationSpids(slide).length)).toEqual([1, 1])
    const inspect = () => execute('pptx.narration.get', { slideIndex: 0 })
    const first = await inspect()
    expect(first).toMatchObject({
      ok: true,
      output: {
        slideIndex: 0,
        advanceMs: 600,
        showNarration: true,
        useTimings: true,
        recordings: [{ objectId: expect.any(String), durationMs: 350 }],
      },
    })
    expect(first).not.toHaveProperty('recovery')
    await host.api.restoreHistory('undo')
    expect(await inspect()).toMatchObject({ output: { advanceMs: null, recordings: [] } })
    await execute('pptx.history.redo')
    expect(await inspect()).toMatchObject({
      output: { advanceMs: 600, recordings: [{ durationMs: 350 }] },
    })
  })
})
