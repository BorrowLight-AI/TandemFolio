// @vitest-environment node
import { describe, expect, it } from 'vitest'
import { createBrowserSlidesHost } from '../src/renderer/host/browser-slides-api'
import { BrowserPresentation } from '../src/renderer/host/browser-presentation'
import { presetSize } from '../src/renderer/slide-size'

describe('PPTX page settings in the mounted presentation', () => {
  it('shares paper, orientation and custom settings between editor, Agent, history and saved PPTX', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'new-deck',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const portraitA4 = presetSize('A4', true)
    const landscapeA3 = presetSize('A3', false)
    const custom = { cx: 10000001, cy: 8000003 }

    for (const [index, size] of [portraitA4, landscapeA3, custom].entries()) {
      const result = await host.adapter.execute({
        commandId: 'resize-' + index,
        baseRevision: index + 1,
        operation: 'pptx.slide.set_size',
        arguments: { widthEmu: size.cx, heightEmu: size.cy },
      })
      if (!result.ok || !result.recovery) throw new Error('Expected resized presentation bytes')
      expect(await host.api.getSlideSize()).toEqual(size)
      const reopened = await BrowserPresentation.open(
        result.recovery.fileName,
        result.recovery.data,
      )
      expect(reopened.size).toEqual(size)
    }

    await host.api.undo()
    expect(await host.api.getSlideSize()).toEqual(landscapeA3)
    // Selecting the currently-active preset must preserve the ability to redo.
    expect(await host.api.setSlideSize(landscapeA3)).toBeNull()
    await host.api.redo()
    expect(await host.api.getSlideSize()).toEqual(custom)
  })

  it('rejects a size beyond the PPTX limit without changing the slide or undo history', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'new-deck',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const initial = await host.api.getSlideSize()
    const invalid = { cx: 57 * 914400, cy: 914400 }
    const result = await host.adapter.execute({
      commandId: 'oversize',
      baseRevision: 1,
      operation: 'pptx.slide.set_size',
      arguments: { widthEmu: invalid.cx, heightEmu: invalid.cy },
    })
    expect(result).toMatchObject({ ok: false })
    expect(await host.api.setSlideSize(invalid)).toBeNull()
    expect(await host.api.getSlideSize()).toEqual(initial)
    expect(host.adapter.snapshot(1).dirty).toBe(false)
  })
})
