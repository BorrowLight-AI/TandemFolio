// @vitest-environment node
// Modified by TandemFolio contributors for browser-hosted chart workbook coverage.
import { readFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'

import { createBrowserSlidesHost } from '../src/renderer/host/browser-slides-api'
import type { OpenResult } from '../src/shared/ipc'
import type { ShapeRenderNode } from '@genoffice/pptx-render'
import { BrowserPresentation } from '../src/renderer/host/browser-presentation'
import { salesAreas, salesChart, salesChartWithNamedAreas, salesWorkbook } from '../../../packages/pptx-engine/tests/fixtures/chart-reference-data'

import { salesChartWithTableSources } from '../../../packages/pptx-engine/tests/fixtures/chart-table-data'

describe('PPTX browser operation integration', () => {
  it('allows initialization of an untouched mounted blank presentation without replacement confirmation', async () => {
    const fakeWindow = { location: { href: 'https://example.test/slides/index.html' } } as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    vi.stubGlobal('window', fakeWindow)
    try {
      const host = createBrowserSlidesHost()
      await host.api.newBlank(1200)
      await expect(
        host.adapter.execute({
          commandId: 'initialize-blank',
          baseRevision: 0,
          operation: 'pptx.document.create_blank',
          arguments: {},
        }),
      ).resolves.toMatchObject({ ok: true, output: { slideCount: 1 } })
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it.each(['abc.pptx', 'Untitled.pptx'])(
    'protects a clean restored %s even if it contains only one empty slide',
    async (name) => {
      const presentation = await BrowserPresentation.blank()
      const bytes = await presentation.checkpoint()
      const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
      const host = createBrowserSlidesHost()
      await expect(
        host.adapter.execute({
          commandId: 'restore-document',
          baseRevision: 0,
          operation: 'pptx.document.load_staged',
          arguments: { blobId: 'restore', name, size: bytes.byteLength, data },
        }),
      ).resolves.toMatchObject({ ok: true })
      const restored = structuredClone(host.adapter.snapshot(1))
      expect(restored.dirty).toBe(false)
      expect(restored.fileName).toBe(name)
      await expect(
        host.adapter.execute({
          commandId: 'reset-restored-document',
          baseRevision: 1,
          operation: 'pptx.document.create_blank',
          arguments: {},
        }),
      ).resolves.toMatchObject({ ok: false, message: expect.stringContaining('confirmReplace') })
      expect(host.adapter.snapshot(1)).toEqual(restored)
    },
  )

  it('requires replacement confirmation for an unnamed edited presentation, including after undo', async () => {
    const host = createBrowserSlidesHost()
    await expect(
      host.adapter.execute({
        commandId: 'initial-blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      }),
    ).resolves.toMatchObject({ ok: true, output: { slideCount: 1 } })
    await expect(
      host.adapter.execute({
        commandId: 'edit-blank',
        baseRevision: 1,
        operation: 'pptx.slide.add_blank',
        arguments: { afterSlideIndex: 0 },
      }),
    ).resolves.toMatchObject({ ok: true })
    const edited = structuredClone(host.adapter.snapshot(2))
    await expect(
      host.adapter.execute({
        commandId: 'unconfirmed-reset',
        baseRevision: 2,
        operation: 'pptx.document.create_blank',
        arguments: { confirmReplace: false },
      }),
    ).resolves.toMatchObject({ ok: false, message: expect.stringContaining('confirmReplace') })
    expect(host.adapter.snapshot(2)).toEqual(edited)
    await expect(
      host.adapter.execute({
        commandId: 'undo-edit',
        baseRevision: 2,
        operation: 'pptx.history.undo',
        arguments: {},
      }),
    ).resolves.toMatchObject({ ok: true })
    expect(host.adapter.snapshot(3).dirty).toBe(false)
    await expect(
      host.adapter.execute({
        commandId: 'reset-after-undo',
        baseRevision: 3,
        operation: 'pptx.document.create_blank',
        arguments: {},
      }),
    ).resolves.toMatchObject({ ok: false, message: expect.stringContaining('confirmReplace') })
    await expect(
      host.adapter.execute({
        commandId: 'redo-preserved-edit',
        baseRevision: 3,
        operation: 'pptx.history.redo',
        arguments: {},
      }),
    ).resolves.toMatchObject({ ok: true })
    expect(host.adapter.snapshot(4).selection).toMatchObject({ slideCount: 2 })
  })

  it('writes the first PPTX save to the selected local file before reporting success', async () => {
    let persisted = new ArrayBuffer(0)
    const writable = {
      write: vi.fn(async (data: FileSystemWriteChunkType) => {
        if (data instanceof ArrayBuffer) persisted = data.slice(0)
        else if (ArrayBuffer.isView(data)) {
          persisted = data.buffer.slice(
            data.byteOffset,
            data.byteOffset + data.byteLength,
          ) as ArrayBuffer
        } else if (data instanceof Blob) persisted = await data.arrayBuffer()
        else throw new Error('Unexpected PPTX write payload.')
      }),
      close: vi.fn(async () => undefined),
    }
    const handle = {
      kind: 'file' as const,
      name: 'Quarterly Review.pptx',
      createWritable: vi.fn(async () => writable as unknown as FileSystemWritableFileStream),
      getFile: vi.fn(async () => new File([persisted], 'Quarterly Review.pptx')),
    } as unknown as FileSystemFileHandle
    const fakeWindow = {
      location: { href: 'https://example.test/slides/index.html' },
      showSaveFilePicker: vi.fn(async () => handle),
    } as unknown as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    vi.stubGlobal('window', fakeWindow)

    try {
      const host = createBrowserSlidesHost()
      await host.adapter.execute({
        commandId: 'blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      })

      await expect(host.api.save()).resolves.toEqual({
        ok: true,
        path: 'Quarterly Review.pptx',
      })
      expect(writable.close).toHaveBeenCalledOnce()
      expect(persisted.byteLength).toBeGreaterThan(0)
      const reopened = await BrowserPresentation.open('Quarterly Review.pptx', persisted)
      expect(reopened.slideCount).toBe(1)
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('overwrites the selected PPTX file on later saves without reopening the picker', async () => {
    let persisted = new ArrayBuffer(0)
    const createWritable = vi.fn(
      async () =>
        ({
          write: async (data: FileSystemWriteChunkType) => {
            if (!(data instanceof ArrayBuffer)) throw new Error('Expected PPTX ArrayBuffer bytes.')
            persisted = data.slice(0)
          },
          close: async () => undefined,
        }) as unknown as FileSystemWritableFileStream,
    )
    const handle = {
      kind: 'file' as const,
      name: 'Quarterly Review.pptx',
      createWritable,
    } as unknown as FileSystemFileHandle
    const showSaveFilePicker = vi.fn(async () => handle)
    const fakeWindow = {
      location: { href: 'https://example.test/slides/index.html' },
      showSaveFilePicker,
    } as unknown as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    vi.stubGlobal('window', fakeWindow)

    try {
      const host = createBrowserSlidesHost()
      await host.adapter.execute({
        commandId: 'blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      })

      await host.api.save()
      await host.adapter.execute({
        commandId: 'slide',
        baseRevision: 1,
        operation: 'pptx.slide.add_blank',
        arguments: { afterSlideIndex: 0 },
      })
      await host.api.save()

      expect(showSaveFilePicker).toHaveBeenCalledOnce()
      expect(createWritable).toHaveBeenCalledTimes(2)
      const reopened = await BrowserPresentation.open('Quarterly Review.pptx', persisted)
      expect(reopened.slideCount).toBe(2)
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('saves a PPTX copy to a newly selected file and adopts its name', async () => {
    const bytesByName = new Map<string, ArrayBuffer>()
    const fileHandle = (name: string): FileSystemFileHandle =>
      ({
        kind: 'file' as const,
        name,
        createWritable: async () =>
          ({
            write: async (data: FileSystemWriteChunkType) => {
              if (!(data instanceof ArrayBuffer))
                throw new Error('Expected PPTX ArrayBuffer bytes.')
              bytesByName.set(name, data.slice(0))
            },
            close: async () => undefined,
          }) as unknown as FileSystemWritableFileStream,
      }) as unknown as FileSystemFileHandle
    const firstHandle = fileHandle('Quarterly Review.pptx')
    const renamedHandle = fileHandle('Renamed Deck.pptx')
    const showSaveFilePicker = vi
      .fn<() => Promise<FileSystemFileHandle>>()
      .mockResolvedValueOnce(firstHandle)
      .mockResolvedValueOnce(renamedHandle)
    const fakeWindow = {
      location: { href: 'https://example.test/slides/index.html' },
      showSaveFilePicker,
    } as unknown as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    vi.stubGlobal('window', fakeWindow)

    try {
      const host = createBrowserSlidesHost()
      await host.adapter.execute({
        commandId: 'blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      })
      await host.api.save()

      await expect(host.api.saveAs('Quarterly Review.pptx')).resolves.toEqual({
        ok: true,
        path: 'Renamed Deck.pptx',
      })
      expect(host.adapter.snapshot(2).fileName).toBe('Renamed Deck.pptx')
      expect(showSaveFilePicker).toHaveBeenCalledTimes(2)
      expect(bytesByName.get('Quarterly Review.pptx')?.byteLength).toBeGreaterThan(0)
      expect(bytesByName.get('Renamed Deck.pptx')?.byteLength).toBeGreaterThan(0)
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('does not report a PPTX save when the destination picker is cancelled', async () => {
    const fakeWindow = {
      location: { href: 'https://example.test/slides/index.html' },
      showSaveFilePicker: vi.fn(async () => {
        throw new DOMException('Cancelled', 'AbortError')
      }),
    } as unknown as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    vi.stubGlobal('window', fakeWindow)

    try {
      const host = createBrowserSlidesHost()
      await host.adapter.execute({
        commandId: 'blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      })

      await expect(host.api.save()).resolves.toEqual({ ok: false })
      expect(host.adapter.snapshot(1).fileName).toBeNull()
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('advances its recovery version only after the dirty presentation changes', async () => {
    const host = createBrowserSlidesHost()
    const recoveryVersion = (): number => {
      const version = host.adapter.recoveryVersion?.()
      if (typeof version !== 'number') throw new Error('PPTX recovery version is unavailable.')
      return version
    }

    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    expect(recoveryVersion()).toBe(0)

    await host.adapter.execute({
      commandId: 'slide-1',
      baseRevision: 1,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    })
    const changedVersion = recoveryVersion()
    expect(changedVersion).toBeGreaterThan(0)

    await host.adapter.recoverySnapshot?.()
    await host.adapter.recoverySnapshot?.()
    expect(recoveryVersion()).toBe(changedVersion)

    await host.adapter.execute({
      commandId: 'slide-2',
      baseRevision: 2,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 1 },
    })
    expect(recoveryVersion()).toBeGreaterThan(changedVersion)
  })

  it('exports retained image and PDF output through browser download primitives', async () => {
    const host = createBrowserSlidesHost()
    const downloads: string[] = []
    vi.stubGlobal('document', {
      createElement: vi.fn((tag: string) => {
        if (tag !== 'a') throw new Error(`Unexpected element: ${tag}`)
        return {
          href: '',
          download: '',
          click() {
            downloads.push(this.download)
          },
        }
      }),
    })
    const png =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9WlRjGQAAAAASUVORK5CYII='

    try {
      await expect(host.api.pickExportDir()).resolves.toBe('Downloads')
      await expect(
        host.api.exportImages({ dir: 'Downloads', baseName: 'Deck', pngsBase64: [png, png] }),
      ).resolves.toEqual({
        ok: true,
        paths: ['Downloads/Deck-01.png', 'Downloads/Deck-02.png'],
      })
      const objectUrls = vi.spyOn(URL, 'createObjectURL')
      await expect(
        host.api.exportImages({ dir: 'Downloads', baseName: 'Deck', format: 'jpg', pngsBase64: ['/9j/2Q=='] }),
      ).resolves.toEqual({ ok: true, paths: ['Downloads/Deck-01.jpg'] })
      expect(objectUrls.mock.calls.at(-1)?.[0]).toMatchObject({ type: 'image/jpeg' })
      objectUrls.mockRestore()
      await expect(host.api.pickExportPdfPath('Deck.pdf')).resolves.toBe('Deck.pdf')
      await expect(
        host.api.exportPdf({ filePath: 'Deck.pdf', pngsBase64: [png], widthPx: 16, heightPx: 9 }),
      ).resolves.toEqual({ ok: true, path: 'Deck.pdf' })
      expect(downloads).toEqual(['Deck-01.png', 'Deck-02.png', 'Deck-01.jpg', 'Deck.pdf'])
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('opens the mounted print options from MCP without rendering, printing or entering document history', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const before = structuredClone(host.adapter.snapshot(1))
    const open = vi.fn()
    const print = vi.spyOn(host.api, 'printSlides')
    const command = {
      commandId: 'show-print',
      baseRevision: 1,
      operation: 'pptx.document.open_print_dialog',
      arguments: { layout: 'handout9', order: 'vertical' },
    }
    expect(await host.adapter.execute(command)).toMatchObject({ ok: false })
    const off = host.api.onPrintDialog(open)
    expect(await host.adapter.execute(command)).toEqual({ ok: true, output: { opened: true } })
    expect(open).toHaveBeenLastCalledWith(command.arguments)
    expect(await host.adapter.execute({ ...command, arguments: {} })).toMatchObject({ ok: true })
    expect(open).toHaveBeenLastCalledWith({ layout: 'full', order: 'horizontal' })
    expect(
      await host.adapter.execute({ ...command, arguments: { order: 'reverse' } }),
    ).toMatchObject({ ok: false })
    expect(print).not.toHaveBeenCalled()
    expect(host.adapter.snapshot(1)).toEqual(before)
    expect(await host.api.undo()).toBeNull()
    off()
    expect(await host.adapter.execute(command)).toMatchObject({ ok: false })
  })

  it('prints retained full-page, handout, and notes layouts through an isolated browser frame', async () => {
    const host = createBrowserSlidesHost()
    const printed: string[] = []
    const frames: Array<{ srcdoc: string; onload: (() => void) | null; remove: () => void }> = []
    vi.stubGlobal('document', {
      createElement: vi.fn((tag: string) => {
        if (tag !== 'iframe') throw new Error(`Unexpected element: ${tag}`)
        const frame = {
          srcdoc: '',
          onload: null as (() => void) | null,
          style: { cssText: '' },
          contentWindow: {
            focus: vi.fn(),
            print: () => printed.push(frame.srcdoc),
          },
          remove: vi.fn(),
        }
        frames.push(frame)
        return frame
      }),
      body: {
        append: (frame: { onload: (() => void) | null }) => queueMicrotask(() => frame.onload?.()),
      },
    })

    try {
      await expect(
        host.api.printSlides({
          pngsBase64: ['AAAA', 'BBBB'],
          widthPx: 16,
          heightPx: 9,
          layout: 'notes',
          notes: ['First <note>', 'Second'],
        }),
      ).resolves.toEqual({ ok: true })
      expect(printed).toHaveLength(1)
      expect(printed[0]).toContain('First &lt;note&gt;')
      expect(printed[0]).toContain('data:image/png;base64,AAAA')
      for (const [layout, perPage] of [
        ['handout4', 4],
        ['handout9', 9],
      ] as const) {
        await host.api.printSlides({
          pngsBase64: Array.from({ length: perPage + 1 }, () => 'AAAA'),
          widthPx: 16,
          heightPx: 9,
          layout,
          order: 'vertical',
        })
        const html = printed.at(-1)!
        expect(html.match(/class="page handout h[49]"/g)).toHaveLength(2)
        expect(html).toContain('grid-auto-flow: column')
        expect(html.match(/data:image\/png;base64,AAAA/g)).toHaveLength(perPage + 1)
      }
      expect(frames[0]?.remove).toHaveBeenCalledOnce()
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('coordinates retained presenter and audience events through the browser host', async () => {
    const audience = { close: vi.fn(), closed: false }
    const fakeWindow = {
      location: { href: 'https://example.test/slides/index.html' },
      open: vi.fn(() => audience),
    } as unknown as Window
    Object.assign(fakeWindow, { parent: fakeWindow })
    const channels: FakeBroadcastChannel[] = []
    class FakeBroadcastChannel {
      onmessage: ((event: MessageEvent) => void) | null = null
      readonly postMessage = vi.fn()
      readonly close = vi.fn()
      constructor() {
        channels.push(this)
      }
    }
    vi.stubGlobal('window', fakeWindow)
    vi.stubGlobal('BroadcastChannel', FakeBroadcastChannel)

    try {
      const host = createBrowserSlidesHost()
      await host.adapter.execute({
        commandId: 'blank',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      })
      const sync = {
        idx: 0,
        played: 0,
        playing: false,
        fresh: true,
        ended: false,
        black: false,
      }
      const onSync = vi.fn()
      const onInk = vi.fn()
      const onNav = vi.fn()
      host.api.onShowSync(onSync)
      host.api.onShowInk(onInk)
      host.api.onAudienceNav(onNav)

      await expect(host.api.presenterStart()).resolves.toEqual({ audience: true })
      expect(fakeWindow.open).toHaveBeenCalledWith(
        expect.stringContaining('mode=audience'),
        'genoffice-pptx-audience',
        'popup',
      )
      channels[0]!.postMessage.mockClear()
      await host.api.addElement({
        slideIndex: 0,
        kind: 'rect',
        text: 'Updated during show',
        xPx: 10,
        yPx: 10,
        wPx: 50,
        hPx: 50,
        fitWidthPx: 1200,
      })
      await vi.waitFor(() =>
        expect(channels[0]?.postMessage).toHaveBeenCalledWith(
          expect.objectContaining({
            type: 'snapshot',
            slides: expect.any(Array),
            size: expect.objectContaining({ cx: expect.any(Number), cy: expect.any(Number) }),
          }),
        ),
      )
      host.api.presenterSync(sync)
      host.api.presenterInk({ type: 'clear' })
      host.api.audienceNav('next')
      expect(onSync).toHaveBeenCalledWith(sync)
      expect(onInk).toHaveBeenCalledWith({ type: 'clear' })
      expect(onNav).toHaveBeenCalledWith('next')
      await expect(host.api.audienceReady()).resolves.toEqual(sync)
      await expect(host.api.presenterSwap()).resolves.toBe(false)
      await host.api.presenterEnd()
      expect(audience.close).toHaveBeenCalledOnce()
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('sets and reads PPTX animations through the registry-owned browser primitive', async () => {
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'shape',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 1_000,
        heightEmu: 1_000,
      },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getShapeKeys(0)).resolves.toEqual([
      { sourceId: objectId, spid: expect.any(Number), name: expect.any(String) },
    ])
    await expect(
      host.adapter.execute({
        commandId: 'animation',
        baseRevision: 2,
        operation: 'pptx.animation.set',
        arguments: {
          slideIndex: 0,
          animations: [
            { objectId, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
          ],
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { animationCount: 1 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await expect(host.api.getAnimations(0)).resolves.toEqual([
      expect.objectContaining({
        sourceId: objectId,
        effect: 'fade',
        trigger: 'onClick',
        durationMs: 500,
        delayMs: 0,
      }),
    ])
    const page = await host.adapter.execute({
      commandId: 'animation-page',
      baseRevision: 3,
      operation: 'pptx.animation.list',
      arguments: { slideIndex: 0, limit: 1 },
    })
    expect(page).toMatchObject({
      ok: true,
      output: {
        total: 1,
        nextOffset: null,
        items: [
          { index: 0, objectId, effect: 'fade', durationMs: 500, delayMs: 0, trigger: 'onClick' },
        ],
      },
    })
    expect(page).not.toHaveProperty('recovery')
    expect((opened as OpenResult | null)?.slides[0]).toBeTruthy()
    await host.api.undo()
    await expect(host.api.getAnimations(0)).resolves.toEqual([])
    const target = (await host.api.getShapeKeys(0))[0]!.sourceId
    const oldPath = 'M 0 0 L .2 .1'
    const newPath = 'M 0 0 C .1 0 .2 .1 .3 .2'
    const timing = { trigger: 'onClick' as const, durationMs: 600, delayMs: 0 }
    await host.api.setAnimations({
      slideIndex: 0,
      items: [
        { sourceId: target, effect: 'motionPath', motionPath: oldPath, ...timing },
        { sourceId: target, effect: 'fade', ...timing, trigger: 'afterPrev' },
      ],
    })
    const edit = {
      slideIndex: 0,
      index: 0,
      objectId: target,
      motionPath: newPath,
      expectedPath: oldPath,
    }
    const reshape = (id: string, args: Record<string, unknown>) =>
      host.adapter.execute({
        commandId: id,
        baseRevision: 4,
        operation: 'pptx.animation.set_motion_path',
        arguments: args,
      })
    await expect(reshape('reshape', edit)).resolves.toMatchObject({
      ok: true,
      output: { changed: true },
    })
    for (const args of [
      { ...edit, index: 1 },
      { ...edit, objectId: 'missing' },
      edit,
      { ...edit, expectedPath: newPath, motionPath: 'M 0 0 C .1 .1' },
    ]) {
      await expect(reshape('invalid-' + JSON.stringify(args), args)).resolves.toMatchObject({
        ok: false,
        error: 'invalid_arguments',
      })
    }
    await expect(reshape('unchanged', { ...edit, expectedPath: newPath })).resolves.toMatchObject({
      ok: true,
      output: { changed: false },
    })
    await host.api.undo()
    await expect(host.api.getAnimations(0)).resolves.toMatchObject([
      { motionPath: oldPath },
      { effect: 'fade', trigger: 'afterPrev' },
    ])
  })

  it('sets hyperlinks, header/footer, and adds a slide with a retained layout', async () => {
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'shape',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 1_000,
        heightEmu: 1_000,
      },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    const linked = await host.adapter.execute({
      commandId: 'link',
      baseRevision: 2,
      operation: 'pptx.hyperlink.set',
      arguments: { slideIndex: 0, objectId, target: { kind: 'url', url: 'https://example.com', tooltip: 'Budget & forecast' } },
    })
    expect(linked).toMatchObject({ ok: true, output: { objectId: expect.any(String) } })
    await expect(
      host.api.getLink(0, (linked as unknown as { output: { objectId: string } }).output.objectId),
    ).resolves.toEqual({ kind: 'url', url: 'https://example.com', tooltip: 'Budget & forecast' })
    await expect(
      host.adapter.execute({
        commandId: 'footer',
        baseRevision: 3,
        operation: 'pptx.slide.apply_header_footer',
        arguments: { footer: 'Confidential', slideNumber: true, date: null, automaticDate: false },
      }),
    ).resolves.toMatchObject({ ok: true, output: { changed: 1 } })
    const layouts = await host.api.getLayouts()
    const layoutPath = layouts?.layouts[0]?.path
    expect(layoutPath).toBeTruthy()
    await expect(
      host.adapter.execute({
        commandId: 'layout-slide',
        baseRevision: 4,
        operation: 'pptx.slide.add_with_layout',
        arguments: { afterSlideIndex: 0, layoutPath },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: 2 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    expect((opened as OpenResult | null)?.slides).toHaveLength(2)
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    expect(host.adapter.snapshot(8)).toMatchObject({ dirty: true })
  })

  it('applies a PPTX table preset style through the registry and UI primitive', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'table',
      baseRevision: 1,
      operation: 'pptx.table.add',
      arguments: {
        slideIndex: 0,
        rows: 2,
        columns: 2,
        xEmu: 100,
        yEmu: 100,
        widthEmu: 4_000,
        heightEmu: 2_000,
      },
    })
    const tableId = (added as unknown as { output: { tableId: string } }).output.tableId
    await expect(
      host.adapter.execute({
        commandId: 'style',
        baseRevision: 2,
        operation: 'pptx.table.set_style',
        arguments: { slideIndex: 0, tableId, styleName: 'zebraBlue' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { tableId: expect.any(String) },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: true })
  })

  it('undoes a table preset together with its injected table-style package part', async () => {
    const presentation = await BrowserPresentation.blank()
    const added = await presentation.addTableEmu({
      slideIndex: 0,
      rows: 2,
      columns: 2,
      xEmu: 100,
      yEmu: 100,
      widthEmu: 4_000,
      heightEmu: 2_000,
    })
    expect(added).toBeTruthy()
    const before = await presentation.checkpoint()
    const { openPptx } = await import('@genoffice/pptx-engine')
    expect((await openPptx(before)).archive.has('ppt/tableStyles.xml')).toBe(false)

    await presentation.setTableStyle({
      slideIndex: 0,
      tableId: added!.tableId,
      styleName: 'zebraBlue',
    })
    expect(
      (await openPptx(await presentation.checkpoint())).archive.has('ppt/tableStyles.xml'),
    ).toBe(true)
    await presentation.undo()
    expect(
      (await openPptx(await presentation.checkpoint())).archive.has('ppt/tableStyles.xml'),
    ).toBe(false)
  })

  it('round-trips a native style ID through the mounted table command and its undo history', async () => {
    const host = createBrowserSlidesHost()
    await host.api.newBlank(960)
    const added = await host.adapter.execute({
      commandId: 'table',
      baseRevision: 0,
      operation: 'pptx.table.add',
      arguments: {
        slideIndex: 0,
        rows: 2,
        columns: 2,
        xEmu: 0,
        yEmu: 0,
        widthEmu: 914400,
        heightEmu: 914400,
      },
    })
    if (!added.ok || !added.output) throw new Error('Table creation failed')
    const tableId = added.output.tableId as string
    const styleId = '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}'
    const style = (id: string) =>
      host.adapter.execute({
        commandId: id,
        baseRevision: 1,
        operation: 'pptx.table.set_style',
        arguments: {
          slideIndex: 0,
          tableId,
          styleId: id,
          lastRow: true,
          firstColumn: true,
          lastColumn: true,
          bandedColumns: true,
        },
      })
    await expect(style('invalid')).resolves.toMatchObject({ ok: false, error: 'invalid_arguments' })
    const changed = await style(styleId)
    expect(changed).toMatchObject({ ok: true })
    if (!changed.ok || !changed.recovery) throw new Error('Missing table checkpoint')
    const zip = await JSZip.loadAsync(changed.recovery.data)
    expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toContain(
      `<a:tableStyleId>${styleId}</a:tableStyleId>`,
    )
    const reopened = await BrowserPresentation.open('styled.pptx', changed.recovery.data)
    expect(reopened.render(0, 960).nodes.find((n) => n.type === 'table')?.styleFlags).toMatchObject(
      {
        lastRow: true,
        firstCol: true,
        lastCol: true,
        bandCol: true,
      },
    )
    const readStyle = async () =>
      (await host.api.getRenderSlides())?.[0]?.nodes.find((n) => n.type === 'table')?.styleId
    expect(await readStyle()).toBe(styleId)
    await host.api.undo()
    expect(await readStyle()).not.toBe(styleId)
    await host.api.redo()
    expect(await readStyle()).toBe(styleId)
  })

  it('refuses to grow an imported chart into a worksheet formula without converting it or creating undo history', async () => {
    const { addChart, createBlankPptx, openPptx, savePptx } = await import('@genoffice/pptx-engine')
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind: 'bar',
      categories: ['Q1'],
      series: [{ name: 'Sales', values: [1] }],
      offset: { x: 0, y: 0, cx: 4000000, cy: 3000000 },
    })
    const raw = await JSZip.loadAsync(await savePptx(opened))
    const slide = 'ppt/slides/slide1.xml'
    raw.file(
      slide,
      (await raw.file(slide)!.async('string')).replace(
        'descr="aislides-chart"',
        'descr="original"',
      ),
    )
    const embedding = raw.file(/^ppt\/embeddings\/.+\.xlsx$/)[0]!
    const book = await JSZip.loadAsync(await embedding.async('uint8array'))
    const sheet = 'xl/worksheets/sheet1.xml'
    book.file(
      sheet,
      (await book.file(sheet)!.async('string')).replace(
        '</sheetData>',
        '<row r="3"><c r="A3"><f>3+4</f><v>7</v></c></row></sheetData>',
      ),
    )
    const before = await book.generateAsync({ type: 'uint8array' })
    raw.file(embedding.name, before)
    const presentation = await BrowserPresentation.open(
      'Imported.pptx',
      await raw.generateAsync({ type: 'arraybuffer' }),
    )
    const id = presentation.render(0).nodes.find((node) => node.type === 'chart')!.sourceId!
    await expect(
      presentation.updateChart({
        slideIndex: 0,
        chartId: id,
        categories: ['Q1', 'Q2'],
        series: [{ name: 'Sales', values: [1, 2] }],
        allowImportedSimplification: true,
      }),
    ).rejects.toThrow(/overwrite/)
    expect(presentation.dirty).toBe(false)
    expect(presentation.canUndo).toBe(false)
    expect(presentation.render(0).nodes.find((node) => node.type === 'chart')?.sourceId).toBe(id)
    const result = await JSZip.loadAsync(await presentation.checkpoint())
    expect(await result.file(slide)!.async('string')).toContain('descr="original"')
    expect(
      Buffer.from(await result.file(embedding.name)!.async('uint8array')).equals(
        Buffer.from(before),
      ),
    ).toBe(true)
  })

  it.each([
    ['overlapping series with different values', 'Sheet1!$C$2:$C$4'],
    ['a relative defined name', "('销售, O''Brien'!D2:E2,Sheet1!$B$4)"],
    ['a volatile offset', 'OFFSET(Sheet1!$B$2,RAND(),0,3,1)'],
    ['an external source', "'[Other.xlsx]Sheet1'!$B$2:$B$4"],
    ['a cyclic name', "'销售, O''Brien'!Revenue"],
  ])(
    'preserves the chart, workbook and native history when a data edit hits %s',
    async (_, definition) => {
      const deck = await JSZip.loadAsync(await salesChartWithNamedAreas())
      const sheetBook = await JSZip.loadAsync(await deck.file(salesWorkbook)!.async('uint8array'))
      const workbookPath = 'xl/workbook.xml'
      sheetBook.file(
        workbookPath,
        (await sheetBook.file(workbookPath)!.async('string')).replace(
          salesAreas,
          () => definition!,
        ),
      )
      const original = await sheetBook.generateAsync({ type: 'nodebuffer' })
      deck.file(salesWorkbook, original)
      const xml = await deck.file(salesChart)!.async('string')
      const presentation = await BrowserPresentation.open(
        'sales.pptx',
        await deck.generateAsync({ type: 'arraybuffer' }),
      )
      const id = presentation.render(0).nodes.find((node) => node.type === 'chart')!.sourceId
      await expect(
        presentation.updateChart({
          slideIndex: 0,
          chartId: id,
          allowImportedSimplification: false,
          series: [
            { name: 'North', values: [11, 22, 33] },
            { name: 'South', values: [4, 5, 6] },
          ],
        }),
      ).rejects.toThrow(/chart data range|relative defined name/)
      expect(presentation.dirty).toBe(false)
      expect(presentation.canUndo).toBe(false)
      const saved = await JSZip.loadAsync(await presentation.checkpoint())
      expect(await saved.file(salesChart)!.async('string')).toBe(xml)
      expect((await saved.file(salesWorkbook)!.async('nodebuffer')).equals(original)).toBe(true)
    },
  )

  it('rejects a same-sized chart range that moves after a source cell changes without creating an undo entry', async () => {
    const formula = "OFFSET('销售, O''Brien'!$E$1,'销售, O''Brien'!$F$5,0,3,1)"
    const bytes = await salesChartWithTableSources(formula)
    const original = await JSZip.loadAsync(bytes)
    const presentation = await BrowserPresentation.open('sales.pptx', new Uint8Array(bytes).buffer)
    const chart = presentation.render(0).nodes.find(node => node.type === 'chart')!
    await expect(presentation.updateChart({
      slideIndex: 0, chartId: chart.sourceId, allowImportedSimplification: false,
      series: [{ name: 'North', values: [11, 22, 33] }, { name: 'South', values: [5, 5, 6] }],
    })).rejects.toThrow(/move or resize/)
    expect(presentation.dirty).toBe(false)
    expect(presentation.canUndo).toBe(false)
    const saved = await JSZip.loadAsync(await presentation.checkpoint())
    for (const part of [salesChart, salesWorkbook]) {
      expect(await saved.file(part)!.async('nodebuffer')).toEqual(await original.file(part)!.async('nodebuffer'))
    }
  })

  it('adds, updates, and reads back a PPTX chart through registry primitives', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'chart-add',
      baseRevision: 1,
      operation: 'pptx.chart.add',
      arguments: {
        slideIndex: 0,
        kind: 'bar',
        title: 'Sales',
        categories: ['A', 'B'],
        series: [{ name: 'FY26', values: [10, 20] }],
        xEmu: 100,
        yEmu: 100,
        widthEmu: 5_000,
        heightEmu: 3_000,
      },
    })
    expect(added).toMatchObject({ ok: true, output: { chartId: expect.any(String) } })
    const chartId = (added as unknown as { output: { chartId: string } }).output.chartId
    const updated = await host.adapter.execute({
      commandId: 'chart-update',
      baseRevision: 2,
      operation: 'pptx.chart.update',
      arguments: {
        slideIndex: 0,
        chartId,
        title: 'Updated sales',
        series: [{ name: 'FY26', values: [40, 50] }],
        colors: ['#4472C4'],
        legendPosition: 'bottom',
        dataLabels: true,
        allowImportedSimplification: false,
      },
    })
    expect(updated).toMatchObject({
      ok: true,
      output: { chartId: expect.any(String) },
      recovery: { fileName: 'Untitled.pptx' },
    })
    const newChartId = (updated as unknown as { output: { chartId: string } }).output.chartId
    await expect(host.api.getChartData(0, newChartId)).resolves.toMatchObject({
      title: 'Updated sales',
      categories: ['A', 'B'],
      series: [{ name: 'FY26', values: [40, 50] }],
    })
    async function readEmbeddedSheet() {
      const recovery = await host.adapter.recoverySnapshot!(true)
      const deck = await JSZip.loadAsync(recovery!.data)
      const workbook = deck.file(/^ppt\/embeddings\/.*\.xlsx$/)
      expect(workbook).toHaveLength(1)
      const embedded = await JSZip.loadAsync(await workbook[0]!.async('uint8array'))
      return embedded.file('xl/worksheets/sheet1.xml')!.async('string')
    }
    expect(await readEmbeddedSheet()).toContain('<c r="B2"><v>40</v></c>')
    await host.api.undo()
    expect(await readEmbeddedSheet()).toContain('<c r="B2"><v>10</v></c>')
    await host.api.redo()
    expect(await readEmbeddedSheet()).toContain('<c r="B2"><v>40</v></c>')
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: true })
  })

  it('adds SmartArt as one editable shape group through the registry', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'smartart-add',
      baseRevision: 1,
      operation: 'pptx.smartart.add',
      arguments: {
        slideIndex: 0,
        layout: 'process',
        items: ['Plan', 'Build', 'Ship'],
        xEmu: 100,
        yEmu: 100,
        widthEmu: 5_000,
        heightEmu: 3_000,
      },
    })
    expect(added).toMatchObject({
      ok: true,
      output: { objectId: expect.any(String) },
      recovery: { fileName: 'Untitled.pptx' },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.objectContaining({ sourceId: objectId, type: 'group' })] },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
  })

  it('adds image bytes through the registry and keeps the mutation undoable', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'image-add',
      baseRevision: 1,
      operation: 'pptx.image.add_bytes',
      arguments: {
        slideIndex: 0,
        data: 'iVBORw0KGgo=',
        extension: 'png',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 3_000,
        heightEmu: 2_000,
        name: 'Icon',
      },
    })
    expect(added).toMatchObject({
      ok: true,
      output: { objectId: expect.any(String) },
      recovery: { fileName: 'Untitled.pptx' },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.objectContaining({ sourceId: objectId, type: 'picture' })] },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
  })

  it('routes the retained image picker through the same image-bytes mutation', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })

    let change: (() => void) | null = null
    const input = {
      type: '',
      accept: '',
      hidden: false,
      files: [
        {
          name: 'picked.png',
          arrayBuffer: async () => new Uint8Array([137, 80, 78, 71]).buffer,
        },
      ],
      addEventListener: (_type: string, listener: () => void) => {
        change = listener
      },
      remove: vi.fn(),
      click: () => change?.(),
    }
    vi.stubGlobal('document', {
      createElement: vi.fn(() => input),
      body: { append: vi.fn() },
    })

    try {
      const added = await host.api.insertImage(0, 1200)
      expect(added).toMatchObject({
        slide: { nodes: [expect.objectContaining({ type: 'picture' })] },
        sourceId: expect.any(String),
      })
      expect(input.accept).toBe('.png,.jpg,.jpeg,.gif,.bmp,.webp,.tif,.tiff')
      await host.api.undo()
      await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('replaces picture bytes through the registry and preserves the object frame', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'image-add',
      baseRevision: 1,
      operation: 'pptx.image.add_bytes',
      arguments: {
        slideIndex: 0,
        data: 'iVBORw0KGgo=',
        extension: 'png',
        xEmu: 100,
        yEmu: 200,
        widthEmu: 3_000,
        heightEmu: 2_000,
      },
    })
    const pictureId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(
      host.adapter.execute({
        commandId: 'image-replace',
        baseRevision: 2,
        operation: 'pptx.image.replace_bytes',
        arguments: {
          slideIndex: 0,
          pictureId,
          data: 'R0lGODlhAQABAAAAACw=',
          extension: 'gif',
          preserveCrop: false,
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      {
        nodes: [
          expect.objectContaining({
            sourceId: pictureId,
            type: 'picture',
            box: expect.objectContaining({ x: expect.any(Number), y: expect.any(Number) }),
          }),
        ],
      },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.objectContaining({ type: 'picture' })] },
    ])
  })

  it('adds and reads embedded media through the registry-backed browser host', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'media-add',
      baseRevision: 1,
      operation: 'pptx.media.add_bytes',
      arguments: {
        slideIndex: 0,
        kind: 'video',
        data: 'AAAAAA==',
        extension: 'mp4',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 5_000,
        heightEmu: 3_000,
        name: 'Clip',
      },
    })
    expect(added).toMatchObject({
      ok: true,
      output: { objectId: expect.any(String) },
      recovery: { fileName: 'Untitled.pptx' },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getMediaData(0, objectId)).resolves.toEqual({
      kind: 'video',
      dataUrl: 'data:video/mp4;base64,AAAAAA==',
    })
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
  })

  it('adds a 3D model poster through the registry and keeps it undoable', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'model-add',
      baseRevision: 1,
      operation: 'pptx.model3d.add_bytes',
      arguments: {
        slideIndex: 0,
        data: 'Z2xiAA==',
        extension: 'glb',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 5_000,
        heightEmu: 3_000,
        name: 'Model',
      },
    })
    expect(added).toMatchObject({ ok: true, output: { objectId: expect.any(String) } })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.objectContaining({ sourceId: objectId, type: 'picture' })] },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
  })

  it('applies and undoes a built-in theme through the registry', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    await expect(
      host.adapter.execute({
        commandId: 'theme',
        baseRevision: 1,
        operation: 'pptx.theme.apply',
        arguments: { preset: 'midnight' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changedSlides: 1 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { background: { kind: 'solid', color: expect.stringMatching(/^#[0-9A-F]{6}$/i) } },
    ])
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('adds an ink stroke through the registry and exposes it to the renderer', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'ink',
      baseRevision: 1,
      operation: 'pptx.ink.add',
      arguments: {
        slideIndex: 0,
        data: 'iVBORw0KGgo=',
        payload: '{"points":[[0,0],[1,1]]}',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 3_000,
        heightEmu: 2_000,
      },
    })
    expect(added).toMatchObject({ ok: true, output: { objectId: expect.any(String) } })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      {
        nodes: [
          expect.objectContaining({
            sourceId: objectId,
            type: 'picture',
            name: expect.stringMatching(/^aislides-ink /),
          }),
        ],
      },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([{ nodes: [] }])
  })

  it('duplicates objects through an explicit registry offset and undoes atomically', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const original = await host.adapter.execute({
      commandId: 'add',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 3_000,
        heightEmu: 2_000,
      },
    })
    const objectId = (original as unknown as { output: { objectId: string } }).output.objectId
    await expect(
      host.adapter.execute({
        commandId: 'duplicate',
        baseRevision: 2,
        operation: 'pptx.object.duplicate',
        arguments: {
          slideIndex: 0,
          objectIds: [objectId],
          deltaXEmu: 500,
          deltaYEmu: 500,
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { objectIds: [expect.any(String)] },
    })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.any(Object), expect.any(Object)] },
    ])
    await host.api.undo()
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.any(Object)] },
    ])
  })

  it('copies objects across slides explicitly and backs UI copy/paste with the same primitive', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const original = await host.adapter.execute({
      commandId: 'add',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 100,
        yEmu: 100,
        widthEmu: 3_000,
        heightEmu: 2_000,
      },
    })
    const objectId = (original as unknown as { output: { objectId: string } }).output.objectId
    await host.adapter.execute({
      commandId: 'slide',
      baseRevision: 2,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    })
    await expect(
      host.adapter.execute({
        commandId: 'copy-to',
        baseRevision: 3,
        operation: 'pptx.object.copy_to',
        arguments: {
          sourceSlideIndex: 0,
          objectIds: [objectId],
          destinationSlideIndex: 1,
          deltaXEmu: 500,
          deltaYEmu: 500,
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { objectIds: [expect.any(String)] } })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      { nodes: [expect.any(Object)] },
      { nodes: [expect.any(Object)] },
    ])
    expect(
      await host.api.copyElements({
        slideIndex: 1,
        sourceIds: [(await host.api.getRenderSlides())![1]!.nodes[0]!.sourceId],
      }),
    ).toBe(1)
    await expect(
      host.api.pasteElements({ slideIndex: 1, fitWidthPx: 1200 }),
    ).resolves.toMatchObject({ sourceIds: [expect.any(String)] })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      expect.any(Object),
      { nodes: [expect.any(Object), expect.any(Object)] },
    ])
  })

  it('copies a slide explicitly and backs UI slide copy/paste with the same primitive', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    await expect(
      host.adapter.execute({
        commandId: 'copy-slide',
        baseRevision: 1,
        operation: 'pptx.slide.copy_to',
        arguments: { sourceSlideIndex: 0, afterSlideIndex: 0, mode: 'theme' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: 2 },
    })
    expect(await host.api.copySlide(0)).toBe(true)
    await expect(host.api.clipboardExternal()).resolves.toEqual({ kind: 'slide' })
    await expect(
      host.api.pasteSlide({ afterIndex: 1, fitWidthPx: 1200, mode: 'source' }),
    ).resolves.toMatchObject({ index: 2, slides: [{}, {}, {}] })
    await expect(host.api.repasteSlide({ mode: 'theme', fitWidthPx: 1200 })).resolves.toMatchObject(
      { index: 2, slides: [{}, {}, {}] },
    )
  })

  it('classifies external browser clipboard text without mutating the deck', async () => {
    vi.stubGlobal('navigator', { clipboard: { readText: vi.fn(async () => 'Plain text') } })
    const host = createBrowserSlidesHost()
    await expect(host.api.clipboardExternal()).resolves.toEqual({
      kind: 'text',
      text: 'Plain text',
    })
    vi.unstubAllGlobals()
  })

  it('deletes and restores a master object through the registry and native history', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: {
        blobId: 'fixture',
        name: 'fixture.pptx',
        size: bytes.byteLength,
        data: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
      },
    })
    const masters = await host.api.masterEnter(1200)
    const target = masters!.items.find((item) => item.slide.nodes.length > 0)!
    const before = target.slide.nodes.length
    const objectId = target.slide.nodes[0]!.sourceId
    await expect(
      host.adapter.execute({
        commandId: 'master-delete',
        baseRevision: 1,
        operation: 'pptx.master.object.delete',
        arguments: { partPath: target.partPath, objectId },
      }),
    ).resolves.toMatchObject({ ok: true, output: { deleted: true } })
    expect((await host.api.masterOpen(target.partPath))?.nodes).toHaveLength(before - 1)
    await host.api.undo()
    expect((await host.api.masterOpen(target.partPath))?.nodes).toHaveLength(before)
  })

  it('creates a blank presentation through the registry-owned document route', async () => {
    const host = createBrowserSlidesHost()

    await expect(
      host.adapter.execute({
        commandId: 'create-blank-pptx',
        baseRevision: 0,
        operation: 'pptx.document.create_blank',
        arguments: {},
      }),
    ).resolves.toEqual({
      ok: true,
      output: { opened: true, fileName: 'Untitled.pptx', slideCount: 1 },
    })
    expect(host.adapter.snapshot(1)).toMatchObject({
      fileName: null,
      dirty: false,
      selection: { activeSlide: 0, slideCount: 1 },
    })
  })

  it('loads staged PPTX bytes through the format registry and mounted presentation', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()

    await expect(
      host.adapter.execute({
        commandId: 'load-pptx',
        baseRevision: 0,
        operation: 'pptx.document.load_staged',
        arguments: {
          blobId: 'pptx-blob',
          name: 'deck.pptx',
          size: data.byteLength,
          data,
        },
      }),
    ).resolves.toEqual({
      ok: true,
      output: { opened: true, fileName: 'deck.pptx' },
    })
    expect(host.adapter.snapshot(1)).toMatchObject({
      revision: 1,
      fileName: 'deck.pptx',
      dirty: false,
      selection: { presentation: 'deck.pptx' },
    })
  })

  it('selects a rendered object through pptx.selection.set without dirtying the deck', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const objectId = (opened as OpenResult | null)?.slides[0]?.nodes[0]?.sourceId
    expect(objectId).toBeTruthy()
    await expect(
      host.adapter.execute({
        commandId: 'select-shape',
        baseRevision: 1,
        operation: 'pptx.selection.set',
        arguments: { slideIndex: 0, objectIds: [objectId] },
      }),
    ).resolves.toEqual({
      ok: true,
      output: { selected: 1, slideIndex: 0 },
    })
    expect(host.adapter.snapshot(2)).toMatchObject({
      dirty: false,
      selection: { activeSlide: 0, selectedObjects: [{ id: objectId }] },
    })
  })

  it('replaces selected PPTX text through the registry and restores it through native undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const textNode = (opened as OpenResult | null)?.slides[0]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    )
    expect(textNode).toBeTruthy()
    await host.adapter.execute({
      commandId: 'select-text',
      baseRevision: 1,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [textNode?.sourceId] },
    })
    const before = (
      host.adapter.snapshot(2).selection as { selectedObjects: Array<{ text?: string }> }
    ).selectedObjects[0]?.text

    const execution = await host.adapter.execute({
      commandId: 'replace-text',
      baseRevision: 2,
      operation: 'pptx.text.replace_selection',
      arguments: { text: 'Registry replacement' },
    })
    expect(execution).toMatchObject({ ok: true, output: { changed: 1 } })
    expect(execution).toHaveProperty('recovery')
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: true,
      selection: { selectedObjects: [{ text: 'Registry replacement' }] },
    })

    const restoredSlides = await host.api.undo()
    const restoredTextNode = restoredSlides?.[0]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    )
    await host.adapter.execute({
      commandId: 'select-restored-text',
      baseRevision: 4,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [restoredTextNode?.sourceId] },
    })
    expect(host.adapter.snapshot(4)).toMatchObject({
      dirty: false,
      selection: { selectedObjects: [{ text: before }] },
    })
  })

  it('moves selected PPTX objects through the registry and restores geometry through undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const objectId = (opened as OpenResult | null)?.slides[0]?.nodes[0]?.sourceId
    await host.adapter.execute({
      commandId: 'select-object',
      baseRevision: 1,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [objectId] },
    })
    const before = (
      host.adapter.snapshot(2).selection as {
        selectedObjects: Array<{ box: { x: number; y: number } }>
      }
    ).selectedObjects[0]!.box

    const execution = await host.adapter.execute({
      commandId: 'move-object',
      baseRevision: 2,
      operation: 'pptx.object.move_selection',
      arguments: { deltaXEmu: 91_440, deltaYEmu: -45_720 },
    })
    expect(execution).toMatchObject({ ok: true, output: { moved: 1 } })
    expect(execution).toHaveProperty('recovery')
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: true,
      selection: {
        selectedObjects: [{ box: { x: before.x + 91_440, y: before.y - 45_720 } }],
      },
    })

    const restoredSlides = await host.api.undo()
    const restoredId = restoredSlides?.[0]?.nodes[0]?.sourceId
    await host.adapter.execute({
      commandId: 'select-restored-object',
      baseRevision: 4,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [restoredId] },
    })
    expect(host.adapter.snapshot(5)).toMatchObject({
      dirty: false,
      selection: { selectedObjects: [{ box: before }] },
    })
  })

  it('adds a blank slide through the same browser presentation history route', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const beforeCount = (host.adapter.snapshot(1).selection as { slideCount: number }).slideCount

    const execution = await host.adapter.execute({
      commandId: 'add-blank-slide',
      baseRevision: 1,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    })
    expect(execution).toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: beforeCount + 1 },
    })
    expect(execution).toHaveProperty('recovery')
    expect(host.adapter.snapshot(2)).toMatchObject({
      dirty: true,
      selection: { activeSlide: 1, slideCount: beforeCount + 1 },
    })

    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: false,
      selection: { activeSlide: 0, slideCount: beforeCount },
    })
  })

  it('duplicates a slide through the registry with one native undo step', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const beforeCount = (host.adapter.snapshot(1).selection as { slideCount: number }).slideCount

    await expect(
      host.adapter.execute({
        commandId: 'duplicate-slide',
        baseRevision: 1,
        operation: 'pptx.slide.duplicate',
        arguments: { slideIndex: 0, clearText: false },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: beforeCount + 1 },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: false,
      selection: { activeSlide: 0, slideCount: beforeCount },
    })
  })

  it('deletes and moves slides through registry-owned native history routes', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const beforeCount = (host.adapter.snapshot(1).selection as { slideCount: number }).slideCount

    await expect(
      host.adapter.execute({
        commandId: 'delete-slide',
        baseRevision: 1,
        operation: 'pptx.slide.delete',
        arguments: { slideIndex: 1 },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: beforeCount - 1 },
    })
    await host.api.undo()

    await expect(
      host.adapter.execute({
        commandId: 'move-slide',
        baseRevision: 3,
        operation: 'pptx.slide.move',
        arguments: { fromIndex: 0, toIndex: 1 },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { slideIndex: 1, slideCount: beforeCount },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(5)).toMatchObject({
      dirty: false,
      selection: { activeSlide: 0, slideCount: beforeCount },
    })
  })

  it('shares a replayable undo and redo stack between UI and registry operations', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const beforeCount = (host.adapter.snapshot(1).selection as { slideCount: number }).slideCount
    await host.adapter.execute({
      commandId: 'add-slide',
      baseRevision: 1,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    })

    await expect(
      host.adapter.execute({
        commandId: 'undo-slide',
        baseRevision: 2,
        operation: 'pptx.history.undo',
        arguments: {},
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { undone: true, slideIndex: 0, slideCount: beforeCount },
    })
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })

    await expect(
      host.adapter.execute({
        commandId: 'redo-slide',
        baseRevision: 3,
        operation: 'pptx.history.redo',
        arguments: {},
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { redone: true, slideIndex: 1, slideCount: beforeCount + 1 },
      recovery: { fileName: 'deck.pptx' },
    })
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: true })
  })

  it('deletes an explicit PPTX object through the registry and restores it through undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const objectId = (opened as OpenResult | null)?.slides[0]?.nodes[0]?.sourceId

    await expect(
      host.adapter.execute({
        commandId: 'delete-object',
        baseRevision: 1,
        operation: 'pptx.object.delete',
        arguments: { slideIndex: 0, objectId },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { deleted: true, slideIndex: 0, objectId },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('sets explicit EMU object geometry through the registry and restores it through undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const objectId = (opened as OpenResult | null)?.slides[0]?.nodes[0]?.sourceId
    await host.adapter.execute({
      commandId: 'select-object',
      baseRevision: 1,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [objectId] },
    })
    const before = (
      host.adapter.snapshot(2).selection as {
        selectedObjects: Array<{
          box: { x: number; y: number; cx: number; cy: number }
        }>
      }
    ).selectedObjects[0]!.box

    await expect(
      host.adapter.execute({
        commandId: 'transform-object',
        baseRevision: 2,
        operation: 'pptx.object.set_transform',
        arguments: {
          slideIndex: 0,
          objectId,
          xEmu: before.x + 91_440,
          yEmu: before.y + 45_720,
          widthEmu: before.cx,
          heightEmu: before.cy,
          rotationDegrees: 12,
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { transformed: true, slideIndex: 0, objectId },
      recovery: { fileName: 'deck.pptx' },
    })
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: true,
      selection: {
        selectedObjects: [
          { box: { x: before.x + 91_440, y: before.y + 45_720, cx: before.cx, cy: before.cy } },
        ],
      },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: false })
  })

  it('adds and recovery-reopens an explicit PPTX shape through the registry', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const beforeCount = (opened as unknown as OpenResult).slides[0]!.nodes.length

    const execution = await host.adapter.execute({
      commandId: 'add-shape',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 914_400,
        yEmu: 457_200,
        widthEmu: 1_828_800,
        heightEmu: 914_400,
        fillColor: '#C43E1C',
      },
    })
    expect(execution).toMatchObject({
      ok: true,
      output: { added: true, slideIndex: 0 },
      recovery: { fileName: 'deck.pptx' },
    })
    const recovery = (execution as { recovery: { data: ArrayBuffer } }).recovery
    const reopened = await BrowserPresentation.open('deck.pptx', recovery.data)
    expect(reopened.render(0, 960).nodes).toHaveLength(beforeCount + 1)
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('sets an explicit object flip state through the registry and native undo', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'create-blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'add-arrow',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rightArrow',
        xEmu: 914_400,
        yEmu: 457_200,
        widthEmu: 1_828_800,
        heightEmu: 914_400,
      },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId

    await expect(
      host.adapter.execute({
        commandId: 'flip-arrow',
        baseRevision: 2,
        operation: 'pptx.object.set_flip',
        arguments: { slideIndex: 0, objectIds: [objectId], horizontal: true },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: true })
  })

  it('sets PPTX object fill and stroke through the registry and shared renderer state', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'create-blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'add-shape',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 914_400,
        yEmu: 457_200,
        widthEmu: 1_828_800,
        heightEmu: 914_400,
      },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId

    await expect(
      host.adapter.execute({
        commandId: 'fill-shape',
        baseRevision: 2,
        operation: 'pptx.object.set_fill',
        arguments: {
          slideIndex: 0,
          objectId,
          fill: { kind: 'solid', color: '#336699' },
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'stroke-shape',
        baseRevision: 3,
        operation: 'pptx.object.set_stroke',
        arguments: {
          slideIndex: 0,
          objectId,
          stroke: { color: '#112233', widthPt: 2, dash: 'dash' },
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { updated: true },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await host.api.undo()
    await host.api.undo()
    expect(host.adapter.snapshot(6)).toMatchObject({ dirty: true })
  })

  it('shares the explicit image-fill primitive between MCP and the retained picker', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'create-blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'add-shape',
      baseRevision: 1,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'rect',
        xEmu: 914_400,
        yEmu: 457_200,
        widthEmu: 1_828_800,
        heightEmu: 914_400,
      },
    })
    const objectId = (added as unknown as { output: { objectId: string } }).output.objectId

    await expect(
      host.adapter.execute({
        commandId: 'image-fill',
        baseRevision: 2,
        operation: 'pptx.object.set_image_fill',
        arguments: {
          slideIndex: 0,
          objectId,
          data: 'iVBORw0KGgo=',
          extension: 'png',
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(host.api.getRenderSlides()).resolves.toMatchObject([
      {
        nodes: [expect.objectContaining({ fill: expect.objectContaining({ kind: 'image' }) })],
      },
    ])
    await host.api.undo()

    const restoredId = (await host.api.getRenderSlides())?.[0]?.nodes[0]?.sourceId
    expect(restoredId).toBeTruthy()
    let change: (() => void) | null = null
    const input = {
      type: '',
      accept: '',
      hidden: false,
      files: [
        {
          name: 'fill.png',
          arrayBuffer: async () => new Uint8Array([137, 80, 78, 71]).buffer,
        },
      ],
      addEventListener: (_type: string, listener: () => void) => {
        change = listener
      },
      remove: vi.fn(),
      click: () => change?.(),
    }
    vi.stubGlobal('document', {
      createElement: vi.fn(() => input),
      body: { append: vi.fn() },
    })
    try {
      await expect(
        host.api.editImageFill({ slideIndex: 0, sourceId: restoredId!, mode: 'stretch' }),
      ).resolves.toMatchObject({
        nodes: [expect.objectContaining({ fill: expect.objectContaining({ kind: 'image' }) })],
      })
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('formats explicit PPTX text objects through the registry and native undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const textNode = (opened as OpenResult | null)?.slides[0]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    ) as ShapeRenderNode | undefined
    expect(textNode).toBeTruthy()

    await expect(
      host.adapter.execute({
        commandId: 'format-text',
        baseRevision: 1,
        operation: 'pptx.text.set_font',
        arguments: { slideIndex: 0, objectIds: [textNode?.sourceId], bold: true },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'deck.pptx' },
    })
    const formatted = (opened as OpenResult | null)?.slides[0]?.nodes.find(
      (node) => node.sourceId === textNode?.sourceId,
    ) as ShapeRenderNode | undefined
    expect(
      formatted?.text?.lines.flatMap((line) => line.runs).filter((run) => !run.isBullet),
    ).toEqual(expect.arrayContaining([expect.objectContaining({ bold: true })]))
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('formats explicit PPTX paragraphs through the registry and native undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const textNode = (opened as OpenResult | null)?.slides[0]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    )

    await expect(
      host.adapter.execute({
        commandId: 'format-paragraph',
        baseRevision: 1,
        operation: 'pptx.paragraph.set_format',
        arguments: { slideIndex: 0, objectIds: [textNode?.sourceId], align: 'center' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('finds and replaces PPTX text through the registry and native undo', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })

    await expect(
      host.adapter.execute({
        commandId: 'replace-title',
        baseRevision: 1,
        operation: 'pptx.text.replace_all',
        arguments: { find: 'Q3 Business Review', replace: 'Q4 Business Review' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('keeps native math when a typed paragraph edit changes neighboring text and is undone', async () => {
    const { addElement, createBlankPptx, openPptx, savePptx } = await import('@genoffice/pptx-engine')
    const deck = await openPptx(await createBlankPptx())
    const slide = deck.deck.slides[0]!
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 100, y: 100, cx: 2000000, cy: 700000 },
      paragraphs: [{ runs: [{ text: 'First' }, { text: 'Last' }] }],
    })
    const zip = await JSZip.loadAsync(await savePptx(deck))
    const formula = '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
      '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
      '<m:r><m:t>α</m:t></m:r></m:oMath></a14:m>'
    const xml = await zip.file(slide.path)!.async('string')
    zip.file(slide.path, xml.replace('</a:r>', () => '</a:r>' + formula))
    const data = await zip.generateAsync({ type: 'arraybuffer' })
    const host = createBrowserSlidesHost()
    let objectId: string | undefined
    host.api.onOpened((result) => { objectId = result.slides[0]?.nodes[0]?.sourceId })
    await host.adapter.execute({
      commandId: 'load', baseRevision: 0, operation: 'pptx.document.load_staged',
      arguments: { blobId: 'math', name: 'formula.pptx', size: data.byteLength, data },
    })
    const result = await host.adapter.execute({
      commandId: 'edit', baseRevision: 1, operation: 'pptx.text.set_paragraphs',
      arguments: { slideIndex: 0, objectId, paragraphs: [{ srcPara: 0, runs: [
        { srcRun: 0, text: 'Updated' }, { srcRun: 1, text: 'α' }, { srcRun: 2, text: 'Last' },
      ] }] },
    })
    expect(result).toMatchObject({ ok: true })
    const saved = await JSZip.loadAsync((result as { recovery: { data: ArrayBuffer } }).recovery.data)
    const savedXml = await saved.file(slide.path)!.async('string')
    expect(savedXml).toContain(formula)
    expect(savedXml).toContain('Updated')
    await expect(host.api.undo()).resolves.toBeTruthy()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('sets rich PPTX paragraphs through the registry and retained text mapper', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load-pptx',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'pptx-blob', name: 'deck.pptx', size: data.byteLength, data },
    })
    const textNode = (opened as OpenResult | null)?.slides[0]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    )

    await expect(
      host.adapter.execute({
        commandId: 'set-rich-text',
        baseRevision: 1,
        operation: 'pptx.text.set_paragraphs',
        arguments: {
          slideIndex: 0,
          objectId: textNode?.sourceId,
          paragraphs: [
            {
              runs: [
                { text: 'Registry ', bold: true },
                { text: 'rich text', italic: true },
              ],
              align: 'center',
            },
          ],
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { updated: true, slideIndex: 0, objectId: textNode?.sourceId },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.adapter.execute({
      commandId: 'select-rich-text',
      baseRevision: 2,
      operation: 'pptx.selection.set',
      arguments: { slideIndex: 0, objectIds: [textNode?.sourceId] },
    })
    expect(host.adapter.snapshot(3)).toMatchObject({
      dirty: true,
      selection: { selectedObjects: [{ text: 'Registry rich text' }] },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(4)).toMatchObject({ dirty: false })
  })

  it('sets a PPTX slide background through the registry, persists it, and undoes natively', async () => {
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'create-blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })

    const execution = await host.adapter.execute({
      commandId: 'set-background',
      baseRevision: 1,
      operation: 'pptx.slide.set_background',
      arguments: { scope: 'slide', slideIndex: 0, color: '#336699' },
    })
    expect(execution).toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    expect((opened as OpenResult | null)?.slides[0]?.background).toMatchObject({
      kind: 'solid',
      color: '#336699',
    })

    const recovery = (execution as { recovery: { fileName: string; data: ArrayBuffer } }).recovery
    const reopened = await BrowserPresentation.open(recovery.fileName, recovery.data)
    expect(reopened.render(0).background).toMatchObject({ kind: 'solid', color: '#336699' })

    await host.api.undo()
    expect(host.adapter.snapshot(3)).toMatchObject({ dirty: false })
  })

  it('groups, ungroups, reorders, and batch-transforms PPTX objects through registry primitives', async () => {
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const add = async (commandId: string, xEmu: number) => {
      const result = await host.adapter.execute({
        commandId,
        baseRevision: 1,
        operation: 'pptx.object.add',
        arguments: {
          slideIndex: 0,
          kind: 'rect',
          xEmu,
          yEmu: 100,
          widthEmu: 1_000,
          heightEmu: 1_000,
        },
      })
      return (result as unknown as { output: { objectId: string } }).output.objectId
    }
    const first = await add('add-first', 100)
    const second = await add('add-second', 2_000)

    await expect(
      host.adapter.execute({
        commandId: 'batch-transform',
        baseRevision: 3,
        operation: 'pptx.object.set_transforms',
        arguments: {
          slideIndex: 0,
          objects: [
            {
              objectId: first,
              xEmu: 500,
              yEmu: 600,
              widthEmu: 1_000,
              heightEmu: 1_000,
              rotationDegrees: 0,
            },
            {
              objectId: second,
              xEmu: 2_500,
              yEmu: 600,
              widthEmu: 1_000,
              heightEmu: 1_000,
              rotationDegrees: 0,
            },
          ],
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { changed: 2 } })
    await expect(
      host.adapter.execute({
        commandId: 'reorder',
        baseRevision: 4,
        operation: 'pptx.object.reorder',
        arguments: { slideIndex: 0, objectId: first, position: 'front' },
      }),
    ).resolves.toMatchObject({ ok: true, output: { reordered: true } })
    const grouped = await host.adapter.execute({
      commandId: 'group',
      baseRevision: 5,
      operation: 'pptx.object.group',
      arguments: { slideIndex: 0, objectIds: [first, second] },
    })
    expect(grouped).toMatchObject({ ok: true, output: { grouped: true } })
    const groupId = (grouped as unknown as { output: { groupId: string } }).output.groupId
    expect((opened as OpenResult | null)?.slides[0]?.nodes).toEqual([
      expect.objectContaining({ type: 'group', sourceId: groupId }),
    ])
    await expect(
      host.adapter.execute({
        commandId: 'ungroup',
        baseRevision: 6,
        operation: 'pptx.object.ungroup',
        arguments: { slideIndex: 0, groupId },
      }),
    ).resolves.toMatchObject({ ok: true, output: { ungrouped: 2 } })
    expect((opened as OpenResult | null)?.slides[0]?.nodes).toHaveLength(2)
    await host.api.undo()
    expect(host.adapter.snapshot(8)).toMatchObject({ dirty: true })
  })

  it('edits group-child rich text and font through explicit parent addressing', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const addText = async (commandId: string, xEmu: number, text: string) => {
      const result = await host.adapter.execute({
        commandId,
        baseRevision: 1,
        operation: 'pptx.object.add',
        arguments: {
          slideIndex: 0,
          kind: 'rect',
          xEmu,
          yEmu: 100,
          widthEmu: 2_000,
          heightEmu: 1_000,
          text,
        },
      })
      return (result as unknown as { output: { objectId: string } }).output.objectId
    }
    const first = await addText('first', 100, 'First')
    const second = await addText('second', 2_500, 'Second')
    const grouped = await host.adapter.execute({
      commandId: 'group',
      baseRevision: 3,
      operation: 'pptx.object.group',
      arguments: { slideIndex: 0, objectIds: [first, second] },
    })
    const groupId = (grouped as unknown as { output: { groupId: string } }).output.groupId
    const childId = (
      (await host.api.getRenderSlides())?.[0]?.nodes.find(
        (node) => node.sourceId === groupId && node.type === 'group',
      ) as { children?: Array<{ sourceId: string }> } | undefined
    )?.children?.[0]?.sourceId
    expect(childId).toBeTruthy()

    await expect(
      host.adapter.execute({
        commandId: 'font-child',
        baseRevision: 4,
        operation: 'pptx.text.set_font',
        arguments: { slideIndex: 0, groupId, objectIds: [childId!], bold: true },
      }),
    ).resolves.toMatchObject({ ok: true, output: { changed: 1 } })
    await expect(
      host.adapter.execute({
        commandId: 'text-child',
        baseRevision: 5,
        operation: 'pptx.text.set_paragraphs',
        arguments: {
          slideIndex: 0,
          groupId,
          objectId: childId!,
          paragraphs: [{ runs: [{ text: 'Nested text', bold: true }] }],
        },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { updated: true },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await expect(
      host.adapter.execute({
        commandId: 'transform-child',
        baseRevision: 6,
        operation: 'pptx.object.set_transform',
        arguments: {
          slideIndex: 0,
          groupId,
          objectId: childId!,
          xEmu: 250,
          yEmu: 150,
          widthEmu: 1_800,
          heightEmu: 900,
          rotationDegrees: 10,
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { transformed: true } })
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    expect(host.adapter.snapshot(8)).toMatchObject({ dirty: true })
  })

  it('sets PPTX connector endpoints and attachment final states through the registry', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const add = async (commandId: string, kind: string, xEmu: number) => {
      const result = await host.adapter.execute({
        commandId,
        baseRevision: 1,
        operation: 'pptx.object.add',
        arguments: { slideIndex: 0, kind, xEmu, yEmu: 100, widthEmu: 1_000, heightEmu: 1_000 },
      })
      return (result as unknown as { output: { objectId: string } }).output.objectId
    }
    const target = await add('target', 'rect', 100)
    const connector = await add('connector', 'line', 2_000)
    const execution = await host.adapter.execute({
      commandId: 'set-endpoints',
      baseRevision: 3,
      operation: 'pptx.connector.set_endpoints',
      arguments: {
        slideIndex: 0,
        connectorId: connector,
        start: { xEmu: 1_000, yEmu: 2_000, attachment: { objectId: target, connectionPoint: 3 } },
        end: { xEmu: 4_000, yEmu: 5_000, attachment: null },
      },
    })
    expect(execution).toMatchObject({
      ok: true,
      output: { updated: true },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(5)).toMatchObject({ dirty: true })
  })

  it('sets PPTX picture crop/opacity and text vertical anchor through the registry', async () => {
    const bytes = await readFile(
      new URL(
        '../../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
        import.meta.url,
      ),
    )
    const data = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    const host = createBrowserSlidesHost()
    let opened: OpenResult | null = null
    host.api.onOpened((result) => {
      opened = result
    })
    await host.adapter.execute({
      commandId: 'load',
      baseRevision: 0,
      operation: 'pptx.document.load_staged',
      arguments: { blobId: 'fixture', name: 'deck.pptx', size: data.byteLength, data },
    })
    const slides = (opened as OpenResult | null)?.slides ?? []
    const pictureSlide = slides.findIndex((slide) =>
      slide.nodes.some((node) => node.type === 'picture'),
    )
    const pictureId = slides[pictureSlide]?.nodes.find((node) => node.type === 'picture')?.sourceId
    const textSlide = slides.findIndex((slide) =>
      slide.nodes.some((node) => node.type === 'text' || node.type === 'shape'),
    )
    const textId = slides[textSlide]?.nodes.find(
      (node) => node.type === 'text' || node.type === 'shape',
    )?.sourceId
    expect(pictureId).toBeTruthy()
    expect(textId).toBeTruthy()

    await expect(
      host.adapter.execute({
        commandId: 'crop',
        baseRevision: 1,
        operation: 'pptx.picture.set_crop',
        arguments: {
          slideIndex: pictureSlide,
          pictureId,
          crop: { left: 0.05, top: 0.05, right: 0.05, bottom: 0.05 },
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'opacity',
        baseRevision: 2,
        operation: 'pptx.picture.set_opacity',
        arguments: { slideIndex: pictureSlide, pictureId, opacity: 0.5 },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'anchor',
        baseRevision: 3,
        operation: 'pptx.text.set_vertical_anchor',
        arguments: { slideIndex: textSlide, objectId: textId, anchor: 'middle' },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { updated: true },
      recovery: { fileName: 'deck.pptx' },
    })
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    expect(host.adapter.snapshot(7)).toMatchObject({ dirty: false })
  })

  it('creates and edits a PPTX table through bounded registry operations', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    const added = await host.adapter.execute({
      commandId: 'add-table',
      baseRevision: 1,
      operation: 'pptx.table.add',
      arguments: {
        slideIndex: 0,
        rows: 2,
        columns: 2,
        xEmu: 100,
        yEmu: 200,
        widthEmu: 4_000,
        heightEmu: 2_000,
      },
    })
    expect(added).toMatchObject({ ok: true, output: { tableId: expect.any(String) } })
    let tableId = (added as unknown as { output: { tableId: string } }).output.tableId
    await expect(
      host.adapter.execute({
        commandId: 'cell-content',
        baseRevision: 2,
        operation: 'pptx.table.set_cell_content',
        arguments: {
          slideIndex: 0,
          tableId,
          row: 0,
          column: 0,
          paragraphs: [{ runs: [{ text: 'Registry table', bold: true }] }],
        },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'cell-anchor',
        baseRevision: 3,
        operation: 'pptx.table.set_cell_anchor',
        arguments: { slideIndex: 0, tableId, row: 0, column: 0, anchor: 'middle' },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'column-width',
        baseRevision: 4,
        operation: 'pptx.table.set_column_width',
        arguments: { slideIndex: 0, tableId, column: 0, widthEmu: 2_500 },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'row-height',
        baseRevision: 5,
        operation: 'pptx.table.set_row_height',
        arguments: { slideIndex: 0, tableId, row: 0, heightEmu: 1_500 },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    const merged = await host.adapter.execute({
      commandId: 'merge',
      baseRevision: 6,
      operation: 'pptx.table.merge_cells',
      arguments: { slideIndex: 0, tableId, action: 'merge-right', row: 0, column: 0 },
    })
    expect(merged).toMatchObject({ ok: true, output: { tableId: expect.any(String) } })
    tableId = (merged as unknown as { output: { tableId: string } }).output.tableId
    const structured = await host.adapter.execute({
      commandId: 'insert-row',
      baseRevision: 7,
      operation: 'pptx.table.edit_structure',
      arguments: { slideIndex: 0, tableId, action: 'insert-row', index: 1, before: false },
    })
    expect(structured).toMatchObject({ ok: false, error: 'invalid_arguments' })
    await host.adapter.execute({
      commandId: 'split',
      baseRevision: 8,
      operation: 'pptx.table.merge_cells',
      arguments: { slideIndex: 0, tableId, action: 'split', row: 0, column: 0 },
    })
    await host.api.undo()
    expect(host.adapter.snapshot(10)).toMatchObject({ dirty: true })
  })

  it('sets PPTX slide size, layout, transition, visibility, and advance timing through the registry', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    await expect(
      host.adapter.execute({
        commandId: 'size',
        baseRevision: 1,
        operation: 'pptx.slide.set_size',
        arguments: { widthEmu: 9_144_000, heightEmu: 6_858_000 },
      }),
    ).resolves.toMatchObject({ ok: true, output: { changed: 1 } })
    await expect(
      host.adapter.execute({
        commandId: 'layout',
        baseRevision: 2,
        operation: 'pptx.slide.set_layout',
        arguments: { slideIndex: 0, layoutPath: null },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'transition',
        baseRevision: 3,
        operation: 'pptx.slide.set_transition',
        arguments: { scope: 'slide', slideIndex: 0, transition: 'fade' },
      }),
    ).resolves.toMatchObject({ ok: true, output: { changed: 1 } })
    await expect(
      host.adapter.execute({
        commandId: 'hidden',
        baseRevision: 4,
        operation: 'pptx.slide.set_hidden',
        arguments: { slideIndex: 0, hidden: true },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    await expect(
      host.adapter.execute({
        commandId: 'timing',
        baseRevision: 5,
        operation: 'pptx.slide.set_advance_times',
        arguments: { slides: [{ slideIndex: 0, milliseconds: 1_500 }] },
      }),
    ).resolves.toMatchObject({
      ok: true,
      output: { changed: 1 },
      recovery: { fileName: 'Untitled.pptx' },
    })
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    await host.api.undo()
    expect(host.adapter.snapshot(11)).toMatchObject({ dirty: false })
  })

  it('edits PPTX notes, comments, and sections through the registry and native history', async () => {
    const host = createBrowserSlidesHost()
    await host.adapter.execute({
      commandId: 'blank',
      baseRevision: 0,
      operation: 'pptx.document.create_blank',
      arguments: {},
    })
    await host.adapter.execute({
      commandId: 'second-slide',
      baseRevision: 1,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    })
    await expect(
      host.adapter.execute({
        commandId: 'notes',
        baseRevision: 2,
        operation: 'pptx.notes.set',
        arguments: { slideIndex: 0, text: 'Speaker note' },
      }),
    ).resolves.toMatchObject({ ok: true, output: { updated: true } })
    const comment = await host.adapter.execute({
      commandId: 'comment',
      baseRevision: 3,
      operation: 'pptx.comment.add',
      arguments: { slideIndex: 0, author: 'Codex', text: 'Review this' },
    })
    expect(comment).toMatchObject({
      ok: true,
      output: { authorId: expect.any(Number), index: expect.any(Number) },
    })
    const ref = (comment as unknown as { output: { authorId: number; index: number } }).output
    await expect(
      host.adapter.execute({
        commandId: 'delete-comment',
        baseRevision: 4,
        operation: 'pptx.comment.delete',
        arguments: { slideIndex: 0, authorId: ref.authorId, index: ref.index },
      }),
    ).resolves.toMatchObject({ ok: true, output: { deleted: true } })
    const firstSection = await host.adapter.execute({
      commandId: 'section-a',
      baseRevision: 5,
      operation: 'pptx.section.add',
      arguments: { beforeSlideIndex: 0, name: 'Intro' },
    })
    expect(firstSection).toMatchObject({ ok: true, output: { sectionCount: expect.any(Number) } })
    const sections = await host.api.getSections()
    const sectionId = sections[0]?.id
    expect(sectionId).toBeTruthy()
    await expect(
      host.adapter.execute({
        commandId: 'rename-section',
        baseRevision: 6,
        operation: 'pptx.section.rename',
        arguments: { sectionId, name: 'Opening' },
      }),
    ).resolves.toMatchObject({ ok: true })
    await expect(
      host.adapter.execute({
        commandId: 'section-b',
        baseRevision: 7,
        operation: 'pptx.section.add',
        arguments: { beforeSlideIndex: 1, name: 'Body' },
      }),
    ).resolves.toMatchObject({ ok: true })
    await expect(
      host.adapter.execute({
        commandId: 'move-section',
        baseRevision: 8,
        operation: 'pptx.section.move',
        arguments: { sectionId, direction: 'down' },
      }),
    ).resolves.toMatchObject({ ok: true })
    await expect(
      host.adapter.execute({
        commandId: 'remove-section',
        baseRevision: 9,
        operation: 'pptx.section.remove',
        arguments: { sectionId },
      }),
    ).resolves.toMatchObject({ ok: true, recovery: { fileName: 'Untitled.pptx' } })
    await host.api.undo()
    expect(host.adapter.snapshot(11)).toMatchObject({ dirty: true })
  })
})
