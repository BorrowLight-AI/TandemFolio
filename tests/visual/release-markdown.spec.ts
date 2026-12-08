import { readFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { expect, test } from '@playwright/test'

test('Markdown downloads its A4 pages at 192 DPI from the toolbar and MCP', async ({
  page,
}, testInfo) => {
  await page.goto('/?format=markdown&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const frame = page.frameLocator('#editor-frame')
  let sequence = 0
  const execute = async (operation: string, args: Record<string, unknown> = {}, ok = true) => {
    const commandId = 'md-pages-' + ++sequence
    await page.evaluate(
      ({ commandId, operation, args }) => {
        const host = window.__codexVisualHost
        host.enqueueCommand({
          commandId,
          operation,
          baseRevision: host.acknowledgements.at(-1)?.revision ?? 0,
          arguments: args,
        })
      },
      { commandId, operation, args },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id),
          commandId,
        ),
      )
      .toMatchObject({ ok })
  }
  const [red, blue] = await page.evaluate(() =>
    ['red', 'blue'].map((color) => {
      const c = document.createElement('canvas')
      c.width = 100
      c.height = 40
      const ctx = c.getContext('2d')!
      ctx.fillStyle = color
      ctx.fillRect(0, 0, c.width, c.height)
      return c.toDataURL('image/png')
    }),
  )
  const markdown = [
    '# Pages',
    `![First](${red})`,
    '![Missing](missing.png)',
    '| A | B |\n| --- | --- |\n| **One** | Two |',
    '$$\n\\frac{a}{b}\n$$',
    'A long line with *text* that crosses page boundaries. '.repeat(280),
    `![Last](${blue})`,
  ].join('\n\n')
  await execute('markdown.document.set_source', { text: markdown })
  await expect(frame.locator('.katex .frac-line')).toHaveCSS('border-bottom-style', 'solid')
  for (const [index, action] of [
    () => frame.getByRole('button', { name: '导出分页 PNG' }).click({ timeout: 3000 }),
    () => execute('markdown.document.export_png'),
  ].entries()) {
    const [download] = await Promise.all([page.waitForEvent('download'), action()])
    expect(download.suggestedFilename()).toMatch(/-pages\.zip$/)
    const content = await readFile((await download.path())!)
    const zip = await JSZip.loadAsync(content)
    const names = Object.keys(zip.files)
    expect(names.length).toBeGreaterThan(2)
    const colors = []
    for (const [i, name] of names.entries()) {
      expect(name).toBe('page-' + String(i + 1).padStart(2, '0') + '.png')
      const png = await zip.file(name)!.async('nodebuffer')
      expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([1587, 2245])
      const density = png.indexOf('pHYs')
      expect([
        png.readUInt32BE(density + 4),
        png.readUInt32BE(density + 8),
        png[density + 12],
      ]).toEqual([7559, 7559, 1])
      colors.push(
        await page.evaluate(async (data) => {
          const image = new Image()
          image.src = 'data:image/png;base64,' + data
          await image.decode()
          const canvas = document.createElement('canvas')
          canvas.width = 397
          canvas.height = 561
          const ctx = canvas.getContext('2d')!
          ctx.drawImage(image, 0, 0, canvas.width, canvas.height)
          const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data
          let red = 0,
            blue = 0,
            ink = 0,
            marginInk = 0
          for (let j = 0; j < pixels.length; j += 4) {
            const [r, g, b] = [pixels[j], pixels[j + 1], pixels[j + 2]]
            if (r > 200 && g < 50 && b < 50) red++
            if (b > 200 && r < 50 && g < 50) blue++
            const x = (j / 4) % canvas.width,
              y = Math.floor(j / 4 / canvas.width)
            if (r < 190 && g < 190 && b < 190) {
              ink++
              if (x < 28 || x > 368 || y < 28 || y > 531) marginInk++
            }
          }
          return { red, blue, ink, marginInk }
        }, png.toString('base64')),
      )
    }
    expect(colors[0].red).toBeGreaterThan(150)
    expect(colors.at(-1)!.blue).toBeGreaterThan(150)
    for (const [i, color] of colors.entries()) {
      expect(color.marginInk).toBe(0)
      if (i) expect(color.red).toBe(0)
      if (i < colors.length - 1) {
        expect(color.blue).toBe(0)
        expect(color.ink).toBeGreaterThan(50)
      }
    }
    if (index === 0)
      await testInfo.attach('markdown-pages.zip', { body: content, contentType: 'application/zip' })
  }
  await frame.locator('body').evaluate((body) => {
    const prototype = body.ownerDocument.defaultView!.HTMLCanvasElement.prototype
    const encode = prototype.toBlob
    let pages = 0
    prototype.toBlob = function (callback, type, quality) {
      if (++pages === 2) {
        prototype.toBlob = encode
        callback(null)
      } else encode.call(this, callback, type, quality)
    }
  })
  const partialDownloads: string[] = []
  page.on('download', (download) => partialDownloads.push(download.suggestedFilename()))
  await execute('markdown.document.export_png', {}, false)
  await expect(frame.getByRole('alert')).toHaveText('分页 PNG 导出失败')
  expect(partialDownloads).toEqual([])
  await execute('markdown.history.undo')
  await expect(frame.locator('.ProseMirror')).not.toContainText('Pages')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('Markdown exposes file, save, and fullscreen as accessible icon-only controls', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  const controls = [
    editor.getByRole('button', { name: '打开 Markdown', exact: true }),
    editor.getByRole('button', { name: /^保存/ }),
    editor.getByRole('button', { name: '全屏', exact: true }),
  ]

  for (const control of controls) {
    await expect(control).toBeVisible()
    await expect(control.locator('svg')).toHaveCount(1)
    await expect(control).toHaveText('')
  }
})

test('Markdown renders native math and applies session-scoped zoom through typed commands', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-math-insert',
      baseRevision: 0,
      operation: 'markdown.math.insert',
      arguments: { position: 1, display: 'block', latex: 'E=mc^2' },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-math-insert' && entry.ok === true,
    ),
  )

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.tiptap-mathematics-render')).toHaveCount(1)
  await expect(editor.locator('.tiptap-mathematics-render')).toContainText('E')

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-zoom',
      baseRevision: 1,
      operation: 'markdown.view.set_zoom',
      arguments: { percent: 150 },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-zoom' && entry.ok === true,
    ),
  )

  await expect(editor.locator('.doc-page')).toHaveCSS('zoom', '1.5')
  await expect(editor.locator('.zoom-value')).toHaveText('150%')
})

test('a generated Markdown file saves through the session-bound local persistence protocol', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-save-content',
      baseRevision: 0,
      operation: 'markdown.text.insert',
      arguments: { text: '# Quarterly Review' },
    })
  })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.acknowledgements.length))
    .toBe(1)

  const downloadPromise = page.waitForEvent('download', { timeout: 5_000 })
  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-save',
      baseRevision: 1,
      operation: 'markdown.document.save',
      arguments: {},
    })
  })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.acknowledgements.length))
    .toBe(2)
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.acknowledgements.at(-1)))
    .toMatchObject({ commandId: 'markdown-save', ok: true })
  const download = await downloadPromise

  expect(download.suggestedFilename()).toMatch(/\.md$/)
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.downloads.at(-1)))
    .toMatchObject({
      fileName: download.suggestedFilename(),
      mimeType: 'text/markdown;charset=utf-8',
      size: expect.any(Number),
    })
  expect(await page.evaluate(() => window.__codexVisualHost.events)).toEqual(
    expect.arrayContaining([
      'tool:office_editor_begin_document_save',
      'tool:office_editor_commit_document_save',
    ]),
  )
})

test('the packaged host holds one bounded poll and wakes it without a 500 ms interval', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => {
    const state = window.__codexVisualHost
    return state?.initialized && state.firstPollAt != null
  })

  const idlePollDelta = await page.evaluate(async () => {
    const before = window.__codexVisualHost.polls
    await new Promise((resolve) => setTimeout(resolve, 150))
    return window.__codexVisualHost.polls - before
  })
  expect(idlePollDelta).toBeLessThanOrEqual(1)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-wakeup',
      baseRevision: 0,
      operation: 'markdown.text.insert',
      arguments: { text: 'wake immediately' },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-wakeup' && entry.ok === true,
    ),
  )

  const timing = await page.evaluate(
    () => window.__codexVisualHost.commandTimings['markdown-wakeup'],
  )
  expect(timing.pollWaitMs).toBeLessThan(100)
})

test('an offscreen Markdown editor releases its document DOM and resumes the same session', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-lifecycle-content',
      baseRevision: 0,
      operation: 'markdown.text.insert',
      arguments: { text: 'Retained while offscreen' },
    })
  })
  await expect(editor.locator('.doc-editor')).toContainText('Retained while offscreen')

  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: true }),
    )
  })
  await expect(editor.locator('.editor-workspace-suspended')).toHaveCount(1)
  await expect(editor.locator('.doc-editor')).toHaveCount(0)

  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: false }),
    )
  })
  await expect(editor.locator('.doc-editor')).toContainText('Retained while offscreen')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('Markdown stores each dirty document version only once', async ({ page }) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-recovery-v1',
      baseRevision: 0,
      operation: 'markdown.text.insert',
      arguments: { text: 'first version' },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(1)

  await page.waitForTimeout(2_300)
  expect(await page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(1)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-recovery-v2',
      baseRevision: 1,
      operation: 'markdown.text.insert',
      arguments: { text: ' second version' },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(2)
})

test('Markdown exposes reproducible cold-start, staged-open, interaction, ack, and heap metrics', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => {
    const state = window.__codexVisualHost
    return state?.initialized && state.firstPollAt != null
  })

  await page.evaluate(() => {
    const bytes = new TextEncoder().encode('# Release baseline\n\nSmall deterministic fixture.')
    let binary = ''
    for (const byte of bytes) binary += String.fromCharCode(byte)
    window.__codexVisualHost.enqueueCommand(
      {
        commandId: 'markdown-open-small',
        baseRevision: 0,
        operation: 'markdown.document.load_staged',
        arguments: { blobId: 'markdown-small', name: 'small.md', size: bytes.byteLength },
      },
      { blobId: 'markdown-small', base64: btoa(binary) },
    )
  })

  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-open-small' && entry.ok === true,
    ),
  )
  await expect(page.frameLocator('#editor-frame').locator('.doc-editor')).toContainText(
    'Small deterministic fixture.',
  )

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'markdown-insert',
      baseRevision: 1,
      operation: 'markdown.text.insert',
      arguments: { text: ' measured interaction' },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-insert' && entry.ok === true,
    ),
  )

  const metrics = await page.evaluate(() => {
    const state = window.__codexVisualHost
    return {
      coldStartMs: state.firstPollAt! - state.startedAt,
      open: state.commandTimings['markdown-open-small'],
      interaction: state.commandTimings['markdown-insert'],
      usedJsHeapBytes: performance.memory?.usedJSHeapSize,
    }
  })

  expect(metrics.coldStartMs).toBeGreaterThan(0)
  expect(metrics.usedJsHeapBytes).toBeGreaterThan(0)
  for (const timing of [metrics.open, metrics.interaction]) {
    expect(timing.totalMs).toBeGreaterThanOrEqual(0)
    expect(timing.pollWaitMs).toBeGreaterThanOrEqual(0)
    expect(timing.hydrateMs).toBeGreaterThanOrEqual(0)
    expect(timing.executeMs).toBeGreaterThanOrEqual(0)
    expect(timing.ackTransportMs).toBeGreaterThanOrEqual(0)
    expect(
      timing.pollWaitMs + timing.hydrateMs + timing.executeMs + timing.ackTransportMs,
    ).toBeCloseTo(timing.totalMs, 4)
  }
})

test('Markdown staged load acknowledges four phases after the committed document is visible', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => {
    const state = window.__codexVisualHost
    return state?.initialized && state.firstPollAt != null
  })

  await page.evaluate(() => {
    const bytes = new TextEncoder().encode('# Traced load\n\nCommitted content.')
    let binary = ''
    for (const byte of bytes) binary += String.fromCharCode(byte)
    window.__codexVisualHost.enqueueCommand(
      {
        commandId: 'markdown-traced-load',
        baseRevision: 0,
        operation: 'markdown.document.load_staged',
        arguments: {
          blobId: 'markdown-traced-load-blob',
          name: 'traced.md',
          size: bytes.byteLength,
        },
      },
      { blobId: 'markdown-traced-load-blob', base64: btoa(binary) },
    )
  })

  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'markdown-traced-load' && entry.ok === true,
    ),
  )

  const acknowledgement = await page.evaluate(() => ({
    payload: window.__codexVisualHost.acknowledgements.find(
      (entry) => entry.commandId === 'markdown-traced-load',
    ),
    snapshot: window.__codexVisualHost.acknowledgementSnapshots['markdown-traced-load'],
  }))
  await expect(page.frameLocator('#editor-frame').locator('.status-stats')).toContainText('4 个字')
  const timing = acknowledgement.payload?.timing as
    | {
        executeMs?: number
        trace?: {
          operation?: string
          phases?: Record<string, number>
        }
      }
    | undefined

  expect(timing?.trace).toEqual({
    operation: 'markdown.document.load_staged',
    phases: {
      decodeMs: expect.any(Number),
      parseMs: expect.any(Number),
      tiptapStateInstallMs: expect.any(Number),
      reactCommitMs: expect.any(Number),
    },
  })
  const phases = timing!.trace!.phases!
  for (const value of Object.values(phases)) expect(value).toBeGreaterThanOrEqual(0)
  expect(Object.values(phases).reduce((sum, value) => sum + value, 0)).toBeLessThanOrEqual(
    timing!.executeMs!,
  )
  expect(acknowledgement.snapshot).toEqual({
    editorText: 'Traced loadCommitted content.',
    fileName: 'traced.md',
    ready: true,
  })
})

test('Markdown opens the canonical large fixture within five seconds', async ({ page }) => {
  await page.goto('/?format=markdown&width=720&height=900')
  await page.waitForFunction(() => {
    const state = window.__codexVisualHost
    return state?.initialized && state.firstPollAt != null
  })

  await page.evaluate(() => {
    const sections = Array.from(
      { length: 12_000 },
      (_, index) =>
        `## Section ${index + 1}\n\nDeterministic release fixture paragraph ${index + 1}.`,
    )
    const bytes = new TextEncoder().encode(
      `# TandemFolio large fixture\n\n${sections.join('\n\n')}`,
    )
    let binary = ''
    for (let offset = 0; offset < bytes.length; offset += 32_768) {
      binary += String.fromCharCode(...bytes.subarray(offset, offset + 32_768))
    }
    window.__codexVisualHost.enqueueCommand(
      {
        commandId: 'markdown-large-five-second-gate',
        baseRevision: 0,
        operation: 'markdown.document.load_staged',
        arguments: {
          blobId: 'markdown-large-five-second-blob',
          name: 'large.md',
          size: bytes.byteLength,
        },
      },
      { blobId: 'markdown-large-five-second-blob', base64: btoa(binary) },
    )
  })

  await page.waitForFunction(
    () =>
      window.__codexVisualHost.acknowledgements.some(
        (entry) => entry.commandId === 'markdown-large-five-second-gate' && entry.ok === true,
      ),
    undefined,
    { timeout: 30_000 },
  )

  const result = await page.evaluate(() => ({
    snapshot: window.__codexVisualHost.acknowledgementSnapshots['markdown-large-five-second-gate'],
    timing: window.__codexVisualHost.commandTimings['markdown-large-five-second-gate'],
  }))
  expect(result.snapshot.fileName).toBe('large.md')
  expect(result.snapshot.ready).toBe(true)
  expect(result.snapshot.editorText).toContain('TandemFolio large fixture')
  expect(result.snapshot.editorText).toContain('Deterministic release fixture paragraph 12000.')
  expect(result.timing.executeMs).toBeLessThanOrEqual(5_000)
})

test('Markdown source and footnotes share screen, Undo, and exact saved bytes', async ({
  page,
}) => {
  await page.goto('/?format=markdown&width=1332&height=900')
  const frame = page.frameLocator('#editor-frame')
  const source = frame.getByRole('textbox', { name: '源码' })
  await expect(frame.locator('.ProseMirror')).toBeVisible()
  let revision = 0
  let sequence = 0
  async function execute(operation: string, args: Record<string, unknown> = {}) {
    const commandId = 'markdown-roundtrip-' + ++sequence
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === id),
        commandId,
      )
    await expect.poll(result).toMatchObject({ ok: true })
    const ack = (await result())!
    revision = Number(ack.revision)
    return ack.output
  }
  const raw = '\uFEFF# Notes\r\n\r\n*Original* and ==marked==\r\n'
  await execute('markdown.document.set_source', { text: raw })
  await expect(frame.locator('.ProseMirror mark')).toHaveText('marked')
  await frame.getByRole('button', { name: '源码', exact: true }).click()
  await expect(source).toHaveValue(raw.slice(1).replaceAll('\r\n', '\n'))
  expect(await execute('markdown.document.get_source', { limit: 5 })).toMatchObject({
    text: raw.slice(0, 5),
    nextOffset: 5,
    totalLength: raw.length,
  })
  await source.fill('# Changed\n\n## Inner')
  expect(await execute('markdown.document.get_source')).toMatchObject({
    text: expect.stringContaining('## Inner'),
  })
  expect(await execute('markdown.outline.list', { offset: 1 })).toMatchObject({
    items: [{ level: 2, text: 'Inner', pos: expect.any(Number) }],
    total: 2,
    nextOffset: null,
  })
  await source.press('Control+z')
  expect(await execute('markdown.document.get_source')).toMatchObject({ text: raw })
  expect(await execute('markdown.outline.list')).toMatchObject({
    items: [{ level: 1, text: 'Notes', pos: 0 }],
  })
  await execute('markdown.footnote.insert')
  await expect(source).toHaveValue(/\[\^1\]:/)
  await source.press('Control+z')
  await expect(source).toHaveValue(raw.slice(1).replaceAll('\r\n', '\n'))
  const download = page.waitForEvent('download')
  await execute('markdown.document.save')
  const bytes = await readFile((await (await download).path())!)
  expect(bytes.equals(Buffer.from(raw))).toBe(true)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('Markdown exports native Word notes from the toolbar and MCP with one editor history', async ({
  page,
}, testInfo) => {
  await page.goto('/?format=markdown&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const frame = page.frameLocator('#editor-frame')
  const figure = await page.evaluate(() => {
    const canvas = document.createElement('canvas')
    canvas.width = 40
    canvas.height = 16
    const context = canvas.getContext('2d')!
    context.fillStyle = '#148a73'
    context.fillRect(0, 0, canvas.width, canvas.height)
    return canvas.toDataURL('image/png')
  })
  const markdown = [
    'First[^note] and again[^note].',
    '',
    '[^note]: [**Evidence**](https://example.org/source).',
    '',
    '    7. Verify number',
    '',
    '    | Report |',
    '    | --- |',
    '    | [Budget](https://example.org/budget) |',
    '',
    '    > Reviewed by Alice',
    '',
    '    ```ts',
    '    const price = 42',
    '    ```',
    '',
    `    ![Illustration](${figure})`,
    '',
    '    Units $x_{1}$',
    '',
    '    $$',
    '    \\frac{a}{b}',
    '    $$',
  ].join('\n')
  async function execute(
    operation: string,
    baseRevision: number,
    args: Record<string, unknown> = {},
  ) {
    const commandId = 'native-footnote-' + baseRevision
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      operation,
      baseRevision,
      arguments: args,
    })
    await expect
      .poll(() =>
        page.evaluate(
          (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
          commandId,
        ),
      )
      .toMatchObject({ ok: true })
  }
  await execute('markdown.document.set_source', 0, { text: markdown })
  await expect(frame.locator('.ProseMirror')).toContainText('Evidence')
  for (const action of [
    () => frame.getByRole('button', { name: '导出 DOCX' }).click(),
    () => execute('markdown.document.export_docx', 1),
  ]) {
    const [download] = await Promise.all([page.waitForEvent('download'), action()])
    const bytes = await readFile((await download.path())!)
    const zip = await JSZip.loadAsync(bytes)
    const document = await zip.file('word/document.xml')!.async('string')
    const notes = await zip.file('word/footnotes.xml')!.async('string')
    expect(document).toContain('<w:footnoteReference w:id="1"/>')
    expect(document).toContain('NOTEREF _RefTFNote1')
    expect(notes).toContain('Evidence')
    expect(notes).toContain('<w:b/>')
    const noteLink = notes.match(/<w:hyperlink r:id="([^"]+)"/)?.[1]
    expect(noteLink).toBeTruthy()
    const relationships = await zip.file('word/_rels/footnotes.xml.rels')!.async('string')
    expect(relationships).toContain(`Id="${noteLink}"`)
    expect(relationships).toContain('Target="https://example.org/source" TargetMode="External"')
    expect(relationships).toContain('Target="https://example.org/budget"')
    expect(notes).toContain('<w:tbl>')
    expect(notes).toContain('<w:numPr>')
    expect(notes).toContain('Verify number')
    expect(notes).toContain('<w:drawing>')
    expect(notes).toContain('<m:sSub>')
    expect(notes).toContain('<m:f>')
    expect(document).not.toContain('Reviewed by Alice')
    await testInfo.attach('markdown-native-note.docx', {
      body: bytes,
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
  }
  await execute('markdown.history.undo', 2)
  await expect(frame.locator('.ProseMirror')).not.toContainText('Evidence')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
