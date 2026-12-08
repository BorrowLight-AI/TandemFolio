import { readFile } from 'node:fs/promises'
import { expect, test, type Locator } from '@playwright/test'
import JSZip from 'jszip'
import type { ShapeRenderNode } from '../../packages/pptx-render/src/render-tree'
import {
  salesChart,
  salesChartWithNamedAreas,
  salesReference,
  salesWorkbook,
} from '../../packages/pptx-engine/tests/fixtures/chart-reference-data'
import {
  salesChartWithTableSources,
  salesTableXml,
  tablePart,
  tableSheet,
} from '../../packages/pptx-engine/tests/fixtures/chart-table-data'

const BLUE =
  'iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAFUlEQVR4nGNgyF1FGhrVMKph+GoAAKoGFxBobgn7AAAAAElFTkSuQmCC'

async function bluePixels(canvas: Locator): Promise<number> {
  return canvas.evaluate((element) => {
    const target = element as HTMLCanvasElement
    const pixels = target.getContext('2d')!.getImageData(0, 0, target.width, target.height).data
    let count = 0
    for (let i = 0; i < pixels.length; i += 4) {
      if (
        pixels[i] === 0 &&
        pixels[i + 1] === 109 &&
        pixels[i + 2] === 170 &&
        pixels[i + 3] === 255
      )
        count++
    }
    return count
  })
}

test('bold CJK layout advances match the glyphs painted by the browser', async ({ page }) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(
    () => window.__codexVisualHost?.initialized && window.__codexVisualHost.polls > 0,
  )
  await expect(
    page.frameLocator('#editor-frame').locator('.stage-wrap .konvajs-content canvas').first(),
  ).toBeVisible()
  await page.evaluate(() =>
    window.__codexVisualHost.enqueueCommand({
      commandId: 'insert-cjk-title',
      baseRevision: 0,
      operation: 'pptx.object.add',
      arguments: {
        slideIndex: 0,
        kind: 'textbox',
        xEmu: 914400,
        yEmu: 914400,
        widthEmu: 10000000,
        heightEmu: 1828800,
        paragraphs: [
          {
            align: 'center',
            runs: [
              // 30 pt renders at 40 px. Linux system CJK hinting can round a
              // fractional 42⅔ px face to 43 px per glyph; that is unrelated
              // to the regression where layout expanded every bold glyph 4%.
              { text: '物业企业应收账款管理研究', fontFamily: '宋体', fontSize: 30, bold: true },
            ],
          },
        ],
      },
    }),
  )
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'insert-cjk-title',
        ),
      ),
    )
    .toMatchObject({ ok: true })
  const widths = await page
    .frameLocator('#editor-frame')
    .locator('body')
    .evaluate(async () => {
      const slide = (await window.slidesApi.getRenderSlides())![0]!
      const title = slide.nodes.find(
        (node): node is ShapeRenderNode =>
          (node.type === 'shape' || node.type === 'text') &&
          node.text?.lines.flatMap((line) => line.runs.map((run) => run.text)).join('') ===
            '物业企业应收账款管理研究',
      )!
      const runs = title.text!.lines.flatMap((line) => line.runs)
      const context = document.createElement('canvas').getContext('2d')!
      context.font = `bold ${runs[0]!.fontSizePx}px SimSun, "Songti SC", serif`
      return {
        fontSize: runs[0]!.fontSizePx,
        family: runs[0]!.fontFamily,
        advances: runs.map((run) => ({ width: run.widthPx, size: run.fontSizePx, bold: run.bold })),
        layout: runs.reduce((width, run) => width + run.widthPx, 0),
        painted: context.measureText(runs.map((run) => run.text).join('')).width,
      }
    })
  for (const advance of widths.advances) {
    expect(advance.bold).toBe(true)
    expect(advance.width).toBeCloseTo(advance.size, 8)
  }
  // Keep the strict painted-width check without fractional-size OS hinting.
  expect(Math.abs(widths.layout - widths.painted), JSON.stringify(widths)).toBeLessThan(0.5)
})

test('PPTX package pictures paint on the stage and thumbnail after Agent insert and saved-file reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(
    () => window.__codexVisualHost?.initialized && window.__codexVisualHost.polls > 0,
  )
  const editor = page.frameLocator('#editor-frame')
  const stage = editor.locator('.stage-wrap .konvajs-content canvas').first()
  const thumb = editor.locator('.thumb .konvajs-content canvas').first()
  await expect(stage).toBeVisible()

  await page.evaluate(
    (data) =>
      window.__codexVisualHost.enqueueCommand({
        commandId: 'insert-package-picture',
        baseRevision: 0,
        operation: 'pptx.image.add_bytes',
        arguments: {
          slideIndex: 0,
          data,
          extension: 'png',
          xEmu: 914400,
          yEmu: 914400,
          widthEmu: 1828800,
          heightEmu: 914400,
        },
      }),
    BLUE,
  )
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'insert-package-picture' && entry.ok === true,
    ),
  )
  await expect.poll(() => bluePixels(stage)).toBeGreaterThan(1000)
  await expect.poll(() => bluePixels(thumb)).toBeGreaterThan(5)

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() =>
    window.__codexVisualHost.enqueueCommand({
      commandId: 'save-package-picture',
      baseRevision: 1,
      operation: 'pptx.document.save',
      arguments: {},
    }),
  )
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'save-package-picture' && entry.ok === true,
    ),
  )
  const savedPath = await (await downloadPromise).path()
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'package-picture.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect(editor.locator('.status-bar')).toContainText('package-picture.pptx')
  await expect.poll(() => bluePixels(stage)).toBeGreaterThan(1000)
  await expect.poll(() => bluePixels(thumb)).toBeGreaterThan(5)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('PPTX chart Edit Data writes the embedded workbook and opens it with the saved chart', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-wrap .konvajs-content canvas').first()).toBeVisible()
  await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
  let revision = 0
  async function execute(operation: string, args: Record<string, unknown>) {
    const commandId = 'edit-data-' + revision
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
        commandId,
      )
    await expect.poll(result).toBeDefined()
    const ack = await result()
    expect(ack).toMatchObject({ ok: true, revision: ++revision })
    return ack?.output as { chartId?: string } | undefined
  }
  const added = await execute('pptx.chart.add', {
    slideIndex: 0,
    kind: 'bar',
    title: 'Sales',
    categories: ['A', 'B'],
    series: [{ name: 'FY26', values: [10, 20] }],
    xEmu: 100000,
    yEmu: 100000,
    widthEmu: 5500000,
    heightEmu: 3500000,
  })
  await execute('pptx.chart.update', {
    slideIndex: 0,
    chartId: added!.chartId,
    series: [{ name: 'FY26', values: [40, 50] }],
    allowImportedSimplification: false,
  })
  const download = page.waitForEvent('download')
  await execute('pptx.document.save', {})
  const bytes = await readFile((await (await download).path())!)
  const deck = await JSZip.loadAsync(bytes)
  const [chart] = deck.file(/^ppt\/charts\/chart\d+\.xml$/)
  expect(await chart!.async('string')).toMatch(/<c:externalData\b/)
  const [workbook] = deck.file(/^ppt\/embeddings\/.+\.xlsx$/)
  const embedded = await JSZip.loadAsync(await workbook!.async('uint8array'))
  const sheetPath = 'xl/worksheets/sheet1.xml'
  const sheetXml = await embedded.file(sheetPath)!.async('string')
  expect(sheetXml).toContain('<c r="B2"><v>40</v></c>')
  // An Excel user can store calculations outside the visible A1:B3 chart source.
  const formula = '<c r="F6"><f>SUM(B2:B3)</f><v>90</v></c>'
  embedded.file(
    sheetPath,
    sheetXml.replace('</sheetData>', `<row r="6">${formula}</row></sheetData>`),
  )
  const workbookWithFormula = await embedded.generateAsync({ type: 'nodebuffer' })
  deck.file(workbook!.name, workbookWithFormula)
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'edit-data.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await deck.generateAsync({ type: 'nodebuffer' }),
  })
  await expect(editor.locator('.status-bar')).toContainText('edit-data.pptx')
  const chartData = () =>
    editor.locator('body').evaluate(async () => {
      const slide = (await window.slidesApi.getRenderSlides())?.[0]
      const chartNode = slide?.nodes.find((node) => node.type === 'chart')
      if (!chartNode) return null
      return {
        ...(await window.slidesApi.getChartData(0, chartNode.sourceId)),
        chartId: chartNode.sourceId,
      }
    })
  await expect.poll(chartData).toMatchObject({
    categories: ['A', 'B'],
    series: [{ name: 'FY26', values: [40, 50] }],
  })
  await execute('pptx.chart.update', {
    slideIndex: 0,
    chartId: (await chartData())!.chartId,
    title: 'Revised sales title',
    allowImportedSimplification: false,
  })
  const titleDownload = page.waitForEvent('download')
  await execute('pptx.document.save', {})
  const savedDeck = await JSZip.loadAsync(await readFile((await (await titleDownload).path())!))
  expect(await savedDeck.file(chart!.name)!.async('string')).toContain('Revised sales title')
  const savedWorkbook = await savedDeck.file(workbook!.name)!.async('nodebuffer')
  expect(savedWorkbook.equals(workbookWithFormula)).toBe(true)
  const savedSheet = await JSZip.loadAsync(savedWorkbook)
  expect(await savedSheet.file(sheetPath)!.async('string')).toContain(formula)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

const dynamicSalesSource = "OFFSET('销售, O''Brien'!$D$5,0,1,COUNTA(Sales[Quarter]),1)"
for (const source of ['named workbook areas', 'native table and dynamic workbook areas'] as const) {
  test(
    'PPTX Edit Data and typed chart edits share one history across ' + source,
    async ({ page }) => {
      await page.goto('/?format=pptx&width=1332&height=900')
      await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
      const editor = page.frameLocator('#editor-frame')
      const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      async function open(name: string, buffer: Buffer) {
        await editor.getByRole('button', { name: '文件', exact: true }).click()
        await editor.getByRole('button', { name: /打开/ }).click()
        await editor
          .locator('input[type=file][accept=".pptx"]')
          .setInputFiles({ name, buffer, mimeType })
        await expect(editor.locator('.status-bar')).toContainText(name)
      }
      const chart = () =>
        editor.locator('body').evaluate(async () => {
          const slide = (await window.slidesApi.getRenderSlides())![0]!
          const node = slide.nodes.find((n) => n.type === 'chart')!
          return { id: node.sourceId, ...(await window.slidesApi.getChartData(0, node.sourceId)) }
        })
      const values = () => chart().then((data) => data.series?.[0]?.values)
      let revision = 0
      let commands = 0
      async function execute(operation: string, args: Record<string, unknown> = {}) {
        const commandId = 'named-sales-' + ++commands
        await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
          commandId,
          baseRevision: revision,
          operation,
          arguments: args,
        })
        const result = () =>
          page.evaluate(
            (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
            commandId,
          )
        await expect.poll(result).toMatchObject({ ok: true })
        revision = Number((await result())!.revision)
      }
      const tableSource = source === 'native table and dynamic workbook areas'
      await open(
        'sales.pptx',
        Buffer.from(
          tableSource
            ? await salesChartWithTableSources(dynamicSalesSource)
            : await salesChartWithNamedAreas(),
        ),
      )
      async function editData() {
        const bar = await editor.locator('body').evaluate(async () => {
          const slide = (await window.slidesApi.getRenderSlides())![0]!
          const node = slide.nodes.find((n) => n.type === 'chart')!
          const rect = node.bars[0]!
          return {
            x: (node.box.x + rect.x + rect.w / 2) / slide.widthPx,
            y: (node.box.y + rect.y + rect.h / 2) / slide.heightPx,
          }
        })
        const box = (await editor.locator('.stage-rel').boundingBox())!
        await page.mouse.click(box.x + bar.x * box.width, box.y + bar.y * box.height)
        await editor.getByRole('button', { name: '图表设计', exact: true }).click()
        await editor.getByRole('button', { name: '编辑数据', exact: true }).click()
      }
      await editData()
      const dialog = editor.locator('.chart-data-modal')
      await dialog.locator('tbody tr').nth(1).locator('td input').first().fill('21')
      await dialog.getByRole('button', { name: '确定' }).click()
      await expect.poll(values).toEqual([10, 21, 30])
      await execute('pptx.history.undo')
      await expect.poll(values).toEqual([10, 20, 30])
      await execute('pptx.history.redo')
      await expect.poll(values).toEqual([10, 21, 30])
      await execute('pptx.chart.update', {
        slideIndex: 0,
        chartId: (await chart()).id,
        allowImportedSimplification: false,
        series: [
          { name: 'North', values: [11, 21, 33] },
          { name: 'South', values: [0, null, 6] },
        ],
      })
      await editData()
      await expect(dialog.locator('tbody tr').first().locator('td input').nth(1)).toHaveValue('0')
      await expect(dialog.locator('tbody tr').nth(1).locator('td input').nth(1)).toHaveValue('')
      await dialog.locator('thead input').nth(1).fill('South sales')
      await dialog.getByRole('button', { name: '确定' }).click()
      await expect
        .poll(() => chart().then((data) => data.series?.[1]))
        .toEqual({ name: 'South sales', values: [0, null, 6] })
      const download = page.waitForEvent('download')
      await editor.getByRole('button', { name: /^保存/ }).click()
      const bytes = await readFile((await (await download).path())!)
      await test
        .info()
        .attach(tableSource ? 'table-sales.pptx' : 'named-sales.pptx', {
          body: bytes,
          contentType: mimeType,
        })
      const saved = await JSZip.loadAsync(bytes)
      expect(await saved.file(salesChart)!.async('string')).toContain(
        '<c:f>' + salesReference + '</c:f>',
      )
      const book = await JSZip.loadAsync(await saved.file(salesWorkbook)!.async('uint8array'))
      if (tableSource) {
        const worksheet = await book.file(tableSheet)!.async('string')
        expect(worksheet).toContain('<c r="E5"><v>11</v></c><c r="F5"><v>0</v></c>')
        expect(worksheet).toContain('<c r="E6"><v>21</v></c><c r="F6"/><c r="G6"><f>E6+F6</f>')
        expect(worksheet).toContain('<c r="E7"><v>33</v></c>')
        expect(await book.file('xl/workbook.xml')!.async('string')).toContain(dynamicSalesSource)
        expect(await book.file(tablePart)!.async('string')).toBe(salesTableXml)
      } else {
        expect(await book.file('xl/worksheets/sheet1.xml')!.async('string')).toContain(
          '<c r="B4"><v>33</v></c>',
        )
        expect(await book.file('xl/worksheets/sheet2.xml')!.async('string')).toContain(
          '<c r="D2"><v>11</v></c><c r="E2"><v>21</v></c>',
        )
      }
      await open('reopened-sales.pptx', bytes)
      await expect.poll(values).toEqual([11, 21, 33])
      expect((await chart()).series?.[1]?.values).toEqual([0, null, 6])
      expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
    },
  )
}
