import { expect, test, type FrameLocator } from '@playwright/test'
import JSZip from 'jszip'
import { installCachedOlapView } from './olap-slicer-fixture'

function workbookSaveButton(editor: FrameLocator) {
  return editor.getByRole('button', { name: /^保存（(?:⌘|Ctrl\+)S）$/ })
}

function workbookUndoButton(editor: FrameLocator) {
  return editor.getByRole('button', { name: '撤销', exact: true })
}

function workbookRedoButton(editor: FrameLocator) {
  return editor.getByRole('button', { name: '重做', exact: true })
}

test('XLSX workbook commands remain addressable on non-macOS hosts', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(window.navigator, 'platform', {
      configurable: true,
      get: () => 'Linux x86_64',
    })
  })
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  const saveButton = workbookSaveButton(editor)
  await expect(saveButton).toHaveAttribute('aria-label', '保存（Ctrl+S）', { timeout: 2_000 })
  await expect(saveButton).toBeVisible()
  await expect(workbookUndoButton(editor)).toBeVisible()
  await expect(workbookRedoButton(editor)).toBeVisible()
})

test('XLSX exposes file, save, and fullscreen as accessible icon-only controls', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  const controls = [
    editor.getByRole('button', { name: '打开 XLSX', exact: true }),
    editor.getByRole('button', { name: /^保存/ }),
    editor.getByRole('button', { name: '全屏', exact: true }),
  ]

  for (const control of controls) {
    await expect(control).toBeVisible()
    await expect(control.locator('svg')).toHaveCount(1)
    await expect(control).toHaveText('')
  }
})

async function installWorkbookSaveHandle(
  editor: FrameLocator,
  fileName: string,
): Promise<() => Promise<Buffer>> {
  await editor.locator('body').evaluate((body, name) => {
    const frameWindow = body.ownerDocument.defaultView as Window & {
      __savedWorkbookBytes?: ArrayBuffer
      showSaveFilePicker?: () => Promise<FileSystemFileHandle>
    }
    frameWindow.showSaveFilePicker = async () =>
      ({
        kind: 'file',
        name,
        createWritable: async () =>
          ({
            write: async (data: FileSystemWriteChunkType) => {
              if (data instanceof ArrayBuffer) {
                frameWindow.__savedWorkbookBytes = data.slice(0)
              } else if (ArrayBuffer.isView(data)) {
                frameWindow.__savedWorkbookBytes = data.buffer.slice(
                  data.byteOffset,
                  data.byteOffset + data.byteLength,
                ) as ArrayBuffer
              } else if (data instanceof Blob) {
                frameWindow.__savedWorkbookBytes = await data.arrayBuffer()
              } else {
                throw new Error('Unexpected XLSX write payload.')
              }
            },
            close: async () => undefined,
          }) as FileSystemWritableFileStream,
        getFile: async () =>
          new File([frameWindow.__savedWorkbookBytes ?? new ArrayBuffer(0)], name, {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          }),
      }) as FileSystemFileHandle
  }, fileName)
  return async () => {
    const bytes = await editor.locator('body').evaluate((body) => {
      const frameWindow = body.ownerDocument.defaultView as Window & {
        __savedWorkbookBytes?: ArrayBuffer
      }
      return [...new Uint8Array(frameWindow.__savedWorkbookBytes ?? new ArrayBuffer(0))]
    })
    return Buffer.from(bytes)
  }
}

async function xlsxWithA1(value: string): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
  )
  zip.file(
    'xl/styles.xml',
    '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${value}</t></is></c></row></sheetData></worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithFitToPages(value: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1(value))
  const path = 'xl/worksheets/sheet1.xml'
  const worksheetXml = await zip.file(path)!.async('text')
  zip.file(
    path,
    worksheetXml
      .replace('<sheetData>', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetData>')
      .replace('</worksheet>', '<pageSetup fitToWidth="2" fitToHeight="3"/></worksheet>'),
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithCopyValuesSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1('placeholder'))
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>1+2</f><v>3</v></c><c r="B1" t="inlineStr"><is><t>North</t></is></c></row><row r="2"><c r="A2"><v>7</v></c><c r="B2" t="b"><v>1</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithCopyFormulasSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1('placeholder'))
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c><c r="B1"><f>A1+$A$1+A$1+$A1</f><v>40</v></c></row><row r="2"><c r="A2"><v>5</v></c><c r="B2"><f>SUM(A1:B1)</f><v>50</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithCopyFormatsSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1('placeholder'))
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>0.25</v></c><c r="B1" t="inlineStr"><is><t>plain</t></is></c></row><row r="3"><c r="D3"><v>99</v></c><c r="E3"><f>D3*2</f><v>198</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithCopyColumnWidthsSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1('placeholder'))
  for (const path of ['[Content_Types].xml', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels']) {
    const xml = await zip.file(path)!.async('text')
    zip.file(
      path,
      path === '[Content_Types].xml'
        ? xml.replace(
            '</Types>',
            '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
          )
        : path === 'xl/workbook.xml'
          ? xml.replace('</sheets>', '<sheet name="Archive" sheetId="2" r:id="rId3"/></sheets>')
          : xml.replace(
              '</Relationships>',
              '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
            ),
    )
  }
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>',
  )
  zip.file(
    'xl/worksheets/sheet2.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="D1"><v>99</v></c><c r="E1"><f>D1*2</f><v>198</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithCopyWithoutBordersSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithCopyColumnWidthsSource())
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c><c r="B1"><f>A1+$A$1+A$1+$A1</f><v>40</v></c></row></sheetData></worksheet>',
  )
  zip.file(
    'xl/worksheets/sheet2.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="3"><c r="D3"><v>99</v></c><c r="E3"><f>D3*2</f><v>198</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function xlsxWithTableSource(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await xlsxWithA1('placeholder'))
  zip.file(
    '[Content_Types].xml',
    (await zip.file('[Content_Types].xml')!.async('text')).replace(
      '</Types>',
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
    ),
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2"><v>10</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>South</t></is></c><c r="B3"><v>20</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>',
  )
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
  )
  zip.file(
    'xl/tables/table1.xml',
    '<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="SalesTable" displayName="SalesTable" ref="A1:B3" headerRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/></tableColumns><tableStyleInfo name="TableStyleMedium4" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

function savedColumnWidth(sheetXml: string, oneBasedColumn: number): string | undefined {
  const tags = sheetXml.match(/<col\b[^>]*\/>/g) ?? []
  return tags
    .map((tag) => ({
      min: Number(/\bmin="([^"]+)"/.exec(tag)?.[1]),
      max: Number(/\bmax="([^"]+)"/.exec(tag)?.[1]),
      width: /\bwidth="([^"]+)"/.exec(tag)?.[1],
    }))
    .find(({ min, max }) => min <= oneBasedColumn && oneBasedColumn <= max)?.width
}

test('packaged XLSX opens the complete community workbook workspace', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app-shell')).toBeVisible()
  await expect(editor.locator('.ribbon-tabs[aria-label="Workbook commands"]')).toBeVisible()
  await expect(editor.locator('#univer-container')).toBeVisible()
  await expect(editor.locator('canvas[id^="univer-sheet-main-canvas_"]')).toBeVisible()
})

test('the retained Insert Symbol command opens the community dialog', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await editor.locator('button[data-tip="符号"]').click()

  await expect(editor.getByRole('dialog', { name: '插入符号' })).toBeVisible()
})

test('opening a local XLSX loads its cells into the mounted workbook session', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'local-fixture.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Community renderer'),
  })

  await expect(editor.locator('.workbook-status')).toContainText('local-fixture.xlsx')
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('Community renderer')
})

test('the MCP staged-file descriptor opens a local XLSX in the mounted renderer', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const bytes = await xlsxWithA1('Opened by agent')

  await page.evaluate(
    ({ base64, size }) => {
      window.__codexVisualHost.stagedFiles['xlsx-open-blob'] = base64
      window.__codexVisualHost.commands.push({
        commandId: 'xlsx-open-local',
        baseRevision: 0,
        operation: 'xlsx.document.load_staged',
        arguments: { blobId: 'xlsx-open-blob', name: 'agent-open.xlsx', size },
      })
    },
    { base64: bytes.toString('base64'), size: bytes.byteLength },
  )

  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-open-local',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      fileName: 'agent-open.xlsx',
      selection: { activeCell: { value: 'Opened by agent' } },
    })
})

test('an MCP cell edit changes the mounted workbook revision and saved XLSX', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'roundtrip.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('roundtrip.xlsx')
  const readSavedWorkbook = await installWorkbookSaveHandle(editor, 'roundtrip.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-set-a1',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'A1', value: 'After' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-set-a1',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('After')

  await workbookSaveButton(editor).click()
  const zip = await JSZip.loadAsync(await readSavedWorkbook())
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('After')
})

test('XLSX stores each dirty workbook version only once', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'recovery-version.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('recovery-version.xlsx')

  // The browser import first checkpoints the clean workbook for exact continuation.
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(1)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'xlsx-recovery-v1',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'A1', value: 'First' },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(2)

  await page.waitForTimeout(2_300)
  expect(await page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(2)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'xlsx-recovery-v2',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'A1', value: 'Second' },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(3)
})

test('the XLSX history operations undo and redo the latest mounted workbook edit', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-history.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  const readSavedWorkbook = await installWorkbookSaveHandle(editor, 'registry-history.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-history-edit',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'A1', value: 'After' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-history-edit',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-history-undo',
      baseRevision: 1,
      operation: 'xlsx.history.undo',
      arguments: {},
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-history-undo',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2, output: { undone: true } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('Before')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-history-redo',
      baseRevision: 2,
      operation: 'xlsx.history.redo',
      arguments: {},
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-history-redo',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3, output: { redone: true } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('After')

  await workbookSaveButton(editor).click()
  const zip = await JSZip.loadAsync(await readSavedWorkbook())
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('After')
})

test('the XLSX copy-values operation copies computed values through shared undo and save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-copy-values.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithCopyValuesSource(),
  })
  const readSavedWorkbook = await installWorkbookSaveHandle(editor, 'registry-copy-values.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-copy-values',
      baseRevision: 0,
      operation: 'xlsx.range.copy_values',
      arguments: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B2',
        destinationSheet: 'Sheet1',
        destinationRange: 'D1:E2',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-copy-values',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B2',
        destinationSheet: 'Sheet1',
        destinationRange: 'D1:E2',
        copied: 4,
      },
    })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'D1', value: 3 })

  const nameBox = editor.getByRole('textbox', { name: 'Name Box' })
  await workbookUndoButton(editor).click()
  await nameBox.fill('D1')
  await nameBox.press('Enter')
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'D1', value: null })
  await workbookRedoButton(editor).click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'D1', value: 3 })

  await workbookSaveButton(editor).click()
  const savedZip = await JSZip.loadAsync(await readSavedWorkbook())
  const sheetXml = await savedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  const destinationCell = /<c r="D1"[^>]*>([\s\S]*?)<\/c>/.exec(sheetXml)?.[1]
  expect(destinationCell).toContain('<v>3</v>')
  expect(destinationCell).not.toContain('<f>')
})

test('the XLSX copy-formulas operation translates references through shared undo and save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-copy-formulas.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithCopyFormulasSource(),
  })
  const readSavedWorkbook = await installWorkbookSaveHandle(editor, 'registry-copy-formulas.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-copy-formulas',
      baseRevision: 0,
      operation: 'xlsx.range.copy_formulas',
      arguments: {
        sourceSheet: 'Sheet1',
        sourceRange: 'B1:B2',
        destinationSheet: 'Sheet1',
        destinationRange: 'D3:D4',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-copy-formulas',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: {
        sourceSheet: 'Sheet1',
        sourceRange: 'B1:B2',
        destinationSheet: 'Sheet1',
        destinationRange: 'D3:D4',
        copied: 2,
      },
    })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({ selection: { activeCell: { address: 'D3' } } })

  const nameBox = editor.getByRole('textbox', { name: 'Name Box' })
  await workbookUndoButton(editor).click()
  await nameBox.fill('D3')
  await nameBox.press('Enter')
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({ selection: { activeCell: { address: 'D3', value: null } } })
  await workbookRedoButton(editor).click()

  await workbookSaveButton(editor).click()
  const savedZip = await JSZip.loadAsync(await readSavedWorkbook())
  const sheetXml = await savedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(/<c r="D3"[^>]*>[\s\S]*?<f>C3\+\$A\$1\+C\$1\+\$A3<\/f>/.test(sheetXml)).toBe(true)
  expect(/<c r="D4"[^>]*>[\s\S]*?<f>SUM\(C3:D3\)<\/f>/.test(sheetXml)).toBe(true)
})

test('the XLSX copy-formats operation replaces only cell formats through shared undo and save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-copy-formats.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithCopyFormatsSource(),
  })

  const setupCommands = [
    {
      operation: 'xlsx.range.set_text_style',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        style: { bold: true },
        fields: ['bold'],
      },
    },
    {
      operation: 'xlsx.range.set_font',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        font: { family: 'Aptos', size: 14, color: '#44546A' },
        fields: ['family', 'size', 'color'],
      },
    },
    {
      operation: 'xlsx.range.set_fill',
      arguments: { sheet: 'Sheet1', range: 'A1', color: '#DDEBF7' },
    },
    {
      operation: 'xlsx.range.set_alignment',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        alignment: { horizontal: 'center', wrap: true },
        fields: ['horizontal', 'wrap'],
      },
    },
    {
      operation: 'xlsx.range.set_number_format',
      arguments: { sheet: 'Sheet1', range: 'A1', pattern: '0.00%' },
    },
    {
      operation: 'xlsx.range.set_fill',
      arguments: { sheet: 'Sheet1', range: 'D3', color: '#FFCC99' },
    },
  ] as const

  for (const [index, command] of setupCommands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-copy-formats-setup-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-copy-formats-setup-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-copy-formats',
      baseRevision: 6,
      operation: 'xlsx.range.copy_formats',
      arguments: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B1',
        destinationSheet: 'Sheet1',
        destinationRange: 'D3:E3',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-copy-formats',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 7,
      output: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B1',
        destinationSheet: 'Sheet1',
        destinationRange: 'D3:E3',
        copied: 2,
      },
    })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: {
        activeCell: {
          address: 'D3',
          value: '9900.00%',
          style: {
            bold: true,
            fillColor: '#DDEBF7',
            fontColor: '#44546A',
            fontFamily: 'Aptos',
            fontSize: 14,
            horizontalAlignment: 'center',
            numberFormat: '0.00%',
            wrap: true,
          },
        },
      },
    })

  await workbookUndoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({ selection: { activeCell: { value: 99, style: { fillColor: '#FFCC99' } } } })
  await workbookRedoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: { activeCell: { value: '9900.00%', style: { fillColor: '#DDEBF7' } } },
    })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await savedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  const cells = Object.fromEntries(
    ['A1', 'B1', 'D3', 'E3'].map((address) => [
      address,
      new RegExp(`<c\\b[^>]*\\br="${address}"[^>]*>(?:[\\s\\S]*?)<\\/c>`).exec(sheetXml)?.[0] ?? '',
    ]),
  )
  const styleIndex = (cell: string) => /\bs="([0-9]+)"/.exec(cell)?.[1] ?? '0'
  expect(cells.D3).toContain('<v>99</v>')
  expect(cells.E3).toContain('<f>D3*2</f>')
  expect(cells.E3).toContain('<v>198</v>')
  expect(styleIndex(cells.D3)).toBe(styleIndex(cells.A1))
  expect(styleIndex(cells.E3)).toBe(styleIndex(cells.B1))
})

test('the XLSX copy-without-borders operation copies cells while preserving destination borders', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-copy-without-borders.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithCopyWithoutBordersSource(),
  })

  const setupCommands = [
    {
      operation: 'xlsx.range.set_text_style',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B1',
        style: { bold: true },
        fields: ['bold'],
      },
    },
    {
      operation: 'xlsx.range.set_fill',
      arguments: { sheet: 'Sheet1', range: 'A1:B1', color: '#DDEBF7' },
    },
    {
      operation: 'xlsx.range.set_number_format',
      arguments: { sheet: 'Sheet1', range: 'A1:B1', pattern: '0.00' },
    },
    {
      operation: 'xlsx.range.set_border',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B1',
        border: { preset: 'all', lineStyle: 'thick', color: '#C00000' },
      },
    },
    {
      operation: 'xlsx.range.set_fill',
      arguments: { sheet: 'Archive', range: 'D3:E3', color: '#FFCC99' },
    },
    {
      operation: 'xlsx.range.set_border',
      arguments: {
        sheet: 'Archive',
        range: 'D3:E3',
        border: { preset: 'all', lineStyle: 'medium', color: '#4472C4' },
      },
    },
  ] as const

  for (const [index, command] of setupCommands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-copy-without-borders-setup-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-copy-without-borders-setup-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-copy-without-borders',
      baseRevision: 6,
      operation: 'xlsx.range.copy_without_borders',
      arguments: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B1',
        destinationSheet: 'Archive',
        destinationRange: 'D3:E3',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-copy-without-borders',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 7,
      output: {
        sourceSheet: 'Sheet1',
        sourceRange: 'A1:B1',
        destinationSheet: 'Archive',
        destinationRange: 'D3:E3',
        copied: 2,
      },
    })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: {
        activeCell: {
          address: 'D3',
          value: '10.00',
          style: { bold: true, fillColor: '#DDEBF7', numberFormat: '0.00' },
        },
      },
    })

  await workbookUndoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: { activeCell: { value: 99, style: { fillColor: '#FFCC99' } } },
    })
  await workbookRedoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: { activeCell: { value: '10.00', style: { fillColor: '#DDEBF7' } } },
    })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sourceXml = await savedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  const destinationXml = await savedZip.file('xl/worksheets/sheet2.xml')!.async('text')
  const stylesXml = await savedZip.file('xl/styles.xml')!.async('text')
  const savedCell = (xml: string, address: string) =>
    new RegExp(`<c\\b[^>]*\\br="${address}"[^>]*>(?:[\\s\\S]*?)<\\/c>`).exec(xml)?.[0] ?? ''
  const styleIndex = (cell: string) => Number(/\bs="([0-9]+)"/.exec(cell)?.[1] ?? '0')
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? ''
  const styleRecords = cellXfs.match(/<xf\b[^>]*(?:\/>|>[\s\S]*?<\/xf>)/g) ?? []
  const borders = /<borders\b[^>]*>([\s\S]*?)<\/borders>/.exec(stylesXml)?.[1] ?? ''
  const borderRecords =
    borders.match(/<border(?!s)(?:\s[^>]*)?\/>|<border(?!s)(?:\s[^>]*)?>[\s\S]*?<\/border>/g) ?? []
  const styleRecord = (cell: string) => styleRecords[styleIndex(cell)] ?? ''
  const styleAttribute = (record: string, name: string) =>
    new RegExp(`\\b${name}="([^"]+)"`).exec(record)?.[1] ?? '0'
  const sourceA1 = savedCell(sourceXml, 'A1')
  const sourceB1 = savedCell(sourceXml, 'B1')
  const destinationD3 = savedCell(destinationXml, 'D3')
  const destinationE3 = savedCell(destinationXml, 'E3')
  expect(destinationD3).toContain('<v>10</v>')
  expect(sourceB1).toContain('<f>A1+$A$1+A$1+$A1</f>')
  expect(destinationE3).toContain('<f>D3+$A$1+D$1+$A3</f>')
  for (const attribute of ['fontId', 'fillId', 'numFmtId']) {
    expect(styleAttribute(styleRecord(destinationD3), attribute)).toBe(
      styleAttribute(styleRecord(sourceA1), attribute),
    )
  }
  const sourceBorderId = Number(styleAttribute(styleRecord(sourceA1), 'borderId'))
  const destinationBorderId = Number(styleAttribute(styleRecord(destinationD3), 'borderId'))
  expect(destinationBorderId).not.toBe(sourceBorderId)
  expect(borderRecords[destinationBorderId]).toContain('style="medium"')
  expect(borderRecords[destinationBorderId]).toMatch(/rgb="(?:FF)?4472C4"/)
})

test('the XLSX copy-column-widths operation copies explicit widths through shared undo and save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-copy-column-widths.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithCopyColumnWidthsSource(),
  })

  const setupCommands = [
    { sheet: 'Sheet1', column: 'A', widthCharacters: 18.5 },
    { sheet: 'Sheet1', column: 'B', widthCharacters: 7.25 },
    { sheet: 'Archive', column: 'D', widthCharacters: 4 },
    { sheet: 'Archive', column: 'E', widthCharacters: 30 },
  ] as const
  for (const [index, { sheet, column, widthCharacters }] of setupCommands.entries()) {
    await page.evaluate(
      ({ index, sheet, column, widthCharacters }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-copy-column-widths-setup-${index}`,
          baseRevision: index,
          operation: 'xlsx.column.set_width',
          arguments: { sheet, column, count: 1, widthCharacters },
        })
      },
      { index, sheet, column, widthCharacters },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-copy-column-widths-setup-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-copy-column-widths',
      baseRevision: 4,
      operation: 'xlsx.column.copy_widths',
      arguments: {
        sourceSheet: 'Sheet1',
        sourceColumn: 'A',
        destinationSheet: 'Archive',
        destinationColumn: 'D',
        count: 2,
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-copy-column-widths',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 5,
      output: {
        sourceSheet: 'Sheet1',
        sourceColumn: 'A',
        destinationSheet: 'Archive',
        destinationColumn: 'D',
        count: 2,
      },
    })

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(redoPath!)),
  )
  const sourceXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  const destinationXml = await redoZip.file('xl/worksheets/sheet2.xml')!.async('text')
  expect(savedColumnWidth(destinationXml, 4)).toBe(savedColumnWidth(sourceXml, 1))
  expect(savedColumnWidth(destinationXml, 5)).toBe(savedColumnWidth(sourceXml, 2))
  expect(/<c r="D1"[^>]*>[\s\S]*?<v>99<\/v>/.test(destinationXml)).toBe(true)
  expect(/<c r="E1"[^>]*>[\s\S]*?<f>D1\*2<\/f>[\s\S]*?<v>198<\/v>/.test(destinationXml)).toBe(true)
})

test('a user grid edit is preserved by the browser XLSX save path', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'user-edit.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('user-edit.xlsx')

  const canvas = editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
  await expect(canvas).toBeVisible()
  await canvas.click({ position: { x: 70, y: 35 } })
  await page.keyboard.type('User edit', { delay: 30 })
  await page.keyboard.press('Enter')

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const download = await downloadPromise
  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('User edit')
  expect(sheetXml).not.toContain('Before')
})

test('a user formula remains a formula after browser XLSX save', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'formula.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('formula.xlsx')

  const canvas = editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
  await expect(canvas).toBeVisible()
  await canvas.click({ position: { x: 70, y: 35 } })
  await page.keyboard.type('=1+1', { delay: 30 })
  await page.keyboard.press('Enter')

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('<f>1+1</f>')
  expect(sheetXml).toContain('<v>2</v>')
})

test('an MCP range edit updates the shared grid and saved XLSX', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'range-edit.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('range-edit.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-set-range',
      baseRevision: 0,
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B2',
        values: [
          ['North', 10],
          ['South', 20],
        ],
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-set-range',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('North')
  expect(sheetXml).toContain('South')
  expect(sheetXml).toContain('<v>10</v>')
  expect(sheetXml).toContain('<v>20</v>')
})

test('the MCP save operation uses the community browser save path', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-save.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Saved through MCP'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('mcp-save.xlsx')

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-save',
      baseRevision: 0,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const download = await downloadPromise
  expect(download.suggestedFilename()).toBe('mcp-save.xlsx')
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === 'xlsx-save'),
      ),
    )
    .toMatchObject({ ok: true, revision: 1, output: { saved: true } })
})

test('an edited XLSX saves through local persistence when an iframe picker is unavailable', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'host-save.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('host-save.xlsx')
  await editor.locator('body').evaluate((body) => {
    delete (
      body.ownerDocument.defaultView as Window & {
        showSaveFilePicker?: unknown
      }
    ).showSaveFilePicker
  })

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'xlsx-host-save-content',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'A1', value: 'Saved by host' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-host-save-content',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const downloadPromise = page.waitForEvent('download', { timeout: 5_000 })
  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'xlsx-host-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-host-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2, output: { saved: true, fileName: 'host-save.xlsx' } })
  const download = await downloadPromise

  expect(download.suggestedFilename()).toBe('host-save.xlsx')
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.downloads.at(-1)))
    .toMatchObject({
      fileName: 'host-save.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      size: expect.any(Number),
    })
  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('text')).toContain('Saved by host')
  expect(await page.evaluate(() => window.__codexVisualHost.events)).toEqual(
    expect.arrayContaining([
      'tool:office_editor_begin_document_save',
      'tool:office_editor_commit_document_save',
    ]),
  )
})

test('an XLSX hyperlink registry edit survives typed save and browser reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-hyperlink.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Open report'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-hyperlink-set',
      baseRevision: 0,
      operation: 'xlsx.hyperlink.set',
      arguments: {
        sheet: 'Sheet1',
        address: 'A1',
        target: 'https://example.com/report',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-hyperlink-set',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-hyperlink-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-hyperlink-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2, output: { saved: true } })

  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const relsXml = await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('text')
  expect(sheetXml).toMatch(/<hyperlink\b[^>]*\bref="A1"[^>]*\br:id="rId1"/)
  expect(relsXml).toContain('Target="https://example.com/report"')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-hyperlink-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-hyperlink-reopened.xlsx')
  const canvas = editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
  await canvas.click({ position: { x: 135, y: 35 } })
  const popupPromise = page.waitForEvent('popup')
  await canvas.click({ position: { x: 70, y: 35 } })
  const popup = await popupPromise
  await expect(popup).toHaveURL('https://example.com/report')
  await popup.close()
})

test('an XLSX table registry edit survives typed save and browser reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-table.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('placeholder'),
  })

  const commands = [
    {
      commandId: 'xlsx-table-values',
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B3',
        values: [
          ['Region', 'Amount'],
          ['North', 10],
          ['South', 20],
        ],
      },
    },
    {
      commandId: 'xlsx-table-add',
      operation: 'xlsx.table.add',
      arguments: { sheet: 'Sheet1', range: 'A1:B3', style: 'TableStyleMedium4' },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-table-save',
      baseRevision: 2,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-table-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3, output: { saved: true } })

  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const tableXml = await zip.file('xl/tables/table1.xml')!.async('text')
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const relsXml = await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('text')
  expect(tableXml).toMatch(/<table\b[^>]*\bdisplayName="Table1"[^>]*\bref="A1:B3"/)
  expect(tableXml).toContain('name="TableStyleMedium4"')
  expect(sheetXml).toMatch(/<tablePart\b[^>]*\br:id="rId1"/)
  expect(relsXml).toContain('Target="../tables/table1.xml"')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-table-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-table-reopened.xlsx')
  await expect
    .poll(() => {
      return page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      })
    })
    .toBe('Region')
  const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  let revision = 0
  async function execute(operation: string, args: Record<string, unknown>) {
    const commandId = `table-restyle-${revision}`
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      operation,
      arguments: args,
      baseRevision: revision,
    })
    await expect
      .poll(() =>
        page.evaluate(
          (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
          commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: ++revision })
  }
  async function saveAndCheck(style: string) {
    const download = page.waitForEvent('download')
    await execute('xlsx.document.save', {})
    const path = await (await download).path()
    const bytes = await import('node:fs/promises').then((fs) => fs.readFile(path!))
    const pkg = await JSZip.loadAsync(bytes)
    const table = await pkg.file('xl/tables/table1.xml')!.async('text')
    expect(table).toBe(tableXml.replace('TableStyleMedium4', style))
    return bytes
  }
  const restyle = { sheet: 'Sheet1', table: 'Table1', style: 'TableStyleLight9' }
  await editor.getByRole('button', { name: 'Format as Table', exact: true }).click()
  await editor.getByRole('option', { name: /深色 2/ }).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await execute('xlsx.table.set_style', restyle)
  await execute('xlsx.history.undo', {})
  await saveAndCheck('TableStyleDark2')

  await execute('xlsx.table.set_style', restyle)
  await execute('xlsx.history.undo', {})
  await execute('xlsx.history.redo', {})
  const restyled = await saveAndCheck('TableStyleLight9')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'restyled-table.xlsx',
    mimeType,
    buffer: restyled,
  })
  await expect(editor.locator('.workbook-status')).toContainText('restyled-table.xlsx')
})

test('an XLSX chart registry edit renders and survives typed browser save', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-chart.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('placeholder'),
  })

  const commands = [
    {
      commandId: 'xlsx-chart-values',
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B3',
        values: [
          ['Quarter', 'Revenue'],
          ['Q1', 10],
          ['Q2', 20],
        ],
      },
    },
    {
      commandId: 'xlsx-chart-add',
      operation: 'xlsx.chart.add',
      arguments: { sheet: 'Sheet1', dataRange: 'A1:B3', type: 'line', anchorCell: 'D2' },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }
  await expect(editor.locator('.xlsx-chart')).toHaveCount(1)

  const chartId = await page.evaluate(() => {
    const acknowledgement = window.__codexVisualHost.acknowledgements.find(
      (entry) => entry.commandId === 'xlsx-chart-add',
    )
    return (acknowledgement?.output as { visualId?: string } | undefined)?.visualId
  })
  expect(chartId).toMatch(/^added-chart-/)
  await page.evaluate((chartId) => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-update',
      baseRevision: 2,
      operation: 'xlsx.chart.update',
      arguments: {
        chartId,
        title: 'Updated Revenue',
        type: 'bar',
        legend: 'bottom',
      },
    })
  }, chartId!)
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-update',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await page.evaluate((chartId) => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-series',
      baseRevision: 3,
      operation: 'xlsx.chart.set_series',
      arguments: {
        chartId,
        series: [{ name: 'Net Revenue', values: [30, 40], categories: ['H1', 'H2'] }],
      },
    })
  }, chartId!)
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-series',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 4 })
  await page.evaluate((chartId) => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-colors',
      baseRevision: 4,
      operation: 'xlsx.chart.set_colors',
      arguments: { chartId, seriesColors: ['#112233'] },
    })
  }, chartId!)
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-colors',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 5 })

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-save',
      baseRevision: 5,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 6, output: { saved: true } })

  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const chartXml = await zip.file('xl/charts/chart1.xml')!.async('text')
  const drawingXml = await zip.file('xl/drawings/drawing1.xml')!.async('text')
  expect(chartXml).toContain('<c:barChart>')
  expect(chartXml).toContain('<c:barDir val="bar"/>')
  expect(chartXml).toContain('<a:t>Updated Revenue</a:t>')
  expect(chartXml).toContain('<c:legendPos val="b"/>')
  expect(chartXml).toContain('<c:v>Net Revenue</c:v>')
  expect(chartXml).toContain('<a:srgbClr val="112233"/>')
  expect(chartXml).toContain('<c:v>40</c:v>')
  expect(drawingXml).toContain('<xdr:from><xdr:col>3</xdr:col>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-chart-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName))
    .toBe('registry-chart-reopened.xlsx')

  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { visuals?: { id: string; title?: string }[] } | undefined
        return selection?.visuals?.[0]
      }),
    )
    .toMatchObject({ id: 'file-chart-xl-charts-chart1-xml', title: 'Updated Revenue' })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-reopened-update',
      baseRevision: 6,
      operation: 'xlsx.chart.update',
      arguments: {
        chartId: 'file-chart-xl-charts-chart1-xml',
        title: 'Reopened Revenue',
        gridlines: true,
        valueAxisMin: 0,
        valueAxisMax: 100,
        gapWidthPct: 80,
        dataLabels: 'value',
        dataLabelPosition: 'outside-end',
        dataLabelFormat: '0.0%',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-reopened-update',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 7 })

  const reopenedDownloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-reopened-save',
      baseRevision: 7,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const reopenedSavedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedSavedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-reopened-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 8, output: { saved: true } })
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedSavedPath!)),
  )
  const reopenedChartXml = await reopenedZip.file('xl/charts/chart1.xml')!.async('text')
  expect(reopenedChartXml).toContain('<a:t>Reopened Revenue</a:t>')
  expect(reopenedChartXml).toContain('<c:majorGridlines/>')
  expect(reopenedChartXml).toContain('<c:max val="100"/>')
  expect(reopenedChartXml).toContain('<c:min val="0"/>')
  expect(reopenedChartXml).toContain('<c:gapWidth val="80"/>')
  expect(reopenedChartXml).toContain('<c:dLblPos val="outEnd"/>')
  expect(reopenedChartXml).toContain('<c:numFmt formatCode="0.0%" sourceLinked="0"/>')
})

test('an XLSX shape registry add shares undo and survives typed browser save/reopen', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-shape.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Shape host'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-add',
      baseRevision: 0,
      operation: 'xlsx.shape.add',
      arguments: {
        sheet: 'Sheet1',
        type: 'roundRect',
        anchorCell: 'D2',
        fillColor: '#DDEBF7',
        text: 'Forecast',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-shape-add',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { visualId: expect.stringMatching(/^added-shape-/) },
    })
  await expect(editor.locator('.xlsx-shape-drawn')).toHaveCount(1)

  await workbookUndoButton(editor).click()
  await expect(editor.locator('.xlsx-shape-drawn')).toHaveCount(0)
  await workbookRedoButton(editor).click()
  await expect(editor.locator('.xlsx-shape-drawn')).toHaveCount(1)

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-shape-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2, output: { saved: true } })
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const drawingXml = await zip.file('xl/drawings/drawing1.xml')!.async('text')
  expect(drawingXml).toContain('<a:prstGeom prst="roundRect">')
  expect(drawingXml).toContain('<a:srgbClr val="DDEBF7"/>')
  expect(drawingXml).toContain('<a:t>Forecast</a:t>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-shape-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.xlsx-shape-drawn')).toHaveCount(1)
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { visuals?: { id: string; title?: string }[] } | undefined
        return selection?.visuals?.[0]
      }),
    )
    .toMatchObject({ id: 'file-shape-xl-drawings-drawing1-xml-0', kind: 'shape' })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-reopened-update',
      baseRevision: 2,
      operation: 'xlsx.shape.update',
      arguments: {
        shapeId: 'file-shape-xl-drawings-drawing1-xml-0',
        anchorCell: 'F4',
        fillColor: '#4472C4',
        text: 'Updated forecast',
      },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-shape-reopened-update',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await expect(editor.locator('.xlsx-shape-drawn .shape-text')).toHaveText('Updated forecast')

  const updatedDownloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-updated-save',
      baseRevision: 3,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const updatedPath = await (await updatedDownloadPromise).path()
  expect(updatedPath).not.toBeNull()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-shape-updated-save',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 4 })
  const updatedBytes = await import('node:fs/promises').then((fs) => fs.readFile(updatedPath!))
  const updatedZip = await JSZip.loadAsync(updatedBytes)
  const updatedDrawingXml = await updatedZip.file('xl/drawings/drawing1.xml')!.async('text')
  expect(updatedDrawingXml).toContain('<xdr:col>5</xdr:col>')
  expect(updatedDrawingXml).toContain('<a:srgbClr val="4472C4"/>')
  expect(updatedDrawingXml).toContain('<a:t>Updated forecast</a:t>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-shape-updated.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: updatedBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-reopened-remove',
      baseRevision: 4,
      operation: 'xlsx.shape.remove',
      arguments: { shapeId: 'file-shape-xl-drawings-drawing1-xml-0' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-shape-reopened-remove',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 5 })
  await expect(editor.locator('.xlsx-shape-drawn')).toHaveCount(0)

  const removedDownloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-shape-removed-save',
      baseRevision: 5,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const removedPath = await (await removedDownloadPromise).path()
  expect(removedPath).not.toBeNull()
  const removedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(removedPath!)),
  )
  expect(await removedZip.file('xl/drawings/drawing1.xml')!.async('text')).not.toContain('<xdr:sp ')
})

test('an XLSX chart registry removal cancels a session visual before typed save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-chart-remove.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('placeholder'),
  })
  const commands = [
    {
      commandId: 'xlsx-chart-remove-values',
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:B2',
        values: [
          ['Quarter', 'Revenue'],
          ['Q1', 10],
        ],
      },
    },
    {
      commandId: 'xlsx-chart-remove-add',
      operation: 'xlsx.chart.add',
      arguments: { sheet: 'Sheet1', dataRange: 'A1:B2', type: 'column' },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }
  const chartId = await page.evaluate(() => {
    const acknowledgement = window.__codexVisualHost.acknowledgements.find(
      (entry) => entry.commandId === 'xlsx-chart-remove-add',
    )
    return (acknowledgement?.output as { visualId?: string } | undefined)?.visualId
  })
  await page.evaluate((chartId) => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-remove',
      baseRevision: 2,
      operation: 'xlsx.chart.remove',
      arguments: { chartId },
    })
  }, chartId!)
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-chart-remove',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await expect(editor.locator('.xlsx-chart')).toHaveCount(0)

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-chart-remove-save',
      baseRevision: 3,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  expect(zip.file('xl/charts/chart1.xml')).toBeNull()
  expect(zip.file('xl/drawings/drawing1.xml')).toBeNull()
})

test('a staged XLSX image registry edit renders and survives typed browser save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-image.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('image'),
  })

  await page.evaluate(() => {
    const base64 =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9ZlS8AAAAASUVORK5CYII='
    const binary = atob(base64)
    window.__codexVisualHost.stagedFiles['playwright-image'] = base64
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-add',
      baseRevision: 0,
      operation: 'xlsx.image.add_staged',
      arguments: {
        blobId: 'playwright-image',
        name: 'pixel.png',
        size: binary.length,
        sheet: 'Sheet1',
        anchorCell: 'C3',
      },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some((entry) => entry.commandId === 'xlsx-image-add'),
  )
  const imageAck = await page.evaluate(() =>
    window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === 'xlsx-image-add'),
  )
  expect(imageAck?.ok, JSON.stringify(imageAck)).toBe(true)
  expect(imageAck).toMatchObject({ revision: 1 })
  await expect(editor.locator('.xlsx-image')).toHaveCount(1)

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'xlsx-image-save',
    ),
  )
  const saveAck = await page.evaluate(() =>
    window.__codexVisualHost.acknowledgements.find(
      (entry) => entry.commandId === 'xlsx-image-save',
    ),
  )
  expect(saveAck?.ok, JSON.stringify(saveAck)).toBe(true)
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const media = await zip.file('xl/media/image1.png')!.async('nodebuffer')
  const drawingXml = await zip.file('xl/drawings/drawing1.xml')!.async('text')
  expect(media.subarray(0, 8)).toEqual(
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
  )
  expect(drawingXml).toContain('<xdr:pic>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-image-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-image-reopened.xlsx')
  await expect(editor.locator('.xlsx-image')).toHaveCount(1)
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { visuals?: { id: string; kind: string }[] } | undefined
        return selection?.visuals?.[0]
      }),
    )
    .toMatchObject({ id: 'file-image-xl-media-image1-png-0', kind: 'image' })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-reopened-move',
      baseRevision: 2,
      operation: 'xlsx.image.move',
      arguments: { imageId: 'file-image-xl-media-image1-png-0', anchorCell: 'F4' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-image-reopened-move',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })

  const movedDownloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-moved-save',
      baseRevision: 3,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const movedPath = await (await movedDownloadPromise).path()
  expect(movedPath).not.toBeNull()
  const movedBytes = await import('node:fs/promises').then((fs) => fs.readFile(movedPath!))
  const movedZip = await JSZip.loadAsync(movedBytes)
  expect(await movedZip.file('xl/drawings/drawing1.xml')!.async('text')).toContain(
    '<xdr:from><xdr:col>5</xdr:col>',
  )

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-image-moved.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: movedBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-reopened-remove',
      baseRevision: 4,
      operation: 'xlsx.image.remove',
      arguments: { imageId: 'file-image-xl-media-image1-png-0' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-image-reopened-remove',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 5 })
  await expect(editor.locator('.xlsx-image')).toHaveCount(0)

  const removedDownloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-image-removed-save',
      baseRevision: 5,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const removedPath = await (await removedDownloadPromise).path()
  expect(removedPath).not.toBeNull()
  const removedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(removedPath!)),
  )
  expect(await removedZip.file('xl/drawings/drawing1.xml')!.async('text')).not.toContain(
    '<xdr:pic>',
  )
})

test('an XLSX note registry edit survives typed save, reopen, and native removal', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-note.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('note'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-note-set',
      baseRevision: 0,
      operation: 'xlsx.note.set',
      arguments: { sheet: 'Sheet1', address: 'C4', text: 'Check this total.' },
    })
  })
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some((entry) => entry.commandId === 'xlsx-note-set'),
  )
  const noteSetAck = await page.evaluate(() =>
    window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === 'xlsx-note-set'),
  )
  expect(noteSetAck?.ok, JSON.stringify(noteSetAck)).toBe(true)
  expect(noteSetAck).toMatchObject({ revision: 1 })

  const notedDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-note-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const notedPath = await (await notedDownload).path()
  expect(notedPath).not.toBeNull()
  const notedBytes = await import('node:fs/promises').then((fs) => fs.readFile(notedPath!))
  const notedZip = await JSZip.loadAsync(notedBytes)
  expect(await notedZip.file('xl/comments1.xml')!.async('text')).toContain(
    '<comment ref="C4" authorId="0"><text><t xml:space="preserve">Check this total.</t>',
  )
  expect(await notedZip.file('xl/drawings/vmlDrawing1.vml')!.async('text')).toContain(
    '<x:Row>3</x:Row><x:Column>2</x:Column>',
  )

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-note-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: notedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-note-reopened.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-note-remove',
      baseRevision: 0,
      operation: 'xlsx.note.remove',
      arguments: { sheet: 'Sheet1', address: 'C4' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-note-remove',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const clearedDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-note-clear-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const clearedPath = await (await clearedDownload).path()
  expect(clearedPath).not.toBeNull()
  const clearedBytes = await import('node:fs/promises').then((fs) => fs.readFile(clearedPath!))
  const clearedZip = await JSZip.loadAsync(clearedBytes)
  expect(clearedZip.file('xl/comments1.xml')).toBeNull()
  expect(clearedZip.file('xl/drawings/vmlDrawing1.vml')).toBeNull()
})

test('browser reopen hydrates native XLSX table metadata into the mounted view', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'native-table.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithTableSource(),
  })

  const canvas = editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
  await canvas.click({ position: { x: 135, y: 75 } })
  await canvas.click({ position: { x: 70, y: 35 } })
  await expect(editor.locator('button[data-tip="加粗"]')).toHaveClass(/is-active/)
})

test('XLSX cell and sheet protection registry edits survive typed save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-protection.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('protected'),
  })

  const commands = [
    {
      commandId: 'xlsx-cell-protection',
      operation: 'xlsx.range.set_protection',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        protection: { locked: false, hidden: true },
        fields: ['locked', 'hidden'],
      },
    },
    {
      commandId: 'xlsx-sheet-protection',
      operation: 'xlsx.sheet.set_protection',
      arguments: { sheet: 'Sheet1', protected: true },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-protection-save',
      baseRevision: 2,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const stylesXml = await zip.file('xl/styles.xml')!.async('text')
  expect(sheetXml).toContain('<sheetProtection sheet="1"')
  expect(stylesXml).toContain('<protection locked="0" hidden="1"/>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-protection-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText(
    'registry-protection-reopened.xlsx',
  )
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-unprotect-reopened',
      baseRevision: 3,
      operation: 'xlsx.sheet.set_protection',
      arguments: { sheet: 'Sheet1', protected: false },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-unprotect-reopened',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 4 })
})

test('an XLSX sparkline registry edit survives typed save and browser reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-sparkline.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('placeholder'),
  })

  const commands = [
    {
      commandId: 'xlsx-sparkline-values',
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C2',
        values: [
          [1, 2, 3],
          [3, -1, 2],
        ],
      },
    },
    {
      commandId: 'xlsx-sparkline-add',
      operation: 'xlsx.sparkline.add',
      arguments: {
        sheet: 'Sheet1',
        sourceRange: 'A1:C2',
        targetRange: 'D1:D2',
        type: 'column',
      },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }
  await expect(editor.locator('svg.sparkline-svg')).toHaveCount(2)

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sparkline-save',
      baseRevision: 2,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('<x14:sparklineGroup displayEmptyCellsAs="gap" type="column">')
  expect(sheetXml).toContain("<xm:f>'Sheet1'!$A$1:$C$1</xm:f><xm:sqref>D1</xm:sqref>")

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-sparkline-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-sparkline-reopened.xlsx')
  await expect(editor.locator('svg.sparkline-svg')).toHaveCount(2)
})

test('XLSX outline registry state survives typed save, reopen, and explicit expansion', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-outline.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('outline'),
  })

  const commands = [
    {
      commandId: 'xlsx-outline-level',
      operation: 'xlsx.outline.set_level',
      arguments: { sheet: 'Sheet1', axis: 'rows', start: 2, count: 2, level: 1 },
    },
    {
      commandId: 'xlsx-outline-collapse',
      operation: 'xlsx.outline.set_detail_visibility',
      arguments: { sheet: 'Sheet1', axis: 'rows', start: 2, count: 2, hidden: true },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: command.commandId,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          command.commandId,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  const firstDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-outline-save',
      baseRevision: 2,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const firstPath = await (await firstDownload).path()
  expect(firstPath).not.toBeNull()
  const collapsedBytes = await import('node:fs/promises').then((fs) => fs.readFile(firstPath!))
  const collapsedZip = await JSZip.loadAsync(collapsedBytes)
  const collapsedXml = await collapsedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(collapsedXml).toMatch(
    /<row\b(?=[^>]*\br="2")(?=[^>]*\bhidden="1")(?=[^>]*\boutlineLevel="1")[^>]*>/,
  )
  expect(collapsedXml).toMatch(
    /<row\b(?=[^>]*\br="3")(?=[^>]*\bhidden="1")(?=[^>]*\boutlineLevel="1")[^>]*>/,
  )
  expect(collapsedXml).toMatch(/<row\b[^>]*\br="4"[^>]*\bcollapsed="1"/)

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-outline-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: collapsedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-outline-reopened.xlsx')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-outline-expand-reopened',
      baseRevision: 3,
      operation: 'xlsx.outline.set_detail_visibility',
      arguments: { sheet: 'Sheet1', axis: 'rows', start: 2, count: 2, hidden: false },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-outline-expand-reopened',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 4 })

  const secondDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-outline-expanded-save',
      baseRevision: 4,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const secondPath = await (await secondDownload).path()
  expect(secondPath).not.toBeNull()
  const expandedBytes = await import('node:fs/promises').then((fs) => fs.readFile(secondPath!))
  const expandedZip = await JSZip.loadAsync(expandedBytes)
  const expandedXml = await expandedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(expandedXml).not.toMatch(/<row\b[^>]*\br="(?:2|3)"[^>]*\bhidden="1"/)
  expect(expandedXml).not.toMatch(/<row\b[^>]*\br="4"[^>]*\bcollapsed="1"/)
})

test('XLSX checkbox validation survives typed save, reopen, and explicit removal', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-checkbox.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('checkbox'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-checkbox-enable',
      baseRevision: 0,
      operation: 'xlsx.range.set_checkbox',
      arguments: { sheet: 'Sheet1', range: 'B2:C3', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-checkbox-enable',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const firstDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-checkbox-save',
      baseRevision: 1,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const firstPath = await (await firstDownload).path()
  expect(firstPath).not.toBeNull()
  const checkedBytes = await import('node:fs/promises').then((fs) => fs.readFile(firstPath!))
  const checkedZip = await JSZip.loadAsync(checkedBytes)
  const checkedXml = await checkedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(checkedXml).toContain('<dataValidations count="1">')
  expect(checkedXml).toMatch(/<dataValidation\b[^>]*\btype="list"[^>]*\bsqref="B2:C3"/)
  expect(checkedXml).toContain('<formula1>"1,0"</formula1>')

  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-checkbox-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: checkedBytes,
  })
  await expect(editor.locator('.workbook-status')).toContainText('registry-checkbox-reopened.xlsx')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-checkbox-disable',
      baseRevision: 2,
      operation: 'xlsx.range.set_checkbox',
      arguments: { sheet: 'Sheet1', range: 'B2:C3', enabled: false },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-checkbox-disable',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })

  const secondDownload = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-checkbox-removed-save',
      baseRevision: 3,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const secondPath = await (await secondDownload).path()
  expect(secondPath).not.toBeNull()
  const removedBytes = await import('node:fs/promises').then((fs) => fs.readFile(secondPath!))
  const removedZip = await JSZip.loadAsync(removedBytes)
  const removedXml = await removedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(removedXml).not.toContain('<dataValidations')
})

test('the restored Home ribbon formats the active Univer selection and shares undo', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')

  await editor.locator('button[data-tip="加粗"]').click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { style?: { bold?: boolean } } } | undefined
        return selection?.activeCell?.style?.bold
      }),
    )
    .toBe(true)
  await expect(editor.locator('button[data-tip="加粗"]')).toHaveClass(/is-active/)

  await workbookUndoButton(editor).click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { style?: { bold?: boolean } } } | undefined
        return selection?.activeCell?.style?.bold
      }),
    )
    .toBe(false)
})

test('a user Ribbon format is preserved in XLSX styles on save', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'formatted.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Format me'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('formatted.xlsx')

  await editor.locator('button[data-tip="加粗"]').click()
  await expect(editor.locator('button[data-tip="加粗"]')).toHaveClass(/is-active/)

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const stylesXml = await zip.file('xl/styles.xml')!.async('text')
  expect(sheetXml).toMatch(/<c\b[^>]*\br="A1"[^>]*\bs="[1-9][0-9]*"/)
  expect(stylesXml).toContain('<b/>')
})

test('undo removes a Ribbon format from the XLSX that is subsequently saved', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'undo-format.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Undo format'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('undo-format.xlsx')

  await editor.locator('button[data-tip="加粗"]').click()
  await expect(editor.locator('button[data-tip="加粗"]')).toHaveClass(/is-active/)
  await workbookUndoButton(editor).click()
  await expect(editor.locator('button[data-tip="加粗"]')).not.toHaveClass(/is-active/)

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const stylesXml = await zip.file('xl/styles.xml')!.async('text')
  const styleIndex = Number(/<c\b[^>]*\br="A1"[^>]*\bs="([0-9]+)"/.exec(sheetXml)?.[1] ?? 0)
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? ''
  const xf = [...cellXfs.matchAll(/<xf\b[^>]*(?:\/>|>[\s\S]*?<\/xf>)/g)][styleIndex]?.[0]
  const fontId = Number(/\bfontId="([0-9]+)"/.exec(xf ?? '')?.[1] ?? 0)
  const fonts = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(stylesXml)?.[1] ?? ''
  const font = [...fonts.matchAll(/<font\b[^>]*(?:\/>|>[\s\S]*?<\/font>)/g)][fontId]?.[0]
  expect(font).not.toMatch(/<b\b/)
})

test('the community Ribbon dispatcher applies italic through the active Univer range', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')

  await editor.locator('button[data-tip="倾斜"]').click()
  await expect(editor.locator('button[data-tip="倾斜"]')).toHaveClass(/is-active/)
})

test('the MCP text-style registry operation shares the active Univer state and user undo stack', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')

  const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  const source = await JSZip.loadAsync(await xlsxWithA1('Invoice'))
  const path = 'xl/worksheets/sheet1.xml'
  const rich = '<r><rPr><u val="double"/></rPr><t>Invoice</t></r><r><t> 24</t></r>'
  source.file(path, (await source.file(path)!.async('string')).replace('<t>Invoice</t>', rich))
  const input = editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]')
  await input.setInputFiles({name:'double-underline.xlsx',mimeType,buffer:await source.generateAsync({type:'nodebuffer'})})
  await expect(editor.locator('.workbook-status')).toContainText('double-underline.xlsx')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-italic',
      baseRevision: 0,
      operation: 'xlsx.range.set_text_style',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        style: { italic: true, underline: 'double' },
        fields: ['italic','underline'],
      },
    })
  })

  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-italic',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  await expect(editor.locator('button[data-tip="倾斜"]')).toHaveClass(/is-active/)

  await workbookUndoButton(editor).click()
  await expect(editor.locator('button[data-tip="倾斜"]')).not.toHaveClass(/is-active/)
  await workbookRedoButton(editor).click()
  await expect(editor.locator('button[data-tip="倾斜"]')).toHaveClass(/is-active/)
  const download = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const output = await (await download).path()
  const bytes = await import('node:fs/promises').then(fs=>fs.readFile(output!))
  const saved = await JSZip.loadAsync(bytes)
  expect(await saved.file('xl/styles.xml')!.async('string')).toContain('<u val="double"/>')
  expect(await saved.file(path)!.async('string')).toContain(rich)
  await input.setInputFiles({name:'reopened-underline.xlsx',mimeType,buffer:bytes})
  await expect(editor.locator('.workbook-status')).toContainText('reopened-underline.xlsx')
})

test('registry-owned Ribbon commands are rejected in favor of explicit range operations', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const cases = [
    ['italic', 'xlsx.range.set_text_style'],
    ['align:left', 'xlsx.range.set_alignment'],
    ['font-family:Aptos', 'xlsx.range.set_font'],
    ['fill:#DDEBF7', 'xlsx.range.set_fill'],
    ['border:all:#4472C4', 'xlsx.range.set_border'],
    ['cell-style:good', 'xlsx.range.apply_cell_style'],
    ['format-painter', 'explicit xlsx.range style operations'],
    ['format:0.00%', 'xlsx.range.set_number_format'],
    ['decimal-inc', 'xlsx.range.set_number_format'],
    ['merge:center', 'xlsx.range.merge'],
    ['clear-all', 'xlsx.range.clear'],
    ['fill-down', 'xlsx.range.fill'],
    ['sort:asc', 'xlsx.range.sort'],
    ['sort-custom:1:0a,1d', 'xlsx.range.sort_custom'],
    ['remove-duplicates:1', 'xlsx.range.remove_duplicates'],
    ['autofn:SUM', 'xlsx.formula.insert_aggregate'],
    ['flash-fill', 'xlsx.range.flash_fill'],
    ['text-to-columns:4', 'xlsx.range.text_to_columns'],
    ['row-height:24.75', 'xlsx.row.set_height'],
    ['col-width:12.5', 'xlsx.column.set_width'],
    ['freeze-here', 'xlsx.sheet.set_freeze'],
    ['freeze-top-row', 'xlsx.sheet.set_freeze'],
    ['freeze-first-col', 'xlsx.sheet.set_freeze'],
    ['unfreeze', 'xlsx.sheet.set_freeze'],
    ['toggle-gridlines', 'xlsx.sheet.set_gridlines'],
    ['toggle-show-formulas', 'xlsx.sheet.set_formula_view'],
    ['page-layout:margins:wide', 'xlsx.sheet.set_page_margins'],
    ['page-layout:orientation:landscape', 'xlsx.sheet.set_page_orientation'],
    ['page-layout:paper:9', 'xlsx.sheet.set_paper_size'],
    ['page-layout:fit-width:2', 'xlsx.sheet.set_fit_to_pages'],
    ['page-layout:fit-height:3', 'xlsx.sheet.set_fit_to_pages'],
    ['page-layout:print-gridlines:1', 'xlsx.sheet.set_print_gridlines'],
    ['page-layout:print-headings:1', 'xlsx.sheet.set_print_headings'],
    ['page-layout:print-area:set', 'xlsx.sheet.set_print_area'],
    ['page-layout:print-area:clear', 'xlsx.sheet.set_print_area'],
    ['page-layout:print-titles:first-row', 'xlsx.sheet.set_print_titles'],
    ['page-layout:print-titles:set', 'xlsx.sheet.set_print_titles'],
    ['page-layout:print-titles:clear', 'xlsx.sheet.set_print_titles'],
    ['page-layout:scale:80', 'xlsx.sheet.set_print_scale'],
    ['link-set:https%3A%2F%2Fexample.com', 'xlsx.hyperlink.set'],
    ['link-remove', 'xlsx.hyperlink.remove'],
    ['format-as-table:TableStyleMedium2', 'xlsx.table.add'],
    ['sparkline:column', 'xlsx.sparkline.add'],
    ['outline-group:rows', 'xlsx.outline.set_level'],
    ['outline-hide-detail:cols', 'xlsx.outline.set_detail_visibility'],
    ['insert-checkbox', 'xlsx.range.set_checkbox'],
    ['insert-symbol', 'xlsx.cell.set_value'],
    ['import-csv', 'xlsx.range.set_values'],
    ['cellprot:locked-on:hidden-off', 'xlsx.range.set_protection'],
    ['sheet-protect', 'xlsx.sheet.set_protection'],
    ['filter-toggle', 'xlsx.range.set_filter'],
    ['filter-clear', 'xlsx.range.clear_filter_criteria'],
    ['filter-advanced', 'xlsx.range.set_custom_filter'],
    ['insert-sheet', 'xlsx.sheet.add'],
    ['insert-row-here', 'xlsx.row.insert'],
    ['delete-row-here', 'xlsx.row.delete'],
    ['insert-col-here', 'xlsx.column.insert'],
    ['delete-col-here', 'xlsx.column.delete'],
    ['undo', 'xlsx.history.undo'],
    ['redo', 'xlsx.history.redo'],
    ['paste-special:value', 'xlsx.range.copy_values'],
    ['paste-special:formula', 'xlsx.range.copy_formulas'],
    ['paste-special:format', 'xlsx.range.copy_formats'],
    ['paste-special:col-width', 'xlsx.column.copy_widths'],
    ['paste-special:besides-border', 'xlsx.range.copy_without_borders'],
    ['copy', 'explicit source/destination XLSX operations'],
    ['cut', 'explicit source/destination XLSX operations'],
    ['paste', 'explicit source/destination XLSX operations'],
  ] as const
  await page.evaluate((commands) => {
    for (const [index, [command]] of commands.entries()) {
      window.__codexVisualHost.commands.push({
        commandId: `xlsx-legacy-style-${index}`,
        baseRevision: 0,
        operation: 'ribbon_command',
        arguments: { command },
      })
    }
  }, cases)

  for (const [index] of cases.entries()) {
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-legacy-style-${index}`,
        ),
      )
      .toMatchObject({
        ok: false,
        error: 'unsupported_operation',
        message: 'Unsupported XLSX operation: ribbon_command',
      })
  }
})

test('the XLSX range-style registry operations share state, undo, and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-styles.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Style me'),
  })

  const commands = [
    {
      operation: 'xlsx.range.set_alignment',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        alignment: {
          horizontal: 'center',
          wrap: true,
          indent: 2,
          rotation: { mode: 'angle', degrees: 45 },
        },
        fields: ['horizontal', 'wrap', 'indent', 'rotation'],
      },
    },
    {
      operation: 'xlsx.range.set_font',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        font: { family: 'Aptos', size: 14, color: '#44546A' },
        fields: ['family', 'size', 'color'],
      },
    },
    {
      operation: 'xlsx.range.set_fill',
      arguments: { sheet: 'Sheet1', range: 'A1', color: '#DDEBF7' },
    },
    {
      operation: 'xlsx.range.set_border',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1',
        border: { preset: 'outer', lineStyle: 'medium', color: '#4472C4' },
      },
    },
    {
      operation: 'xlsx.range.apply_cell_style',
      arguments: { sheet: 'Sheet1', range: 'A1', preset: 'input' },
    },
  ] as const

  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-registry-style-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-registry-style-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({
      selection: {
        activeCell: {
          style: {
            fontFamily: 'Aptos',
            fontSize: 14,
            horizontalAlignment: 'center',
            wrap: true,
            indent: 2,
            textRotation: 45,
            fontColor: '#3F3F76',
            fillColor: '#FFCC99',
          },
        },
      },
    })

  await workbookUndoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({ selection: { activeCell: { style: { fillColor: '#DDEBF7' } } } })
  await workbookRedoButton(editor).click()
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments))
    .toMatchObject({ selection: { activeCell: { style: { fillColor: '#FFCC99' } } } })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const stylesXml = await zip.file('xl/styles.xml')!.async('text')
  expect(stylesXml).toContain('Aptos')
  expect(stylesXml).toContain('FFCC99')
  expect(stylesXml).toContain('3F3F76')
  expect(stylesXml).toContain('7F7F7F')
  expect(stylesXml).toMatch(/<alignment\b[^>]*horizontal="center"[^>]*wrapText="1"/)
})

test('the XLSX number-format, merge, clear, and fill registry operations share state, undo, and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-range-actions.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  const commands = [
    {
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:D2',
        values: [
          [12, 'merge', 'source', 'clear'],
          [34, 'keep', 'destination', 'keep'],
        ],
      },
    },
    {
      operation: 'xlsx.range.set_number_format',
      arguments: { sheet: 'Sheet1', range: 'A1:A2', pattern: '0.0000' },
    },
    {
      operation: 'xlsx.range.fill',
      arguments: { sheet: 'Sheet1', range: 'C1:C2', direction: 'down' },
    },
    {
      operation: 'xlsx.range.merge',
      arguments: { sheet: 'Sheet1', range: 'A1:B1', mode: 'cells' },
    },
    {
      operation: 'xlsx.range.clear',
      arguments: { sheet: 'Sheet1', range: 'D1', scope: 'contents' },
    },
  ] as const

  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-registry-range-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-registry-range-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })

    if (command.operation === 'xlsx.range.set_number_format') {
      await expect
        .poll(() =>
          page.evaluate(() => {
            const selection = window.__codexVisualHost.lastPollArguments?.selection as
              { activeCell?: { style?: { numberFormat?: string } } } | undefined
            return selection?.activeCell?.style?.numberFormat
          }),
        )
        .toBe('0.0000')
    }
  }

  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBeNull()
  await workbookUndoButton(editor).click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('clear')
  await workbookRedoButton(editor).click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBeNull()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  const stylesXml = await zip.file('xl/styles.xml')!.async('text')
  const c2Xml = sheetXml.match(/<c r="C2"[^>]*>[\s\S]*?<\/c>/)?.[0] ?? ''
  expect(c2Xml).toContain('source')
  expect(sheetXml).not.toContain('destination')
  expect(sheetXml).not.toContain('clear')
  expect(sheetXml).toMatch(/<mergeCell\b[^>]*ref="A1:B1"/)
  expect(stylesXml).toContain('formatCode="0.0000"')
})

test('the XLSX sort and remove-duplicates registry operations share state, undo, and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-sort-dedupe.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  const commands = [
    {
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C5',
        values: [
          ['Name', 'Score', 'Team'],
          ['Bravo', 2, 'B'],
          ['Alpha', 3, 'A'],
          ['Charlie', 1, 'C'],
          ['Alpha', 3, 'A'],
        ],
      },
    },
    {
      operation: 'xlsx.range.sort',
      arguments: { sheet: 'Sheet1', range: 'A2:C5', direction: 'asc' },
    },
    {
      operation: 'xlsx.range.sort_custom',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C5',
        keys: [
          { column: 'B', direction: 'asc' },
          { column: 'A', direction: 'asc' },
        ],
        hasHeader: true,
      },
    },
    {
      operation: 'xlsx.range.remove_duplicates',
      arguments: { sheet: 'Sheet1', range: 'A1:C5', hasHeader: true },
    },
  ] as const

  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-registry-sort-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-registry-sort-${index}`,
        ),
      )
      .toMatchObject({
        ok: true,
        revision: index + 1,
        ...(command.operation === 'xlsx.range.remove_duplicates' ? { output: { removed: 1 } } : {}),
      })
  }

  const canvas = editor.locator('canvas[id^="univer-sheet-main-canvas_"]')
  await canvas.click({ position: { x: 70, y: 135 } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'A5', value: null })

  await workbookUndoButton(editor).click()
  await canvas.click({ position: { x: 70, y: 135 } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('Alpha')
  await workbookRedoButton(editor).click()
  await canvas.click({ position: { x: 70, y: 135 } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBeNull()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toMatch(/<c\b[^>]*\br="A2"[^>]*>[\s\S]*?Charlie[\s\S]*?<\/c>/)
  expect(sheetXml).toMatch(/<c\b[^>]*\br="A3"[^>]*>[\s\S]*?Bravo[\s\S]*?<\/c>/)
  expect(sheetXml).toMatch(/<c\b[^>]*\br="A4"[^>]*>[\s\S]*?Alpha[\s\S]*?<\/c>/)
  expect(sheetXml).toMatch(/<c\b[^>]*\br="A5"[^>]*\/>/)
  expect(sheetXml.match(/Alpha/g)).toHaveLength(1)
})

test('the XLSX filter registry operation and Ribbon share undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-filter.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  const commands = [
    {
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C4',
        values: [
          ['Name', 'Score', 'Team'],
          ['Alpha', 3, 'A'],
          ['Bravo', 2, 'B'],
          ['Charlie', 1, 'C'],
        ],
      },
    },
    {
      operation: 'xlsx.range.set_filter',
      arguments: { sheet: 'Sheet1', range: 'A1:C4', enabled: true },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-registry-filter-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-registry-filter-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toContain('<autoFilter')

  await editor.getByRole('button', { name: '数据', exact: true }).click()
  await editor.locator('.ribbon-tool.large').filter({ hasText: '筛选' }).click()
  await expect(workbookRedoButton(editor)).toBeDisabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()

  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<autoFilter\b[^>]*\bref="A1:C4"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-filter-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-registry-filter-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened filter save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-registry-filter-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toMatch(/<autoFilter\b[^>]*\bref="A1:C4"/)
})

test('the XLSX filter criteria operations and retained Data controls share undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-filter-criteria.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  const commands = [
    {
      operation: 'xlsx.range.set_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C5',
        values: [
          ['Name', 'Score', 'Team'],
          ['Alpha', 3, 'A'],
          ['Bravo', 2, 'B'],
          ['Charlie', 1, 'C'],
          ['Delta', 4, 'A'],
        ],
      },
    },
    {
      operation: 'xlsx.range.set_filter',
      arguments: { sheet: 'Sheet1', range: 'A1:C5', enabled: true },
    },
    {
      operation: 'xlsx.range.set_filter_values',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C5',
        column: 'C',
        values: ['A', 'C'],
        includeBlank: false,
      },
    },
    {
      operation: 'xlsx.range.set_custom_filter',
      arguments: {
        sheet: 'Sheet1',
        range: 'A1:C5',
        column: 'B',
        conjunction: 'and',
        conditions: [
          { operator: 'greaterThanOrEqual', value: '2' },
          { operator: 'lessThanOrEqual', value: '3' },
        ],
      },
    },
  ] as const
  for (const [index, command] of commands.entries()) {
    await page.evaluate(
      ({ index, command }) => {
        window.__codexVisualHost.commands.push({
          commandId: `xlsx-registry-filter-criteria-${index}`,
          baseRevision: index,
          operation: command.operation,
          arguments: command.arguments,
        })
      },
      { index, command },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (commandId) =>
            window.__codexVisualHost.acknowledgements.find(
              (entry) => entry.commandId === commandId,
            ),
          `xlsx-registry-filter-criteria-${index}`,
        ),
      )
      .toMatchObject({ ok: true, revision: index + 1 })
  }

  await workbookUndoButton(editor).click()
  await workbookRedoButton(editor).click()
  await editor.getByRole('button', { name: '数据', exact: true }).click()
  await editor.locator('button[data-tip="清除筛选条件"]').click()
  await workbookUndoButton(editor).click()

  await editor.getByRole('button', { name: '高级', exact: true }).click()
  const dialog = editor.getByRole('dialog', { name: '高级筛选' })
  await expect(dialog).toBeVisible()
  await dialog.locator('select').nth(0).selectOption('1')
  await dialog.locator('select').nth(1).selectOption('greaterThanOrEqual')
  await dialog.locator('input').nth(0).fill('1')
  await dialog.locator('select').nth(2).selectOption('lessThanOrEqual')
  await dialog.locator('input').nth(3).fill('4')
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeHidden()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(savedBytes)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('<autoFilter ref="A1:C5">')
  expect(sheetXml).toContain(
    '<filterColumn colId="1"><customFilters and="1">' +
      '<customFilter operator="greaterThanOrEqual" val="1"/>' +
      '<customFilter operator="lessThanOrEqual" val="4"/>' +
      '</customFilters></filterColumn>',
  )
  expect(sheetXml).toContain(
    '<filterColumn colId="2"><filters><filter val="A"/><filter val="C"/></filters></filterColumn>',
  )
  expect(sheetXml).toMatch(/<row\b[^>]*\br="3"[^>]*\bhidden="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-filter-criteria-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: savedBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-registry-filter-criteria-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened criteria save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-registry-filter-criteria-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('<filterColumn colId="1"><customFilters and="1">')
  expect(reopenedSheetXml).toContain(
    '<filterColumn colId="2"><filters><filter val="A"/><filter val="C"/></filters></filterColumn>',
  )
})

test('the XLSX row-height registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-row-height.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Sized row'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-row-height',
      baseRevision: 0,
      operation: 'xlsx.row.set_height',
      arguments: { sheet: 'Sheet1', row: 1, count: 2, heightPoints: 24.75 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-row-height',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', row: 1, count: 2, heightPoints: 24.75 },
    })

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<row\b(?=[^>]*\br="1")(?=[^>]*\bht="24\.75")/)
  expect(redoSheetXml).toMatch(/<row\b(?=[^>]*\br="2")(?=[^>]*\bht="24\.75")/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-row-height-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await expect(reopened.locator('.workbook-status')).toContainText(
    'registry-row-height-reopened.xlsx',
  )
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-row-height-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened row-height save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-row-height-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('ht="24.75"')
})

test('the XLSX column-width registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-column-width.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Sized column'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-column-width',
      baseRevision: 0,
      operation: 'xlsx.column.set_width',
      arguments: { sheet: 'Sheet1', column: 'C', count: 2, widthCharacters: 12.5 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-column-width',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', column: 'C', count: 2, widthCharacters: 12.5 },
    })

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(
    /<col\b(?=[^>]*\bmin="3")(?=[^>]*\bmax="3")(?=[^>]*\bwidth="12\.5")(?=[^>]*\bcustomWidth="1")/,
  )
  expect(redoSheetXml).toMatch(
    /<col\b(?=[^>]*\bmin="4")(?=[^>]*\bmax="4")(?=[^>]*\bwidth="12\.5")(?=[^>]*\bcustomWidth="1")/,
  )

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-column-width-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-column-width-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened column-width save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-column-width-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('width="12.5"')
})

test('the XLSX freeze registry operation shares user undo and saved output', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-freeze.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Frozen sheet'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-freeze',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_freeze',
      arguments: { sheet: 'Sheet1', frozenRows: 2, frozenColumns: 1 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-freeze',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', frozenRows: 2, frozenColumns: 1 },
    })

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(
    /<pane\b(?=[^>]*\bxSplit="1")(?=[^>]*\bySplit="2")(?=[^>]*\btopLeftCell="B3")(?=[^>]*\bstate="frozen")/,
  )

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-freeze-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-freeze-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened freeze save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-freeze-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('topLeftCell="B3"')
})

test('the XLSX gridline registry operation shares user undo and saved output', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-gridlines.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Gridlines'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-gridlines',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_gridlines',
      arguments: { sheet: 'Sheet1', visible: false },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-gridlines',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', visible: false },
    })

  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<sheetView\b[^>]*\bshowGridLines="0"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-gridlines-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-gridlines-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened gridline save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-gridlines-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('showGridLines="0"')
})

test('a command during the first file open edits the selected workbook after cold start', async ({ page }) => {
  await page.addInitScript(() => {
    if (window === window.parent) return
    const waitFor = (event: string) => new Promise<void>((resolve) =>
      window.addEventListener(event, () => resolve(), { once: true }),
    )
    const blank = waitFor('allow-blank-workbook')
    const file = waitFor('allow-file-read')
    const observer = new MutationObserver(() => {
      if (!window.desktopApi) return
      observer.disconnect()
      const create = window.desktopApi.createBlankWorkbook.bind(window.desktopApi)
      window.desktopApi.createBlankWorkbook = async (...args) => {
        await blank
        return create(...args)
      }
    })
    observer.observe(document, { childList: true, subtree: true })
    const read = File.prototype.arrayBuffer
    File.prototype.arrayBuffer = async function () {
      if (this.name === 'cold-open.xlsx') await file
      return read.call(this)
    }
  })
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
  const editor = page.frameLocator('#editor-frame')
  const body = editor.locator('body')
  await expect(editor.locator('.xlsx-blank-backing-guard')).toBeAttached()
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'cold-open.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Selected workbook'),
  })
  await body.evaluate(() => window.dispatchEvent(new Event('allow-blank-workbook')))
  await expect(editor.locator('.xlsx-blank-backing-guard')).toHaveCount(0)
  await page.evaluate(() => window.__codexVisualHost.commands.push({
    commandId: 'edit-first-file', baseRevision: 0,
    operation: 'xlsx.cell.set_value', arguments: { sheet: 'Sheet1', address: 'B2', value: 731 },
  }))
  await page.waitForFunction(() => window.__codexVisualHost.commands.length === 0)
  await body.evaluate(() => new Promise<void>(resolve =>
    requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
  ))
  const acknowledgement = () => page.evaluate(() => window.__codexVisualHost.acknowledgements
    .find(entry => entry.commandId === 'edit-first-file'))
  expect(await acknowledgement()).toBeUndefined()
  await body.evaluate(() => window.dispatchEvent(new Event('allow-file-read')))
  await expect.poll(acknowledgement).toMatchObject({ ok: true, revision: 1, fileName: 'cold-open.xlsx' })
  await expect(editor.locator('.workbook-status')).toContainText('cold-open.xlsx')
  await workbookUndoButton(editor).click()
  await workbookRedoButton(editor).click()
  const [download] = await Promise.all([page.waitForEvent('download'), workbookSaveButton(editor).click()])
  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then(fs => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(xml).toContain('Selected workbook')
  expect(xml).toMatch(/<c\b[^>]*r="B2"[^>]*>\s*<v>731<\/v>/)
})

test('a command after Save waits for the reopened workbook history to settle', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'save-readiness.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before save'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('save-readiness.xlsx')
  await page.evaluate(() => window.__codexVisualHost.commands.push({
    commandId: 'before-delayed-save', baseRevision: 0,
    operation: 'xlsx.cell.set_value', arguments: { sheet: 'Sheet1', address: 'B2', value: 'Dirty' },
  }))
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.acknowledgements.find(
    (entry) => entry.commandId === 'before-delayed-save',
  ))).toMatchObject({ ok: true })
  await editor.locator('body').evaluate(() => {
    const w = window as typeof window & {
      releaseSaveLoads?: () => void; heldSaveLoads?: number; releaseSaveResponse?: () => void
    }
    const originalSave = window.desktopApi.saveWorkbookEdits.bind(window.desktopApi)
    const originalRead = window.desktopApi.readWorkbookRange.bind(window.desktopApi)
    window.desktopApi.saveWorkbookEdits = async (...args) => {
      const result = await originalSave(...args)
      const callbacks: Array<() => void> = []
      w.heldSaveLoads = 0
      window.desktopApi.readWorkbookRange = async (...args) => {
        await new Promise<void>((resolve) => {
          callbacks.push(resolve)
          w.heldSaveLoads = callbacks.length
        })
        return originalRead(...args)
      }
      w.releaseSaveLoads = () => {
        window.desktopApi.readWorkbookRange = originalRead
        for (const callback of callbacks) callback()
      }
      await new Promise<void>((resolve) => { w.releaseSaveResponse = resolve })
      return result
    }
  })
  const download = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  await download
  await expect.poll(() => editor.locator('body').evaluate(() =>
    typeof (window as typeof window & { releaseSaveResponse?: () => void }).releaseSaveResponse,
  )).toBe('function')
  await page.evaluate(() => window.__codexVisualHost.commands.push({
    commandId: 'after-delayed-save', baseRevision: 1,
    operation: 'xlsx.sheet.set_formula_view', arguments: { sheet: 'Sheet1', enabled: true },
  }))
  // Give the mounted command poll a chance to receive work while reopen is held.
  await page.waitForTimeout(500)
  expect(await page.evaluate(() => window.__codexVisualHost.acknowledgements.some(
    (entry) => entry.commandId === 'after-delayed-save',
  ))).toBe(false)
  await editor.locator('body').evaluate(() =>
    (window as typeof window & { releaseSaveResponse?: () => void }).releaseSaveResponse!(),
  )
  await expect.poll(() => editor.locator('body').evaluate(() =>
    (window as typeof window & { heldSaveLoads?: number }).heldSaveLoads ?? 0,
  )).toBeGreaterThan(0)
  await page.waitForTimeout(500)
  expect(await page.evaluate(() => window.__codexVisualHost.acknowledgements.some(
    (entry) => entry.commandId === 'after-delayed-save',
  ))).toBe(false)
  await editor.locator('body').evaluate(() =>
    (window as typeof window & { releaseSaveLoads?: () => void }).releaseSaveLoads!(),
  )
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.acknowledgements.find(
    (entry) => entry.commandId === 'after-delayed-save',
  ))).toMatchObject({ ok: true })
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
})

test('the XLSX formula-view registry operation shares user undo and saved output', async ({
  page,
}) => {
  test.slow()
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-formula-view.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Formula view'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-formula-view',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_formula_view',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-formula-view',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', enabled: true },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toContain('showFormulas')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-formula-view-redo-cycle',
      baseRevision: 1,
      operation: 'xlsx.sheet.set_formula_view',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-formula-view-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<sheetView\b[^>]*\bshowFormulas="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-formula-view-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  // File input dispatch is not completion of the native asynchronous open.
  await expect(reopened.locator('.workbook-status')).toContainText(
    'registry-formula-view-reopened.xlsx',
  )
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-formula-view-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened formula-view save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-formula-view-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('showFormulas="1"')
})

test('the XLSX page-orientation registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-page-orientation.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Page orientation'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-orientation',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_page_orientation',
      arguments: { sheet: 'Sheet1', orientation: 'landscape' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-orientation',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', orientation: 'landscape' },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-orientation-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-orientation-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<pageSetup\b[^>]*\borientation=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-orientation-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_page_orientation',
      arguments: { sheet: 'Sheet1', orientation: 'landscape' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-orientation-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<pageSetup\b[^>]*\borientation="landscape"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-page-orientation-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-orientation-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened orientation save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-orientation-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('orientation="landscape"')
})

test('the XLSX page-margins registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-page-margins.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Page margins'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-margins',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_page_margins',
      arguments: { sheet: 'Sheet1', margins: 'wide' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-margins',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', margins: 'wide' },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-margins-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-margins-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toContain('<pageMargins')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-margins-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_page_margins',
      arguments: { sheet: 'Sheet1', margins: 'wide' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-margins-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(
    /<pageMargins\b(?=[^>]*\bleft="1")(?=[^>]*\bright="1")(?=[^>]*\btop="1")(?=[^>]*\bbottom="1")(?=[^>]*\bheader="0\.5")(?=[^>]*\bfooter="0\.5")/,
  )

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-page-margins-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-page-margins-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened margins save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-page-margins-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('left="1"')
})

test('the XLSX paper-size registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-paper-size.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Paper size'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-paper-size',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_paper_size',
      arguments: { sheet: 'Sheet1', paperSize: 9 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-paper-size',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', paperSize: 9 },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-paper-size-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-paper-size-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<pageSetup\b[^>]*\bpaperSize=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-paper-size-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_paper_size',
      arguments: { sheet: 'Sheet1', paperSize: 9 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-paper-size-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<pageSetup\b[^>]*\bpaperSize="9"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-paper-size-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-paper-size-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened paper-size save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-paper-size-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toContain('paperSize="9"')
})

test('the XLSX fit-to-pages registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-fit-to-pages.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Fit to pages'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-fit-to-pages',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_fit_to_pages',
      arguments: { sheet: 'Sheet1', widthPages: 2, heightPages: 3 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-fit-to-pages',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', widthPages: 2, heightPages: 3 },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-fit-to-pages-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-fit-to-pages-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<pageSetup\b[^>]*\bfitTo(?:Width|Height)=/)
  expect(undoSheetXml).not.toMatch(/<pageSetUpPr\b[^>]*\bfitToPage=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-fit-to-pages-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_fit_to_pages',
      arguments: { sheet: 'Sheet1', widthPages: 2, heightPages: 3 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-fit-to-pages-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  await expect(workbookUndoButton(editor)).toBeEnabled()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<pageSetup\b(?=[^>]*\bfitToWidth="2")(?=[^>]*\bfitToHeight="3")/)
  expect(redoSheetXml).toMatch(/<pageSetUpPr\b[^>]*\bfitToPage="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-fit-to-pages-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-fit-to-pages-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened fit-to-pages save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-fit-to-pages-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toMatch(
    /<pageSetup\b(?=[^>]*\bfitToWidth="2")(?=[^>]*\bfitToHeight="3")/,
  )
  expect(reopenedSheetXml).toMatch(/<pageSetUpPr\b[^>]*\bfitToPage="1"/)
})

test('the XLSX print-scale registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-scale.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithFitToPages('Print scale'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-scale',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_scale',
      arguments: { sheet: 'Sheet1', scalePercent: 80 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-scale',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', scalePercent: 80 },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-scale-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-scale-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).toMatch(/<pageSetUpPr\b[^>]*\bfitToPage="1"/)
  expect(undoSheetXml).not.toMatch(/<pageSetup\b[^>]*\bscale=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-scale-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_print_scale',
      arguments: { sheet: 'Sheet1', scalePercent: 80 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-scale-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<pageSetup\b[^>]*\bscale="80"/)
  expect(redoSheetXml).not.toMatch(/<pageSetUpPr\b[^>]*\bfitToPage=/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-scale-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-scale-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened print-scale save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-scale-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toMatch(/<pageSetup\b[^>]*\bscale="80"/)
  expect(reopenedSheetXml).not.toMatch(/<pageSetUpPr\b[^>]*\bfitToPage=/)
})

test('the XLSX print-gridline registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-gridlines.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print gridlines'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-gridlines',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_gridlines',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-gridlines',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', enabled: true },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-gridlines-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-gridlines-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<printOptions\b[^>]*\bgridLines=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-gridlines-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_print_gridlines',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-gridlines-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<printOptions\b[^>]*\bgridLines="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-gridlines-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-gridlines-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened print-gridline save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-gridlines-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toMatch(/<printOptions\b[^>]*\bgridLines="1"/)
})

test('the retained print-gridline Ribbon control shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-gridlines.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print gridlines'),
  })

  await editor.getByRole('button', { name: '页面布局', exact: true }).click()
  const printGridlines = editor.locator('button[data-tip="打印网格线"]')
  await printGridlines.click()
  await expect(editor.locator('.workbook-status')).toContainText('将打印网格线')
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-ribbon-print-gridlines-undo-persist',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-ribbon-print-gridlines-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<printOptions\b[^>]*\bgridLines=/)

  await printGridlines.click()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<printOptions\b[^>]*\bgridLines="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-gridlines-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(reopened.locator('button[data-tip="打印网格线"] i.check-box')).toHaveText('✓')
  await reopened.locator('button[data-tip="打印网格线"]').click()
  const disabledDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const disabledPath = await (await disabledDownloadPromise).path()
  expect(disabledPath).not.toBeNull()
  const disabledZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(disabledPath!)),
  )
  const disabledSheetXml = await disabledZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(disabledSheetXml).not.toMatch(/<printOptions\b[^>]*\bgridLines=/)
})

test('the XLSX print-heading registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-headings.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print headings'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-headings',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_headings',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-headings',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', enabled: true },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-headings-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-headings-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<printOptions\b[^>]*\bheadings=/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-headings-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_print_headings',
      arguments: { sheet: 'Sheet1', enabled: true },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-headings-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<printOptions\b[^>]*\bheadings="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-headings-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-headings-reopened-touch',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B2', value: 'Reopened print-heading save' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-headings-reopened-touch',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const reopenedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const reopenedPath = await (await reopenedDownloadPromise).path()
  expect(reopenedPath).not.toBeNull()
  const reopenedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(reopenedPath!)),
  )
  const reopenedSheetXml = await reopenedZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(reopenedSheetXml).toMatch(/<printOptions\b[^>]*\bheadings="1"/)
})

test('the retained print-heading Ribbon control shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-headings.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print headings'),
  })

  await editor.getByRole('button', { name: '页面布局', exact: true }).click()
  const printHeadings = editor.locator('button[data-tip="打印行号列标"]')
  await printHeadings.click()
  await expect(editor.locator('.workbook-status')).toContainText('将打印行号列标')
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-ribbon-print-headings-undo-persist',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-ribbon-print-headings-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoSheetXml = await undoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(undoSheetXml).not.toMatch(/<printOptions\b[^>]*\bheadings=/)

  await printHeadings.click()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoSheetXml = await redoZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(redoSheetXml).toMatch(/<printOptions\b[^>]*\bheadings="1"/)

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-headings-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(reopened.locator('button[data-tip="打印行号列标"] i.check-box')).toHaveText('✓')
  await reopened.locator('button[data-tip="打印行号列标"]').click()
  const disabledDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const disabledPath = await (await disabledDownloadPromise).path()
  expect(disabledPath).not.toBeNull()
  const disabledZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(disabledPath!)),
  )
  const disabledSheetXml = await disabledZip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(disabledSheetXml).not.toMatch(/<printOptions\b[^>]*\bheadings=/)
})

test('the XLSX print-area registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-area.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print area'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-area',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_area',
      arguments: { sheet: 'Sheet1', range: 'B2:D8' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-area',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', range: 'B2:D8' },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-area-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-area-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoWorkbookXml = await undoZip.file('xl/workbook.xml')!.async('text')
  expect(undoWorkbookXml).not.toContain('_xlnm.Print_Area')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-area-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_print_area',
      arguments: { sheet: 'Sheet1', range: 'B2:D8' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-area-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoWorkbookXml = await redoZip.file('xl/workbook.xml')!.async('text')
  expect(redoWorkbookXml).toContain('_xlnm.Print_Area')
  expect(redoWorkbookXml).toContain("'Sheet1'!$B$2:$D$8")

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-area-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '打印区域' }),
  ).toHaveAttribute('data-tip', /B2:D8/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-area-clear',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_area',
      arguments: { sheet: 'Sheet1', range: null },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-area-clear',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', range: null },
    })
  const clearedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const clearedPath = await (await clearedDownloadPromise).path()
  expect(clearedPath).not.toBeNull()
  const clearedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(clearedPath!)),
  )
  const clearedWorkbookXml = await clearedZip.file('xl/workbook.xml')!.async('text')
  expect(clearedWorkbookXml).not.toContain('_xlnm.Print_Area')
})

test('the XLSX print-title registry operation shares user undo and saved output', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-titles.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print titles'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-titles',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_titles',
      arguments: { sheet: 'Sheet1', rows: '2:8' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-titles',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', rows: '2:8' },
    })

  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-titles-undo-persist',
      baseRevision: 1,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-titles-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoWorkbookXml = await undoZip.file('xl/workbook.xml')!.async('text')
  expect(undoWorkbookXml).not.toContain('_xlnm.Print_Titles')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-titles-redo-cycle',
      baseRevision: 2,
      operation: 'xlsx.sheet.set_print_titles',
      arguments: { sheet: 'Sheet1', rows: '2:8' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-titles-redo-cycle',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoWorkbookXml = await redoZip.file('xl/workbook.xml')!.async('text')
  expect(redoWorkbookXml).toContain('_xlnm.Print_Titles')
  expect(redoWorkbookXml).toContain("'Sheet1'!$2:$8")

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'registry-print-titles-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '打印标题' }),
  ).toHaveAttribute('data-tip', /2:8/)

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-sheet-print-titles-clear',
      baseRevision: 0,
      operation: 'xlsx.sheet.set_print_titles',
      arguments: { sheet: 'Sheet1', rows: null },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-sheet-print-titles-clear',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', rows: null },
    })
  const clearedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const clearedPath = await (await clearedDownloadPromise).path()
  expect(clearedPath).not.toBeNull()
  const clearedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(clearedPath!)),
  )
  const clearedWorkbookXml = await clearedZip.file('xl/workbook.xml')!.async('text')
  expect(clearedWorkbookXml).not.toContain('_xlnm.Print_Titles')
})

test('the retained print-title Ribbon menu shares user undo and saved output', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-titles.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print titles'),
  })

  await editor.getByRole('button', { name: '页面布局', exact: true }).click()
  await editor.getByRole('button', { name: '打印标题' }).click()
  await editor.getByRole('option', { name: '重复第 1 行' }).click()
  await expect(editor.locator('.workbook-status')).toContainText('第 1 行将在每页顶端重复')
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-ribbon-print-titles-undo-persist',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-ribbon-print-titles-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoWorkbookXml = await undoZip.file('xl/workbook.xml')!.async('text')
  expect(undoWorkbookXml).not.toContain('_xlnm.Print_Titles')

  const nameBox = editor.getByRole('textbox', { name: 'Name Box' })
  await nameBox.fill('B2:D8')
  await nameBox.press('Enter')
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { range?: string } | undefined
        return selection?.range
      }),
    )
    .toBe('B2:D8')
  await editor.getByRole('button', { name: '打印标题' }).click()
  await editor.getByRole('option', { name: '重复所选行' }).click()
  await expect(editor.locator('.workbook-status')).toContainText('第 2:8 行将在每页顶端重复')
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoWorkbookXml = await redoZip.file('xl/workbook.xml')!.async('text')
  expect(redoWorkbookXml).toContain('_xlnm.Print_Titles')
  expect(redoWorkbookXml).toContain("'Sheet1'!$2:$8")

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-titles-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '打印标题' }),
  ).toHaveAttribute('data-tip', /2:8/)
  await reopened.getByRole('button', { name: '打印标题' }).click()
  await reopened.getByRole('option', { name: '清除打印标题' }).click()
  await expect(reopened.locator('.workbook-status')).toContainText('打印标题已清除')
  const clearedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const clearedPath = await (await clearedDownloadPromise).path()
  expect(clearedPath).not.toBeNull()
  const clearedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(clearedPath!)),
  )
  const clearedWorkbookXml = await clearedZip.file('xl/workbook.xml')!.async('text')
  expect(clearedWorkbookXml).not.toContain('_xlnm.Print_Titles')
})

test('the retained print-area Ribbon menu shares user undo and saved output', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-area.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Print area'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('ribbon-print-area.xlsx')

  const nameBox = editor.getByRole('textbox', { name: 'Name Box' })
  await nameBox.fill('B2:D8')
  await nameBox.press('Enter')
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { range?: string } | undefined
        return selection?.range
      }),
    )
    .toBe('B2:D8')
  await editor.getByRole('button', { name: '页面布局', exact: true }).click()
  await editor.getByRole('button', { name: '打印区域' }).click()
  await editor.getByRole('option', { name: '设置打印区域' }).click()
  await expect(editor.locator('.workbook-status')).toContainText('打印区域：B2:D8')
  await expect(workbookUndoButton(editor)).toBeEnabled()
  await workbookUndoButton(editor).click()

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-ribbon-print-area-undo-persist',
      baseRevision: 0,
      operation: 'xlsx.cell.set_value',
      arguments: { sheet: 'Sheet1', address: 'B1', value: 'Undo persisted' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-ribbon-print-area-undo-persist',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })
  const undoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const undoPath = await (await undoDownloadPromise).path()
  expect(undoPath).not.toBeNull()
  const undoZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(undoPath!)),
  )
  const undoWorkbookXml = await undoZip.file('xl/workbook.xml')!.async('text')
  expect(undoWorkbookXml).not.toContain('_xlnm.Print_Area')

  await nameBox.fill('B2:D8')
  await nameBox.press('Enter')
  await editor.getByRole('button', { name: '打印区域' }).click()
  await editor.getByRole('option', { name: '设置打印区域' }).click()
  await workbookUndoButton(editor).click()
  await expect(workbookRedoButton(editor)).toBeEnabled()
  await workbookRedoButton(editor).click()
  const redoDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const redoPath = await (await redoDownloadPromise).path()
  expect(redoPath).not.toBeNull()
  const redoBytes = await import('node:fs/promises').then((fs) => fs.readFile(redoPath!))
  const redoZip = await JSZip.loadAsync(redoBytes)
  const redoWorkbookXml = await redoZip.file('xl/workbook.xml')!.async('text')
  expect(redoWorkbookXml).toContain('_xlnm.Print_Area')
  expect(redoWorkbookXml).toContain("'Sheet1'!$B$2:$D$8")

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'ribbon-print-area-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: redoBytes,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '打印区域' }),
  ).toHaveAttribute('data-tip', /B2:D8/)
  await reopened.getByRole('button', { name: '打印区域' }).click()
  await reopened.getByRole('option', { name: '取消打印区域' }).click()
  await expect(reopened.locator('.workbook-status')).toContainText('打印区域已清除')
  const clearedDownloadPromise = page.waitForEvent('download')
  await workbookSaveButton(reopened).click()
  const clearedPath = await (await clearedDownloadPromise).path()
  expect(clearedPath).not.toBeNull()
  const clearedZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(clearedPath!)),
  )
  const clearedWorkbookXml = await clearedZip.file('xl/workbook.xml')!.async('text')
  expect(clearedWorkbookXml).not.toContain('_xlnm.Print_Area')
})

test('a user can insert a row and the shifted cells survive save and reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'insert-row.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Shift me'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('insert-row.xlsx')

  await editor.getByRole('button', { name: '插入行' }).click()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('r="A2"')
  expect(sheetXml).toContain('Shift me')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'insert-row-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await reopened
    .locator('canvas[id^="univer-sheet-main-canvas_"]')
    .click({ position: { x: 70, y: 55 } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'A2', value: 'Shift me' })
})

test('undo reverses a user row insertion in the subsequently saved XLSX', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'undo-insert-row.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Stay in A1'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('undo-insert-row.xlsx')

  await editor.getByRole('button', { name: '插入行' }).click()
  await workbookUndoButton(editor).click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { value?: unknown } } | undefined
        return selection?.activeCell?.value
      }),
    )
    .toBe('Stay in A1')

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-save-after-undo',
      baseRevision: 0,
      operation: 'xlsx.document.save',
      arguments: {},
    })
  })
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('r="A1"')
  expect(sheetXml).not.toContain('r="A2"')
  expect(sheetXml).toContain('Stay in A1')
})

test('an MCP row insertion updates the shared grid and survives save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-insert-rows.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Agent shifted'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('mcp-insert-rows.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-insert-rows',
      baseRevision: 0,
      operation: 'xlsx.row.insert',
      arguments: { sheet: 'Sheet1', row: 1, count: 2 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-insert-rows',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1, output: { sheet: 'Sheet1', row: 1, count: 2 } })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('r="A3"')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-insert-rows-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await reopened
    .locator('canvas[id^="univer-sheet-main-canvas_"]')
    .click({ position: { x: 70, y: 75 } })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'A3', value: 'Agent shifted' })
})

test('an MCP column insertion updates the shared grid and survives save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-insert-columns.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Move to B1'),
  })
  await expect(editor.locator('.workbook-status')).toContainText('mcp-insert-columns.xlsx')

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-insert-columns',
      baseRevision: 0,
      operation: 'xlsx.column.insert',
      arguments: { sheet: 'Sheet1', column: 'A', count: 1 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-insert-columns',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 1,
      output: { sheet: 'Sheet1', column: 'A', count: 1 },
    })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('r="B1"')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-insert-columns-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await reopened
    .locator('canvas[id^="univer-sheet-main-canvas_"]')
    .click({ position: { x: 70, y: 35 } })
  await page.keyboard.press('ArrowRight')
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address?: string; value?: unknown } } | undefined
        return selection?.activeCell
      }),
    )
    .toMatchObject({ address: 'B1', value: 'Move to B1' })
})

test('MCP row and column deletion share the community journal and saved package', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'mcp-delete-axes.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push(
      {
        commandId: 'xlsx-seed-delete-axes',
        baseRevision: 0,
        operation: 'xlsx.range.set_values',
        arguments: {
          sheet: 'Sheet1',
          range: 'A1:B2',
          values: [
            ['Drop row', 'Drop row'],
            ['Drop column', 'Keep'],
          ],
        },
      },
      {
        commandId: 'xlsx-delete-row',
        baseRevision: 1,
        operation: 'xlsx.row.delete',
        arguments: { sheet: 'Sheet1', row: 1, count: 1 },
      },
      {
        commandId: 'xlsx-delete-column',
        baseRevision: 2,
        operation: 'xlsx.column.delete',
        arguments: { sheet: 'Sheet1', column: 'A', count: 1 },
      },
    )
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-delete-column',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 3 })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('r="A1"')
  expect(sheetXml).toContain('Keep')
  expect(sheetXml).not.toContain('Drop row')
  expect(sheetXml).not.toContain('Drop column')
})

test('an MCP sheet insertion creates a valid worksheet package that reopens', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'add-sheet.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Existing'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-add-sheet',
      baseRevision: 0,
      operation: 'xlsx.sheet.add',
      arguments: { name: 'Budget' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-add-sheet',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1, output: { name: 'Budget' } })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  expect(await zip.file('xl/workbook.xml')!.async('text')).toContain('name="Budget"')
  expect(await zip.file('xl/_rels/workbook.xml.rels')!.async('text')).toContain(
    'worksheets/sheet2.xml',
  )
  expect(await zip.file('[Content_Types].xml')!.async('text')).toContain(
    '/xl/worksheets/sheet2.xml',
  )
  expect(zip.file('xl/worksheets/sheet2.xml')).not.toBeNull()

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'add-sheet-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { sheets?: string[] } | undefined
        return selection?.sheets
      }),
    )
    .toEqual(['Sheet1', 'Budget'])
})

test('the community sheet-tab add button shares the saved workbook and undo stack', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'user-add-sheet.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Existing'),
  })

  await editor.locator('[data-u-comp="sheet-bar-append-button"]').first().click()
  await expect(editor.locator('[aria-label="Sheet tabs"] [role="tab"]')).toHaveCount(2)
  await workbookUndoButton(editor).click()
  await expect(editor.locator('[aria-label="Sheet tabs"] [role="tab"]')).toHaveCount(1)
  await workbookRedoButton(editor).click()
  await expect(editor.locator('[aria-label="Sheet tabs"] [role="tab"]')).toHaveCount(2)

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  expect(await zip.file('xl/workbook.xml')!.async('text')).toContain('name="工作表1"')
})

test('an MCP sheet rename updates the tab and survives save and reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'rename-sheet.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Existing'),
  })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-rename-sheet',
      baseRevision: 0,
      operation: 'xlsx.sheet.rename',
      arguments: { sheet: 'Sheet1', name: 'Summary' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-rename-sheet',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1, output: { sheet: 'Sheet1', name: 'Summary' } })
  await expect(editor.getByRole('tab', { name: 'Summary' })).toBeVisible()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const workbookXml = await zip.file('xl/workbook.xml')!.async('text')
  expect(workbookXml).toContain('name="Summary"')
  expect(workbookXml).not.toContain('name="Sheet1"')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'rename-sheet-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await expect(reopened.getByRole('tab', { name: 'Summary' })).toBeVisible()
})

test('an MCP sheet deletion removes its package parts and survives reopen', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'delete-sheet.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Remove me'),
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-add-survivor',
      baseRevision: 0,
      operation: 'xlsx.sheet.add',
      arguments: { name: 'Survivor' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-add-survivor',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-delete-sheet',
      baseRevision: 1,
      operation: 'xlsx.sheet.delete',
      arguments: { sheet: 'Sheet1' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-delete-sheet',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2, output: { sheet: 'Sheet1' } })
  await expect(editor.locator('[aria-label="Sheet tabs"] [role="tab"]')).toHaveCount(1)
  await expect(editor.getByRole('tab', { name: 'Survivor' })).toBeVisible()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const workbookXml = await zip.file('xl/workbook.xml')!.async('text')
  expect(workbookXml).toContain('name="Survivor"')
  expect(workbookXml).not.toContain('name="Sheet1"')
  expect(zip.file('xl/worksheets/sheet1.xml')).toBeNull()

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'delete-sheet-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await expect(reopened.getByRole('tab', { name: 'Survivor' })).toBeVisible()
})

test('an MCP sheet move persists the tab order and reopens in that order', async ({ page }) => {
  await page.goto('/?format=xlsx&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'move-sheet.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('First'),
  })
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-add-second',
      baseRevision: 0,
      operation: 'xlsx.sheet.add',
      arguments: { name: 'Second' },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-add-second',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 1 })

  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'xlsx-move-sheet',
      baseRevision: 1,
      operation: 'xlsx.sheet.move',
      arguments: { sheet: 'Second', position: 1 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'xlsx-move-sheet',
        ),
      ),
    )
    .toMatchObject({
      ok: true,
      revision: 2,
      output: { sheet: 'Second', position: 1 },
    })

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const workbookXml = await zip.file('xl/workbook.xml')!.async('text')
  expect(workbookXml.indexOf('name="Second"')).toBeLessThan(workbookXml.indexOf('name="Sheet1"'))

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'move-sheet-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await expect
    .poll(() => reopened.locator('[aria-label="Sheet tabs"] [role="tab"]').allTextContents())
    .toEqual(['Second', 'Sheet1'])
})

test('a user-defined name survives XLSX save and reopen through the community Name Manager', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'defined-name.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Named value'),
  })

  await editor.getByRole('button', { name: '公式', exact: true }).click()
  await editor.getByRole('button', { name: '名称管理器' }).click()
  const dialog = editor.getByRole('dialog', { name: '名称管理器' })
  await dialog.getByLabel('名称').fill('NamedValue')
  await dialog.getByLabel('引用位置').fill('=Sheet1!$A$1')
  await dialog.getByRole('button', { name: '添加' }).click()
  await expect(dialog.getByRole('cell', { name: 'NamedValue' })).toBeVisible()
  await dialog.getByRole('button', { name: '关闭' }).click()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  await expect(zip.file('xl/workbook.xml')!.async('text')).resolves.toContain(
    '<definedName name="NamedValue">Sheet1!$A$1</definedName>',
  )

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'defined-name-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await reopened.getByRole('button', { name: '公式', exact: true }).click()
  await reopened.getByRole('button', { name: '名称管理器' }).click()
  await expect(
    reopened.getByRole('dialog', { name: '名称管理器' }).getByRole('cell', { name: 'NamedValue' }),
  ).toBeVisible()
})

test('the community Insert Function dialog writes a formula that survives XLSX save', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'insert-function.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Before'),
  })

  await editor.getByRole('button', { name: '公式', exact: true }).click()
  await editor.getByRole('button', { name: '插入函数' }).click()
  const dialog = editor.getByRole('dialog', { name: 'Insert Function' })
  await dialog.getByLabel('公式').fill('=SUM(1,2)')
  await dialog.getByRole('button', { name: '插入' }).click()
  await expect(dialog).toBeHidden()

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const zip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(savedPath!)),
  )
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toContain('<f>SUM(1,2)</f>')
})

test('community Page Layout and Header & Footer edits survive XLSX save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=xlsx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'page-layout.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await xlsxWithA1('Printable'),
  })

  await editor.getByRole('button', { name: '页面布局', exact: true }).click()
  await editor.getByRole('button', { name: '页边距' }).click()
  await editor.getByRole('option', { name: '宽', exact: true }).click()
  await expect(editor.locator('.workbook-status')).toContainText('页边距：宽')
  await editor.getByRole('button', { name: '纸张方向' }).click()
  await editor.getByRole('option', { name: '横向' }).click()
  await expect(editor.locator('.workbook-status')).toContainText('横向')
  await editor.getByRole('button', { name: '纸张大小' }).click()
  await editor.getByRole('option', { name: 'A4', exact: true }).click()
  await expect(editor.locator('.workbook-status')).toContainText('纸张大小：A4')
  await editor.getByRole('button', { name: 'Fit to width' }).click()
  await editor
    .getByRole('listbox', { name: 'Fit to width' })
    .getByRole('option', { name: '2 页', exact: true })
    .click()
  await expect(editor.locator('.workbook-status')).toContainText('调整宽度：2 页')
  await page.keyboard.press('Escape')
  await editor.getByRole('button', { name: 'Fit to height' }).click()
  await editor
    .getByRole('listbox', { name: 'Fit to height' })
    .getByRole('option', { name: '3 页', exact: true })
    .click()
  await expect(editor.locator('.workbook-status')).toContainText('调整高度：3 页')

  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await editor.getByRole('button', { name: '页眉和页脚' }).click()
  const dialog = editor.getByRole('dialog', { name: '页眉页脚' })
  await dialog.getByLabel('页眉 · 中').fill('Quarterly Report')
  await dialog.getByLabel('页脚 · 右').fill('&P / &N')
  await dialog.getByRole('button', { name: '确定' }).click()
  await expect(editor.locator('.workbook-status')).toContainText('页眉页脚已更新')

  const downloadPromise = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  const saved = await import('node:fs/promises').then((fs) => fs.readFile(savedPath!))
  const zip = await JSZip.loadAsync(saved)
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheetXml).toMatch(
    /<pageMargins\b(?=[^>]*\bleft="1")(?=[^>]*\bright="1")(?=[^>]*\btop="1")(?=[^>]*\bbottom="1")(?=[^>]*\bheader="0\.5")(?=[^>]*\bfooter="0\.5")/,
  )
  expect(sheetXml).toContain('<pageSetup orientation="landscape"')
  expect(sheetXml).toMatch(/<pageSetup\b[^>]*\bpaperSize="9"/)
  expect(sheetXml).toMatch(/<pageSetup\b(?=[^>]*\bfitToWidth="2")(?=[^>]*\bfitToHeight="3")/)
  expect(sheetXml).toMatch(/<pageSetUpPr\b[^>]*\bfitToPage="1"/)
  expect(sheetXml).toContain('<oddHeader>&amp;CQuarterly Report</oddHeader>')
  expect(sheetXml).toContain('<oddFooter>&amp;R&amp;P / &amp;N</oddFooter>')

  await page.reload()
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const reopened = page.frameLocator('#editor-frame')
  await reopened.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
    name: 'page-layout-reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved,
  })
  await reopened.getByRole('button', { name: '页面布局', exact: true }).click()
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '页边距' }),
  ).toHaveAttribute('data-tip', /宽/)
  await expect(
    reopened.locator('.ribbon-tool.large').filter({ hasText: '纸张方向' }),
  ).toHaveAttribute('data-tip', /横向/)
  await expect(reopened.getByRole('button', { name: 'Fit to width' })).toContainText('2 页')
  await expect(reopened.getByRole('button', { name: 'Fit to height' })).toContainText('3 页')
  await reopened.getByRole('button', { name: '插入', exact: true }).click()
  await reopened.getByRole('button', { name: '页眉和页脚' }).click()
  const reopenedDialog = reopened.getByRole('dialog', { name: '页眉页脚' })
  await expect(reopenedDialog.getByLabel('页眉 · 中')).toHaveValue('Quarterly Report')
  await expect(reopenedDialog.getByLabel('页脚 · 右')).toHaveValue('&P / &N')
})

test('native PivotChart, slicer and timeline share mounted UI, MCP, undo and saved OOXML', async ({
  page,
}) => {
  test.setTimeout(90_000)
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const input = editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]')
  const fixture = await JSZip.loadAsync(await xlsxWithTableSource())
  const worksheetPath = 'xl/worksheets/sheet1.xml'
  const bookPath = 'xl/workbook.xml'
  fixture.file(bookPath, (await fixture.file(bookPath)!.async('string')).replace('<sheets>', '<workbookPr date1904="1"/><sheets>'))
  const dates = ['<is><t>Date</t></is>', '<v>44196</v>', '<v>44227</v>']
  let row = 0
  const cells = (await fixture.file(worksheetPath)!.async('string')).replace(
    /<\/row>/g,
    () => `<c r="C${row + 1}"${row === 0 ? ' t="inlineStr"' : ''}>${dates[row++]}</c></row>`,
  )
  fixture.file(worksheetPath, cells)
  await input.setInputFiles({
    name: 'sales.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: await fixture.generateAsync({ type: 'nodebuffer' }),
  })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName))
    .toBe('sales.xlsx')
  let revision = 0
  async function execute(operation: string, args: Record<string, unknown>) {
    const commandId = `pivot-slicer-${revision}`
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      operation,
      baseRevision: revision,
      arguments: args,
    })
    const acknowledged = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
        commandId,
      )
    await expect.poll(acknowledged).toBeDefined()
    const ack = await acknowledged()
    expect(ack, JSON.stringify(ack)).toMatchObject({ ok: true, revision: ++revision })
  }

  await execute('xlsx.pivot.add', {
    sourceSheet: 'Sheet1',
    sourceRange: 'A1:C3',
    targetSheet: 'Sheet1',
    targetCell: 'E1',
    name: 'SalesPivot',
    rowFields: ['Region'],
    columnFields: [],
    pageFields: ['Date'],
    values: [{ field: 'Amount', aggregation: 'varp', numberFormat: null, showAs: null }],
  })
  const firstDownload = page.waitForEvent('download')
  await execute('xlsx.document.save', {})
  const firstPath = await (await firstDownload).path()
  const firstZip = await JSZip.loadAsync(
    await import('node:fs/promises').then((fs) => fs.readFile(firstPath!)),
  )
  const sheet = await firstZip.file('xl/worksheets/sheet1.xml')!.async('string')
  expect(sheet).toMatch(/<c\b[^>]*r="F4"[^>]*><v>25<\/v>/)
  const pivotId = 'xl/pivotTables/pivotTable1.xml'
  await execute('xlsx.pivot.set_slicer', { pivotId, field: 'Region', enabled: true })
  const panel = editor.locator('.slicer-panel:not(.timeline-panel)')
  await expect(panel).toBeVisible()
  const north = panel.getByRole('button', { name: 'North', exact: true })
  await north.click()
  await expect(north).not.toHaveClass(/selected/)
  await execute('xlsx.history.undo', {})
  await expect(north).toHaveClass(/selected/)
  await execute('xlsx.history.redo', {})
  await expect(north).not.toHaveClass(/selected/)
  await execute('xlsx.pivot.add_chart', { pivotId, type: 'column' })
  await expect(editor.locator('.xlsx-chart')).toHaveCount(1)
  await execute('xlsx.pivot.set_timeline', { pivotId, field: 'Date', enabled: true })
  const timeline = editor.locator('.timeline-panel')
  const february = timeline.getByRole('button', { name: '2', exact: true })
  await february.click()
  await expect(february).toHaveClass(/selected/)
  await execute('xlsx.history.undo', {})
  await expect(february).not.toHaveClass(/selected/)
  await execute('xlsx.history.redo', {})
  await expect(february).toHaveClass(/selected/)
  const download = page.waitForEvent('download')
  await execute('xlsx.document.save', {})
  const path = await (await download).path()
  expect(path).not.toBeNull()
  const bytes = await import('node:fs/promises').then((fs) => fs.readFile(path!))
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('xl/charts/chart1.xml')!.async('string')).toContain(
    '<c:name>[]Sheet1!SalesPivot</c:name>',
  )
  expect(await zip.file(pivotId)!.async('string')).toContain('subtotal="varp"')
  expect(zip.file('xl/slicers/slicer1.xml')).toBeTruthy()
  expect(await zip.file('xl/slicerCaches/slicerCache1.xml')!.async('string')).toContain(
    'sourceName="Region"',
  )
  await input.setInputFiles({
    name: 'reopened.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: bytes,
  })
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName))
    .toBe('reopened.xlsx')
  await expect(february).toHaveClass(/selected/)
  const dateCache = await zip.file('xl/pivotCache/pivotCacheDefinition2.xml')!.async('string')
  const filteredLayout = await page.evaluate(({ pivot, cache }) => {
    const elements = (xml: string, name: string) => [...new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', name)]
    const fields = elements(pivot, 'pivotField'), cacheFields = elements(cache, 'cacheField')
    const hidden = [0, 2].map(index => {
      const shared = cacheFields[index]!.getElementsByTagNameNS('*', 'sharedItems')[0]!.children
      return [...fields[index]!.getElementsByTagNameNS('*', 'item')].filter(item => item.getAttribute('h') === '1')
        .map(item => shared[Number(item.getAttribute('x'))]?.getAttribute('v'))
    })
    return { hidden, rows: elements(pivot, 'rowItems')[0]!.children.length }
  }, { pivot: await zip.file(pivotId)!.async('string'), cache: await zip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string') })
  expect(filteredLayout).toEqual({ hidden: [['North'], ['44196']], rows: 2 })
  expect(dateCache).toContain('<d v="2025-01-01T00:00:00"/>')
  expect(dateCache).toContain('<d v="2025-02-01T00:00:00"/>')
  expect(zip.file('xl/timelines/timeline1.xml')).toBeTruthy()
  expect(await zip.file('xl/timelineCaches/timelineCache1.xml')!.async('string')).toContain(
    'sourceName="Date"',
  )
  await expect(north).not.toHaveClass(/selected/)
  await expect(panel.getByRole('button', { name: 'South', exact: true })).toHaveClass(/selected/)
  await execute('xlsx.pivot.set_timeline', { pivotId, field: 'Date', enabled: true, level: 'day', startPeriod: '2025-02-01', endPeriod: '2025-02-01' })
  const level = timeline.getByRole('combobox')
  await expect(level).toHaveValue('day')
  await expect(timeline.getByRole('button', { name: '2025-02-01', exact: true })).toHaveClass(/selected/)
  await level.selectOption('quarter')
  await expect(level).toHaveValue('quarter')
  const quarter = timeline.getByRole('button', { name: '2025-Q1', exact: true })
  await quarter.click()
  await execute('xlsx.history.undo', {})
  const zoomed = page.waitForEvent('download')
  await execute('xlsx.document.save', {})
  const zoomBytes = await import('node:fs/promises').then(async fs => fs.readFile((await (await zoomed).path())!))
  const zoomZip = await JSZip.loadAsync(zoomBytes)
  expect(await zoomZip.file('xl/timelines/timeline1.xml')!.async('string')).toMatch(/level="1" selectionLevel="3"/)
  expect(await zoomZip.file('xl/timelineCaches/timelineCache1.xml')!.async('string')).toContain(
    '<selection startDate="2025-02-01T00:00:00" endDate="2025-02-01T00:00:00"',
  )
  await input.setInputFiles({ name: 'zoomed.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: zoomBytes })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName)).toBe('zoomed.xlsx')
  await expect(level).toHaveValue('quarter')
  await level.selectOption('year')
  await expect(timeline.getByRole('button', { name: '2025', exact: true })).toBeVisible()
  await execute('xlsx.history.undo', {})
  await expect(level).toHaveValue('quarter')
  await north.click()
  await expect(north).toHaveClass(/selected/)
  const expanded = page.waitForEvent('download')
  await execute('xlsx.document.save', {})
  const expandedBytes = await import('node:fs/promises').then(async fs => fs.readFile((await (await expanded).path())!))
  const expandedZip = await JSZip.loadAsync(expandedBytes)
  const expandedTable = await expandedZip.file(pivotId)!.async('string')
  expect(expandedTable).toMatch(/<location\b[^>]* ref="E1:F4"/)
  expect(expandedTable).toContain('<rowItems count="3">')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('the worksheet and MCP show saved OLAP members and selections without refreshing the external source', async ({ page }) => {
  test.setTimeout(100_000)
  const cubeRequests: string[] = []
  await page.route('**/regions.example.invalid/**', route => {
    cubeRequests.push(route.request().url())
    return route.abort()
  })
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'regions.xlsx', {
    buffer: await xlsxWithTableSource(), readyText: 'regions.xlsx',
  })
  const open = async (name: string, buffer: Buffer) => {
    await input.setInputFiles({ name, buffer, mimeType })
    await expect.poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName)).toBe(name)
  }
  await execute('xlsx.pivot.add', { sourceSheet: 'Sheet1', sourceRange: 'A1:B3', targetSheet: 'Sheet1', targetCell: 'E1',
    name: 'Sales', rowFields: ['Region'], columnFields: [], pageFields: [],
    values: [{ field: 'Amount', aggregation: 'sum', numberFormat: null, showAs: null }] })
  await open('pivot.xlsx', await save())
  await execute('xlsx.pivot.set_slicer', { pivotId: 'xl/pivotTables/pivotTable1.xml', field: 'Region', enabled: true })
  const fixture = await JSZip.loadAsync(await save())
  const cube = await installCachedOlapView(fixture, 'Region', 'Slicer_Region', 'xl/slicerCaches/slicerCache1.xml')
  await open('cube.xlsx', await fixture.generateAsync({ type: 'nodebuffer' }))
  const panel = editor.getByRole('region', { name: '切片器 Cube regions' })
  await expect(panel).toContainText('City')
  await expect(panel).toContainText('2/1002')
  await expect(panel).toContainText('Montréal')
  await expect(panel).toContainText('Toronto')
  await panel.locator('summary').click()
  await expect(panel.locator('details')).toContainText('Montréal')
  const readCache = () => page.evaluate(() => {
    const selection = window.__codexVisualHost.lastPollArguments?.selection as { pivotControls?: Array<{ kind: string }> } | undefined
    return selection?.pivotControls?.find(control => control.kind === 'olap-slicer')
  })
  await expect.poll(readCache).toMatchObject({ readOnly: true, field: '[Geo].[Area]', levelName: '[Geo].[City]',
    totalMembers: 1002, cachedMembers: 2, selections: [{ name: '[Geo].&[MTL]', parents: ['[Geo].[CA]'] }] })
  const members = await execute('xlsx.pivot.read_olap_slicer', { slicerName: 'Region', offset: 1, limit: 1 })
  expect(members).toMatchObject({ output: { count: 2, nextOffset: null, items: [{ index: 1001, caption: 'Toronto', noData: true }] } })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.dirty)).toBe(false)
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'K9', values: [[7]] })
  const selected = await execute('xlsx.pivot.read_olap_slicer', { slicerName: 'Region', list: 'selections' })
  expect(selected).toMatchObject({ output: { items: [{ name: '[Geo].&[MTL]', parents: ['[Geo].[CA]'] }] } })
  const nameBox = editor.getByRole('textbox', { name: 'Name Box' })
  const activeCell = () => page.evaluate(() => {
    const selection = window.__codexVisualHost.lastPollArguments?.selection as
      { activeCell?: { address?: string; value?: unknown } } | undefined
    return selection?.activeCell
  })
  const expectK9 = async (value: number | null) => {
    await nameBox.fill('K9')
    await nameBox.press('Enter')
    await expect.poll(activeCell).toMatchObject({ address: 'K9', value })
  }
  await expectK9(7)
  await execute('xlsx.history.undo', {})
  await expectK9(null)
  await execute('xlsx.history.redo', {})
  await expectK9(7)
  const result = await save()
  const saved = await JSZip.loadAsync(result)
  expect(await saved.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/r="K9"[^>]*><v>7</)
  expect(await saved.file(cube.cachePath)!.async('string')).toBe(cube.hierarchy)
  expect(await saved.file(cube.viewsPath)!.async('string')).toContain(cube.view)
  expect(await saved.file(cube.connectionPath)!.async('string')).toBe(cube.connection)
  await open('saved-cube.xlsx', result)
  await expect(panel).toContainText('2/1002')
  expect(cubeRequests).toEqual([])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('report connections share slicers and timelines across worksheets through UI, MCP, Undo and reopen', async ({ page }) => {
  test.setTimeout(120_000)
  const source = await JSZip.loadAsync(await xlsxWithTableSource())
  const sheetPath = 'xl/worksheets/sheet1.xml'
  const dates = ['Date', '2024-02-28', '2024-02-29']
  let row = 0
  source.file(sheetPath, (await source.file(sheetPath)!.async('string')).replace(/<\/row>/g, () =>
    `<c r="C${row + 1}" t="inlineStr"><is><t>${dates[row++]}</t></is></c></row>`))
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'sales.xlsx', {
    buffer: await source.generateAsync({ type: 'nodebuffer' }), readyText: 'sales.xlsx',
  })
  const open = async (name: string, buffer: Buffer) => {
    await input.setInputFiles({ name, buffer, mimeType })
    await expect.poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName)).toBe(name)
  }
  await execute('xlsx.sheet.add', { name: 'Other' })
  await open('with-branch.xlsx', await save())
  for (const [targetSheet, targetCell, name] of [['Sheet1', 'E1', 'Sales'], ['Other', 'E1', 'Branch'], ['Sheet1', 'H1', 'Separate']]) {
    await execute('xlsx.pivot.add', { sourceSheet: 'Sheet1', sourceRange: 'A1:C3', targetSheet, targetCell, name,
      rowFields: ['Region'], columnFields: [], pageFields: ['Date'],
      values: [{ field: 'Amount', aggregation: 'sum', numberFormat: null, showAs: null }] })
  }
  const authored = await JSZip.loadAsync(await save())
  const [first, second, third] = [1, 2, 3].map(n => `xl/pivotTables/pivotTable${n}.xml`) as [string, string, string]
  const cacheId = /cacheId="(\d+)"/.exec(await authored.file(first)!.async('string'))![1]!
  authored.file(second, (await authored.file(second)!.async('string')).replace(/cacheId="\d+"/, `cacheId="${cacheId}"`))
  const rel = 'xl/pivotTables/_rels/pivotTable2.xml.rels'
  authored.file(rel, await authored.file('xl/pivotTables/_rels/pivotTable1.xml.rels')!.async('string'))
  const separateCache = 'xl/pivotCache/pivotCacheDefinition3.xml'
  const nativeSource = await authored.file(separateCache)!.async('string')
  expect(nativeSource).toContain('ref="A1:C3"')
  authored.file(separateCache, nativeSource.replace('ref="A1:C3"', 'ref="$A$1:$C$3"').replace('sheet="Sheet1"', 'sheet="SHEET1"'))
  await open('reports.xlsx', await authored.generateAsync({ type: 'nodebuffer' }))
  await execute('xlsx.pivot.set_slicer', { pivotId: first, field: 'Region', enabled: true })
  const slicer = editor.locator('.slicer-panel:not(.timeline-panel)')
  await slicer.locator('summary').click()
  const branch = slicer.getByRole('checkbox', { name: 'Other · Branch' })
  await branch.check()
  await expect(slicer.getByRole('checkbox', { name: 'Sheet1 · Separate' })).toHaveCount(0)
  await execute('xlsx.history.undo', {})
  await expect(branch).not.toBeChecked()
  await execute('xlsx.history.redo', {})
  await expect(branch).toBeChecked()
  await execute('xlsx.pivot.set_member_filter', { pivotId: second, field: 'Region', selectedValues: ['South'] })
  await execute('xlsx.pivot.set_timeline', { pivotId: first, field: 'Date', enabled: true, level: 'day',
    startPeriod: '2024-02-29', endPeriod: '2024-02-29', connectedPivotIds: [first, third] })
  const buffer = await save()
  await test.info().attach('report-connections.xlsx', { body: buffer, contentType: mimeType })
  const zipped = await JSZip.loadAsync(buffer)
  expect(await zipped.file('xl/slicerCaches/slicerCache1.xml')!.async('string')).toMatch(/<pivotTables><pivotTable tabId="1" name="Sales"\/><pivotTable tabId="2" name="Branch"\/><\/pivotTables>/)
  expect(await zipped.file('xl/timelineCaches/timelineCache1.xml')!.async('string')).toMatch(/<pivotTables><pivotTable tabId="1" name="Sales"\/><pivotTable tabId="1" name="Separate"\/><\/pivotTables>/)
  const hidden = await page.evaluate(texts => texts.map(xml => {
    const doc = new DOMParser().parseFromString(xml, 'application/xml')
    return [...doc.getElementsByTagNameNS('*', 'pivotField')].map(field =>
      [...field.getElementsByTagNameNS('*', 'item')].filter(item => item.getAttribute('h') === '1').length)
  }), await Promise.all([first, second, third].map(path => zipped.file(path)!.async('string'))))
  expect(hidden).toEqual([[1, 0, 1], [1, 0, 0], [0, 0, 1]])
  const branchCells = await zipped.file('xl/worksheets/sheet2.xml')!.async('string')
  expect(branchCells).toMatch(/<c\b[^>]*r="F3"[^>]*><v>20<\/v>/)
  await open('report-connections.xlsx', buffer)
  if (!await branch.isVisible()) await slicer.locator('summary').click()
  await expect(branch).toBeChecked()
  const timeline = editor.locator('.timeline-panel')
  await timeline.locator('summary').click()
  await expect(timeline.getByRole('checkbox', { name: 'Sheet1 · Separate' })).toBeChecked()
  await expect(timeline.getByRole('checkbox', { name: 'Other · Branch' })).not.toBeChecked()
  await execute('xlsx.pivot.set_slicer', { pivotId: second, field: 'Region', enabled: true, connectedPivotIds: [second] })
  await expect(slicer.getByRole('checkbox', { name: 'Sheet1 · Sales' })).not.toBeChecked()
  await execute('xlsx.history.undo', {})
  await expect(slicer.getByRole('checkbox', { name: 'Sheet1 · Sales' })).toBeChecked()
  await expect.poll(() => page.evaluate(() => {
    const current = window.__codexVisualHost.lastPollArguments?.selection as {
      pivotControls?: Array<{ kind: string; field: string; connectedPivotIds: string[] }>
    } | undefined
    return current?.pivotControls?.find(control => control.kind === 'slicer' && control.field === 'Region')?.connectedPivotIds
  })).toEqual([first, second])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('CSV import on the mounted grid preserves long identifiers when saved', async ({ page }) => {
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '数据', exact: true }).click()
  const chooser = page.waitForEvent('filechooser')
  await editor.getByRole('button', { name: '从文本/CSV', exact: true }).click()
  await (await chooser).setFiles({
    name: 'identifiers.csv',
    mimeType: 'text/csv',
    buffer: Buffer.from('9007199254740993,.5,-.25,1.'),
  })
  await expect(workbookSaveButton(editor)).toBeEnabled()
  const download = page.waitForEvent('download')
  await workbookSaveButton(editor).click()
  const path = await (await download).path()
  const zip = await JSZip.loadAsync(await import('node:fs/promises').then(fs => fs.readFile(path!)))
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  expect(sheet).toMatch(/<c\b[^>]*r="A1"[^>]*t="inlineStr"[^>]*>[\s\S]*?>9007199254740993<\/t>/)
  expect(sheet).toMatch(/<c\b[^>]*r="B1"[^>]*><v>0.5<\/v>/)
  expect(sheet).toMatch(/<c\b[^>]*r="C1"[^>]*><v>-0.25<\/v>/)
})

test('XLSX table filters keep both columns when editing a reopened table', async ({ page }) => {
  const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  let buffer = await xlsxWithTableSource()
  for (const [column, value] of [
    ['A', 'North'],
    ['B', '10'],
  ] as const) {
    await page.goto('/?format=xlsx&width=720&height=900')
    await page.waitForFunction(() => window.__codexVisualHost?.initialized)
    const editor = page.frameLocator('#editor-frame')
    await editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]').setInputFiles({
      name: 'sales-filter.xlsx',
      mimeType,
      buffer,
    })
    await page.evaluate(
      ({ column, value }) => {
        window.__codexVisualHost.commands.push({
          commandId: 'table-filter',
          baseRevision: 0,
          operation: 'xlsx.range.set_filter_values',
          arguments: {
            sheet: 'Sheet1',
            range: 'A1:B3',
            column,
            values: [value],
            includeBlank: false,
          },
        })
      },
      { column, value },
    )
    await expect
      .poll(() =>
        page.evaluate(() =>
          window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === 'table-filter'),
        ),
      )
      .toMatchObject({ ok: true, revision: 1 })
    const nextDownload = page.waitForEvent('download')
    await workbookSaveButton(editor).click()
    const file = await (await nextDownload).path()
    buffer = await (await import('node:fs/promises')).readFile(file!)
    const zip = await JSZip.loadAsync(buffer)
    const table = await zip.file('xl/tables/table1.xml')!.async('text')
    expect(table).toContain('<filterColumn colId="0"><filters><filter val="North"/>')
    if (column === 'B')
      expect(table).toContain('<filterColumn colId="1"><filters><filter val="10"/>')
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
    expect(sheet).not.toContain('<autoFilter')
    expect(sheet).toMatch(/<row\b[^>]*\br="3"[^>]*\bhidden="1"/)
  }
})

async function openEditableWorkbook(
  page: import('@playwright/test').Page,
  filename: string,
  initial?: { buffer: Buffer; readyText: string },
) {
  await page.goto('/?format=xlsx&width=1280&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const input = editor.locator('input[type="file"]:not([multiple])[accept*=".xlsx"]')
  const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  await input.setInputFiles({
    name: filename,
    mimeType,
    buffer: initial?.buffer ?? (await xlsxWithA1('Source')),
  })
  await expect(editor.locator('.workbook-status')).toContainText(initial?.readyText ?? filename)
  let revision = 0
  async function execute(operation: string, args: Record<string, unknown>) {
    const commandId = `xlsx-${revision}`
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const ack = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === id),
        commandId,
      )
    await expect.poll(ack).toBeDefined()
    const result = await ack()
    expect(result, JSON.stringify(result)).toMatchObject({ ok: true, revision: ++revision })
    return result
  }
  async function save() {
    const download = page.waitForEvent('download')
    await execute('xlsx.document.save', {})
    const path = await (await download).path()
    return import('node:fs/promises').then((fs) => fs.readFile(path!))
  }
  async function expectCell(address: string, expected: unknown) {
    const box = editor.getByRole('textbox', { name: 'Name Box' })
    await box.fill(address)
    await box.press('Enter')
    await expect.poll(async () => {
      await execute('xlsx.formula.list', { sheet: 'Sheet1', limit: 1 })
      return page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address: string; value: unknown } } | undefined
        return selection?.activeCell ?? null
      })
    }).toMatchObject({ address, value: expected })
  }
  return { editor, input, mimeType, execute, save, expectCell }
}

test('large workbook opening shows a read-only worksheet preview and a failed validation preserves native undo', async ({ page }) => {
  test.setTimeout(90_000)
  const { editor, execute, input, mimeType } = await openEditableWorkbook(page, 'working.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1', values: [['Pending edit']] })
  const body = editor.locator('body')
  await body.evaluate(element => {
    const seen = element.ownerDocument.createElement('input')
    seen.type = 'hidden'
    seen.id = 'observed-preview'
    element.appendChild(seen)
    new MutationObserver(() => {
      const table = element.querySelector('dialog[open] table')
      if (table?.textContent?.includes('First sheet sample')) seen.value = table.textContent
    }).observe(element, { childList: true, subtree: true, attributes: true, attributeFilter: ['open'] })
  })
  const zip = await JSZip.loadAsync(await xlsxWithA1('First sheet sample'))
  const marker = 'preview test media'
  zip.file('xl/media/data.bin', marker + 'x'.repeat(2 * 1024 * 1024))
  const good = await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' })
  const bad = Buffer.from(good)
  const at = bad.indexOf(marker)
  expect(at).toBeGreaterThan(0)
  bad[at] = bad[at]! ^ 1
  await input.setInputFiles({ name: 'damaged.xlsx', mimeType, buffer: bad })
  await expect(editor.locator('.workbook-status')).toContainText('CRC32')
  await expect(editor.locator('#observed-preview')).toHaveValue(/First sheet sample/)
  await expect(editor.locator('dialog[open]')).toHaveCount(0)
  await execute('xlsx.history.undo', {})
  const active = () => page.evaluate(() => {
    const selection = window.__codexVisualHost.lastPollArguments?.selection as
      { activeCell?: { value: unknown } } | undefined
    return selection?.activeCell?.value
  })
  await expect.poll(active).toBe('Source')
  await input.setInputFiles({ name: 'large.xlsx', mimeType, buffer: good })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.lastPollArguments?.fileName)).toBe('large.xlsx')
  await expect.poll(active).toBe('First sheet sample')
  await expect(editor.locator('dialog[open]')).toHaveCount(0)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

for (const entries of [6, 10_002]) {
  test(`saving recalculated worksheet caches writes every one of ${entries} formulas`, async ({ page }) => {
    test.setTimeout(180_000)
    const zip = await JSZip.loadAsync(await xlsxWithA1('cache'))
    const rows = Array.from({ length: entries }, (_, index) => {
      const row = index + 1
      return `<row r="${row}"><c r="A${row}"><f>$C$1+${row}</f><v>${row + 1}</v></c>${row === 1 ? '<c r="C1"><v>1</v></c>' : ''}</row>`
    })
    zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + rows.join('') + '</sheetData></worksheet>')
    const name = `cache-${entries}.xlsx`
    const { editor, execute, save, mimeType } = await openEditableWorkbook(page, name, {
      buffer: await zip.generateAsync({ type: 'nodebuffer' }),
      readyText: entries < 100 ? name : '10,002 个公式实时重算',
    })
    await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'C1', values: [[4]] })
    const address = `A${entries}`
    const box = editor.getByRole('textbox', { name: 'Name Box' })
    await box.fill(address)
    await box.press('Enter')
    await expect.poll(() => page.evaluate(() => {
      const selection = window.__codexVisualHost.lastPollArguments?.selection as
        { activeCell?: { address: string; value: unknown } } | undefined
      return selection?.activeCell
    }), { timeout: 60_000 }).toMatchObject({ address, value: entries + 4 })
    const bytes = await save()
    await test.info().attach(name, { body: bytes, contentType: mimeType })
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string')
    const cached = await page.evaluate(source => {
      const doc = new DOMParser().parseFromString(source, 'application/xml')
      return [...doc.querySelectorAll('c')].filter(c => c.querySelector('f')).map(c => [c.querySelector('f')!.textContent, Number(c.querySelector('v')?.textContent)])
    }, xml)
    expect(cached.length).toBe(entries)
    expect(cached.findIndex(([formula, value], i) => formula !== `$C$1+${i + 1}` || value !== i + 5)).toBe(-1)
  })
}

test('workbook spelling checks the current text, skips formulas and corrects through native history', async ({ page }) => {
  test.setTimeout(90_000)
  const { execute, editor, save, input, mimeType } = await openEditableWorkbook(page, 'spelling.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1:B2',
    values: [['Please recieve the invoice', 'Received'], ['北京', 20]] })
  await execute('xlsx.cell.set_formula', { sheet: 'Sheet1', address: 'C1', formula: '="recieve"' })
  const review = await execute('xlsx.spelling.check', { limit: 5 })
  expect(review?.output).toMatchObject({
    language: 'en-US', findings: [{ sheet: 'Sheet1', address: 'A1', word: 'recieve' }],
    nextOffset: null, truncated: false,
  })
  const suggestions = await execute('xlsx.spelling.suggest', { word: 'recieve' })
  expect(suggestions?.output).toMatchObject({ suggestions: expect.arrayContaining(['receive']) })
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: /拼写检查/ }).click()
  const panel = editor.getByRole('dialog', { name: '拼写检查' })
  await panel.getByRole('button', { name: /Sheet1!A1.*recieve/ }).click()
  await panel.getByRole('button', { name: 'receive', exact: true }).click()
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ findings: [] })
  await execute('xlsx.history.undo', {})
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 1 })
  await execute('xlsx.spelling.replace', { sheet: 'Sheet1', address: 'A1', word: 'recieve', replacement: 'receive' })
  const bytes = await save()
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(xml).toContain('Please receive the invoice')
  expect(xml).toMatch(/<f>(?:&quot;|")recieve(?:&quot;|")<\/f>/)
  await input.setInputFiles({ name: 'proofed.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('proofed.xlsx')
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 0 })
})

test('replacing a spelling across sheets is one undo and preserves rich-text runs in the downloaded file', async ({ page }) => {
  test.setTimeout(90_000)
  const zip = await JSZip.loadAsync(await xlsxWithA1('seed'))
  const path = 'xl/worksheets/sheet1.xml'
  zip.file(path, (await zip.file(path)!.async('text')).replace('<t>seed</t>',
    '<r><rPr><b/></rPr><t>mispeling</t></r><r><rPr><i/></rPr><t xml:space="preserve"> and mispeling</t></r>'))
  const { execute, save, input, editor, mimeType } = await openEditableWorkbook(page, 'spelling-formats.xlsx', {
    buffer: await zip.generateAsync({ type: 'nodebuffer' }), readyText: 'spelling-formats.xlsx',
  })
  await execute('xlsx.sheet.add', { name: 'Notes' })
  await execute('xlsx.range.set_values', { sheet: 'Notes', range: 'A1:B1', values: [['mispeling', 'https://example.test/mispeling']] })
  const correction = { word: 'mispeling', replacement: 'misspelling' }
  expect((await execute('xlsx.spelling.replace_all', correction))?.output).toMatchObject({ changedCells: 2, occurrences: 3 })
  await execute('xlsx.history.undo', {})
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 2 })
  await execute('xlsx.history.redo', {})
  const bytes = await save()
  await test.info().attach('corrected-spelling.xlsx', { body: bytes, contentType: mimeType })
  const saved = await JSZip.loadAsync(bytes)
  const xml = await saved.file(path)!.async('text')
  expect(xml).toMatch(/<r><rPr>[^<]*<b\b[^>]*\/>[\s\S]*?<t[^>]*>misspelling<\/t><\/r>/)
  expect(xml).toMatch(/<r><rPr>[^<]*<i\b[^>]*\/>[\s\S]*?<t[^>]*> and misspelling<\/t><\/r>/)
  const notes = await saved.file('xl/worksheets/sheet2.xml')!.async('text')
  expect(notes).toContain('https://example.test/mispeling')
  await input.setInputFiles({ name: 'rich-proofed.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('rich-proofed.xlsx')
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 0 })
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('spelling dismissals have cell and workbook scopes and learned words survive a new editor', async ({ page }) => {
  test.setTimeout(90_000)
  const { execute, editor, input, mimeType } = await openEditableWorkbook(page, 'review-words.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1:C1', values: [['Flarnyx', 'Flarnyx', 'recieve']] })
  await editor.locator('body').press('F7')
  const panel = editor.getByRole('dialog', { name: '拼写检查' })
  await panel.getByRole('button', { name: /Sheet1!A1.*Flarnyx/ }).click()
  await panel.getByRole('button', { name: '忽略', exact: true }).click()
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 2 })
  await execute('xlsx.spelling.ignore', { word: 'Flarnyx', scope: 'workbook' })
  await panel.getByRole('button', { name: /Sheet1!C1.*recieve/ }).click()
  await panel.getByRole('button', { name: '加入词典', exact: true }).click()
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ enabled: true, total: 0 })
  await input.setInputFiles({ name: 'another.xlsx', mimeType, buffer: await xlsxWithA1('Flarnyx recieve') })
  await expect(editor.locator('.workbook-status')).toContainText('another.xlsx')
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ findings: [{ word: 'Flarnyx' }] })
  await execute('xlsx.spelling.set_enabled', { enabled: false })
  await editor.locator('body').press('F7')
  await expect(panel).toHaveCount(0)
  const fresh = await openEditableWorkbook(page, 'persisted.xlsx', { buffer: await xlsxWithA1('Flarnyx recieve'), readyText: 'persisted.xlsx' })
  expect((await fresh.execute('xlsx.spelling.check', {}))?.output).toMatchObject({ enabled: false })
  await fresh.execute('xlsx.spelling.set_enabled', { enabled: true })
  expect((await fresh.execute('xlsx.spelling.check', {}))?.output).toMatchObject({ findings: [{ word: 'Flarnyx' }] })
})

test('streamed spelling corrects the loaded text and leaves cached formula results and distant cells intact', async ({ page }) => {
  test.setTimeout(100_000)
  const zip = await JSZip.loadAsync(await xlsxWithA1('recieve'))
  const path = 'xl/worksheets/sheet1.xml'
  const original = await zip.file(path)!.async('text')
  // Exceed the eager formula-index budget so the viewport holds cached values.
  const rows = Array.from({ length: 100_000 }, (_, index) => {
    const r = index + 2
    return `<row r="${r}"><c r="C${r}"><f>1+1</f><v>2</v></c></row>`
  }).join('')
  const formula = '<c r="B1" t="str"><f>"recieve"</f><v>recieve</v></c>'
  const distant = '<c r="A100002" t="inlineStr"><is><t>recieve</t></is></c>'
  zip.file(path, original.replace('</row>', formula + '</row>')
    .replace('</sheetData>', rows + '<row r="100002">' + distant + '</row></sheetData>'))
  const { execute, save } = await openEditableWorkbook(page, 'streamed-proofing.xlsx', {
    buffer: await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }), readyText: 'streamed-proofing.xlsx',
  })
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({
    loadedOnly: true, total: 1, findings: [{ sheet: 'Sheet1', address: 'A1', word: 'recieve' }],
  })
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'B1', value: 'mispeling' })
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 2 })
  await execute('xlsx.history.undo', {})
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 1 })
  expect((await execute('xlsx.spelling.replace_all', { word: 'recieve', replacement: 'receive' }))?.output)
    .toMatchObject({ changedCells: 1, occurrences: 1 })
  const saved = await JSZip.loadAsync(await save())
  const xml = await saved.file(path)!.async('text')
  expect(xml.match(/<c\b[^>]*\br="A1"[^>]*>[\s\S]*?<\/c>/)?.[0]).toMatch(/<t\b[^>]*>receive<\/t>/)
  const restored = xml.match(/<c\b[^>]*\br="B1"[^>]*>([\s\S]*?)<\/c>/)
  expect(restored?.[0]).toMatch(/\bt="str"/)
  expect(restored?.[1]).toBe('<f>"recieve"</f><v>recieve</v>')
  expect(xml.match(/<c\b[^>]*\br="A100002"[^>]*>[\s\S]*?<\/c>/)?.[0]).toBe(distant)
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'B1', value: 'mispeling' })
  await save()
  await execute('xlsx.history.undo', {})
  expect((await execute('xlsx.spelling.check', {}))?.output).toMatchObject({ total: 0 })
  const afterUndo = await JSZip.loadAsync(await save())
  const restoredAfterSave = (await afterUndo.file(path)!.async('text')).match(/<c\b[^>]*\br="B1"[^>]*>([\s\S]*?)<\/c>/)
  expect(restoredAfterSave?.[1]).toMatch(/<f>(?:"|&quot;)recieve(?:"|&quot;)<\/f><v>recieve<\/v>/)
})

test('GROUPBY and PIVOTBY recalculate in the mounted workbook and retain the bare aggregate on save', async ({ page }) => {
  test.setTimeout(90_000)
  const { execute, editor, save, input, mimeType, expectCell } = await openEditableWorkbook(page, 'grouped-sales.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1:C3',
    values: [['North', 'Q1', 10], ['North', 'Q2', 20], ['South', 'Q2', 30]] })
  const grouped = '=INDEX(GROUPBY(A1:A3,C1:C3,SUM,0,0),1,2)'
  const pivoted = '=INDEX(PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0),2,2)'
  await execute('xlsx.cell.set_formula', { sheet: 'Sheet1', address: 'D1', formula: grouped })
  await expectCell('D1', 30)
  await execute('xlsx.cell.set_formula', { sheet: 'Sheet1', address: 'E1', formula: pivoted })
  await expectCell('E1', 10)
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'C1', value: 12 })
  await expectCell('D1', 32)
  await execute('xlsx.history.undo', {})
  await expectCell('D1', 30)
  await execute('xlsx.history.redo', {})
  await expectCell('E1', 12)
  const bytes = await save()
  await test.info().attach('grouped-sales.xlsx', { body: bytes, contentType: mimeType })
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(xml).toContain('<f>INDEX(_xlfn.GROUPBY(A1:A3,C1:C3,SUM,0,0),1,2)</f><v>32</v>')
  expect(xml).toContain('<f>INDEX(_xlfn.PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0),2,2)</f><v>12</v>')
  await input.setInputFiles({ name: 'groups-reopened.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('groups-reopened.xlsx')
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'C1', value: 15 })
  await expectCell('D1', 35)
  await expectCell('E1', 15)
})

test('Excel regex and PERCENTOF formulas share the formula dialog, typed editing, Undo and saved caches', async ({ page }) => {
  test.setTimeout(90_000)
  const { execute, editor, save, input, mimeType, expectCell } = await openEditableWorkbook(page, 'invoice-codes.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1:B3', values: [['PO-012-7', 2], [null, 3], [null, 5]] })
  const box = editor.getByRole('textbox', { name: 'Name Box' })
  await box.fill('C1')
  await box.press('Enter')
  await editor.getByRole('button', { name: '公式', exact: true }).click()
  await editor.getByRole('button', { name: /插入函数/ }).first().click()
  const dialog = editor.getByRole('dialog', { name: 'Insert Function' })
  await dialog.locator('.fn-formula input').fill('=IF(REGEXTEST(A1,"^po-",1),1,0)')
  await dialog.getByRole('button', { name: '插入', exact: true }).click()
  await expectCell('C1', 1)
  const samples = [
    ['D1', '=INDEX(REGEXEXTRACT(A1,"(po)-([0-9]+)",2,1),1,2)', '012'],
    ['E1', '=REGEXREPLACE(A1,"[0-9]","x",-1)', 'PO-012-x'],
    ['F1', '=PERCENTOF(B1:B2,B1:B3)', 0.5],
  ] as const
  for (const [address, formula, value] of samples) {
    await execute('xlsx.cell.set_formula', { sheet: 'Sheet1', address, formula })
    await expectCell(address, value)
  }
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'B3', value: 15 })
  await expectCell('F1', 0.25)
  await execute('xlsx.history.undo', {})
  await expectCell('F1', 0.5)
  const bytes = await save()
  await test.info().attach('invoice-codes.xlsx', { body: bytes, contentType: mimeType })
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
  for (const name of ['REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE', 'PERCENTOF']) expect(xml).toContain('_xlfn.' + name + '(')
  await input.setInputFiles({ name: 'invoice-reopened.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('invoice-reopened.xlsx')
  await execute('xlsx.cell.set_value', { sheet: 'Sheet1', address: 'A1', value: 'po-081-3' })
  await expectCell('D1', '081')
  await expectCell('E1', 'po-081-x')
})

test('workbook-defined table styles are discoverable, selectable from Home, undoable and preserved on save', async ({ page }) => {
  test.setTimeout(90_000)
  const zip = await JSZip.loadAsync(await xlsxWithTableSource())
  const styles = (await zip.file('xl/styles.xml')!.async('text')).replace('</styleSheet>',
    '<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FF446688"/></patternFill></fill></dxf></dxfs>' +
    '<tableStyles count="1"><tableStyle name="North &amp; West" count="1">' +
    '<tableStyleElement type="headerRow" dxfId="0"/></tableStyle></tableStyles></styleSheet>')
  zip.file('xl/styles.xml', styles)
  const { editor, execute, save, input, mimeType } = await openEditableWorkbook(page, 'table-palettes.xlsx', {
    buffer: await zip.generateAsync({ type: 'nodebuffer' }), readyText: 'table-palettes.xlsx',
  })
  const list = await execute('xlsx.table.list_styles', { source: 'workbook' })
  expect(list?.output).toMatchObject({ styles: [{ name: 'North & West', source: 'workbook' }], nextOffset: null })
  await editor.getByRole('button', { name: 'Format as Table', exact: true }).click()
  await editor.getByRole('option', { name: 'North & West', exact: true }).click()
  await execute('xlsx.table.set_style', { sheet: 'Sheet1', table: 'SalesTable', style: 'TableStyleDark11' })
  await execute('xlsx.history.undo', {})
  const bytes = await save()
  const saved = await JSZip.loadAsync(bytes)
  expect(await saved.file('xl/tables/table1.xml')!.async('text')).toContain('name="North &amp; West"')
  expect(await saved.file('xl/styles.xml')!.async('text')).toBe(styles)
  await test.info().attach('custom-table-styles.xlsx', { body: bytes, contentType: mimeType })
  await input.setInputFiles({ name: 'styles-reopened.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('styles-reopened.xlsx')
  expect((await execute('xlsx.table.list_styles', { source: 'builtin', offset: 59 }))?.output)
    .toMatchObject({ styles: [{ name: 'TableStyleDark11' }], nextOffset: null })
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'D1:E2', values: [['Region', 'Region'], ['East', 25]] })
  await execute('xlsx.table.add', { sheet: 'Sheet1', range: 'D1:E2', style: 'North & West' })
  await execute('xlsx.history.undo', {})
  await execute('xlsx.history.redo', {})
  await execute('xlsx.history.undo', {})
  const undone = await JSZip.loadAsync(await save())
  expect(undone.file('xl/tables/table2.xml')).toBeNull()
  expect(await undone.file('xl/worksheets/sheet1.xml')!.async('text')).toMatch(/<c\b[^>]*\br="E1"[^>]*><is><t(?:\s[^>]*)?>Region<\/t>/)
  const addition = await execute('xlsx.table.add', { sheet: 'Sheet1', range: 'D1:E2', style: 'TableStyleLight1' })
  const tableName = (addition!.output as { name: string }).name
  await editor.getByRole('button', { name: 'Format as Table', exact: true }).click()
  await editor.getByRole('option', { name: 'North & West', exact: true }).click()
  await execute('xlsx.table.set_style', { sheet: 'Sheet1', table: tableName, style: 'TableStyleDark11' })
  await execute('xlsx.history.undo', {})
  const createdBytes = await save()
  await test.info().attach('new-custom-table.xlsx', { body: createdBytes, contentType: mimeType })
  const created = await JSZip.loadAsync(createdBytes)
  const newTable = await created.file('xl/tables/table2.xml')!.async('text')
  expect(newTable).toContain('name="North &amp; West"')
  expect(newTable).toContain('name="Region2"')
  expect(await created.file('xl/styles.xml')!.async('text')).toBe(styles)
})

test('a picture placed in a cell shares typed edits, native undo, and rich-value save and reopen', async ({ page }) => {
  test.setTimeout(90_000)
  const { editor, execute, save, input, mimeType } = await openEditableWorkbook(page, 'cell-pictures.xlsx')
  const target = { sheet: 'Sheet1', address: 'A1' }
  const read = async () => (await execute('xlsx.cell.read_picture', target))?.output
  expect(await read()).toMatchObject({ picture: null })
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMQDDIGAAEOAJdPpIE1AAAAAElFTkSuQmCC', 'base64')
  const chooser = page.waitForEvent('filechooser')
  await editor.getByRole('button', { name: '图片置于单元格', exact: true }).click()
  await (await chooser).setFiles({ name: 'cell-icon.png', mimeType: 'image/png', buffer: png })
  const image = editor.locator('.xlsx-cell-image img')
  await expect(image).toBeVisible()
  expect(await read()).toMatchObject({ picture: { name: 'cell-icon.png', mediaType: 'image/png' } })
  await execute('xlsx.cell.remove_picture', target)
  await expect(image).toHaveCount(0)
  await execute('xlsx.history.undo', {})
  await expect(image).toBeVisible()
  const bytes = await save()
  await test.info().attach('in-cell.xlsx', { body: bytes, contentType: mimeType })
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/<c r="A1"[^>]*t="e"[^>]*vm="1"><v>#VALUE!<\/v>/)
  expect(await zip.file('xl/media/image1.png')!.async('nodebuffer')).toEqual(png)
  await input.setInputFiles({ name: 'pictures-reopened.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('pictures-reopened.xlsx')
  await expect(image).toBeVisible()
  expect(await read()).toMatchObject({ picture: { name: 'cell-icon.png' } })
  await page.evaluate(data => { window.__codexVisualHost.stagedFiles['cell-replacement'] = data }, png.toString('base64'))
  await execute('xlsx.cell.set_picture_staged', { ...target, blobId: 'cell-replacement', name: 'replaced.png', size: png.length })
  expect(await read()).toMatchObject({ picture: { name: 'replaced.png' } })
  await execute('xlsx.cell.set_value', { ...target, value: '#VALUE!' })
  expect(await read()).toMatchObject({ picture: null })
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ picture: { name: 'replaced.png' } })
  await execute('xlsx.row.delete', { sheet: 'Sheet1', row: 1, count: 1 })
  expect(await read()).toMatchObject({ picture: null })
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ picture: { name: 'replaced.png' } })
  await execute('xlsx.cell.set_value', { ...target, value: 'Ordinary value' })
  const cleared = await JSZip.loadAsync(await save())
  const sheet = await cleared.file('xl/worksheets/sheet1.xml')!.async('text')
  expect(sheet).toContain('Ordinary value')
  expect(sheet).not.toMatch(/<c r="A1"[^>]*\bvm=/)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('a picture in an ordinary cell note supports UI insertion, typed removal, undo, and native reopen', async ({ page }) => {
  test.setTimeout(90_000)
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'note-picture.xlsx')
  const target = { sheet: 'Sheet1', address: 'A1' }
  await execute('xlsx.note.set', { ...target, text: 'Receipt' })
  const read = async () => (await execute('xlsx.note.read_picture', target))?.output
  expect(await read()).toMatchObject({ picture: null })
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '批注图片', exact: true }).click()
  const pane = editor.getByRole('complementary', { name: '批注图片' })
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMQDDIGAAEOAJdPpIE1AAAAAElFTkSuQmCC', 'base64')
  await pane.locator('input[type=file]').setInputFiles({ name: 'receipt.png', mimeType: 'image/png', buffer: png })
  await expect(pane.getByRole('img', { name: 'receipt.png' })).toBeVisible()
  expect(await read()).toMatchObject({ picture: { name: 'receipt.png', mediaType: 'image/png', widthPx: 1, heightPx: 1 } })
  await execute('xlsx.note.remove_picture', target)
  expect(await read()).toMatchObject({ picture: null })
  await execute('xlsx.history.undo', {})
  await expect(pane.getByRole('img')).toBeVisible()
  const bytes = await save()
  await test.info().attach('note-picture.xlsx', { body: bytes, contentType: mimeType })
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('xl/media/image1.png')!.async('nodebuffer')).toEqual(png)
  await input.setInputFiles({ name: 'read-back.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('read-back.xlsx')
  expect(await read()).toMatchObject({ picture: { name: 'receipt.png', mediaType: 'image/png' } })
  await execute('xlsx.note.set', { ...target, text: 'Caption edited' })
  expect(await read()).toMatchObject({ picture: { name: 'receipt.png' } })
  await page.evaluate(base64 => {
    window.__codexVisualHost.stagedFiles['receipt-replacement'] = base64
  }, png.toString('base64'))
  await execute('xlsx.note.set_picture_staged', {
    ...target, blobId: 'receipt-replacement', name: 'recaptured.png', size: png.length,
  })
  expect(await read()).toMatchObject({ picture: { name: 'recaptured.png' } })
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ picture: { name: 'receipt.png' } })
  await execute('xlsx.note.remove_picture', target)
  const cleared = await JSZip.loadAsync(await save())
  expect(await cleared.file('xl/comments1.xml')!.async('string')).toContain('Caption edited')
  expect(await cleared.file('xl/drawings/vmlDrawing1.vml')!.async('string')).not.toContain('type="frame"')
})

test('worksheet comment threads share the review pane, MCP, native undo and the saved Excel parts', async ({ page }) => {
  test.setTimeout(120_000)
  const { editor, execute, save, input, mimeType } = await openEditableWorkbook(page, 'discussion.xlsx')
  const cell = { sheet: 'Sheet1', address: 'A1' }
  const read = async (address = 'A1') => (await execute('xlsx.comment.read', { ...cell, address }))?.output
  expect(await read()).toMatchObject({ thread: null })
  await execute('xlsx.comment.add', { ...cell, author: 'Ada', text: 'Please check the total' })
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: /显示批注/ }).click()
  const pane = editor.getByRole('complementary', { name: '批注', exact: true })
  await expect(pane).toContainText('Please check the total')
  await pane.getByPlaceholder('回复…').fill('I checked it')
  await pane.getByRole('button', { name: '回复', exact: true }).click()
  const first = (await read()) as { thread: { id: string; author: string; replies: { id: string; text: string }[] } }
  expect(first.thread).toMatchObject({ author: 'Ada', replies: [{ text: 'I checked it' }] })
  await execute('xlsx.comment.reply', { ...cell, author: 'Bo', text: 'Matches <source> $1' })
  const replyId = first.thread.replies[0]!.id
  await execute('xlsx.comment.edit', { ...cell, messageId: replyId, text: 'I checked the source' })
  expect((await execute('xlsx.comment.read', { ...cell, limit: 1 }))?.output).toMatchObject({
    nextOffset: 1, thread: { replies: [{ id: replyId, text: 'I checked the source' }] },
  })
  expect((await execute('xlsx.comment.read', { ...cell, offset: 1, limit: 1 }))?.output).toMatchObject({
    nextOffset: null, thread: { replies: [{ author: 'Bo' }] },
  })
  await execute('xlsx.comment.set_resolved', { ...cell, resolved: true })
  await expect(pane).toContainText('已解决')
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ thread: { resolved: false, replies: [{}, { author: 'Bo' }] } })
  await execute('xlsx.history.redo', {})
  await execute('xlsx.note.set', { ...cell, address: 'C4', text: 'Plain note' })
  await execute('xlsx.comment.remove', cell)
  expect(await read()).toMatchObject({ thread: null })
  await execute('xlsx.history.undo', {})
  const bytes = await save()
  await expect(pane).toContainText('已解决')
  await test.info().attach('discussion.xlsx', { contentType: mimeType, body: bytes })
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('xl/threadedComments/threadedComment1.xml')!.async('string')).toContain('Matches &lt;source&gt; $1')
  expect(await zip.file('xl/persons/person.xml')!.async('string')).toContain('displayName="Ada"')
  expect(await zip.file('xl/comments1.xml')!.async('string')).toContain('Plain note')
  await input.setInputFiles({ name: 'reviewed.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('reviewed.xlsx')
  expect(await read()).toMatchObject({ thread: { id: first.thread.id, resolved: true, replies: [
    { id: first.thread.replies[0]!.id }, { author: 'Bo' },
  ] } })
  await execute('xlsx.row.insert', { sheet: 'Sheet1', row: 1, count: 1 })
  expect(await read('A2')).toMatchObject({ thread: { id: first.thread.id } })
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ thread: { id: first.thread.id } })
  await execute('xlsx.comment.set_resolved', { ...cell, resolved: false })
  await execute('xlsx.comment.reply', { ...cell, text: 'After reopening', author: 'Lin' })
  await execute('xlsx.row.delete', { sheet: 'Sheet1', row: 1, count: 1 })
  expect(await read()).toMatchObject({ thread: null })
  await execute('xlsx.history.undo', {})
  expect(await read()).toMatchObject({ thread: { resolved: false, replies: [{}, {}, { author: 'Lin', text: 'After reopening' }] } })
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('MCP pages the current worksheet formulas across a sparse gap and native undo', async ({ page }) => {
  test.setTimeout(100_000)
  const zip = await JSZip.loadAsync(await xlsxWithA1('seed'))
  zip.file('xl/worksheets/sheet1.xml',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    '<row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><f>3+1</f><v>4</v></c></row>' +
    '<row r="80000"><c r="D80000"><f>1+8</f><v>9</v></c></row></sheetData></worksheet>')
  const { execute, save, input, mimeType } = await openEditableWorkbook(page, 'inventory.xlsx', {
    buffer: await zip.generateAsync({ type: 'nodebuffer' }), readyText: '3 个公式实时重算',
  })
  const list = async (after?: string) => (await execute('xlsx.formula.list', {
    sheet: 'Sheet1', limit: 2, ...(after && { after }),
  }))?.output
  expect(await list()).toMatchObject({ items: [
    { address: 'A1', formula: '=1+1' }, { address: 'B1', formula: '=3+1' },
  ], nextAfter: 'B1' })
  expect(await list('B1')).toMatchObject({ items: [{ address: 'D80000', formula: '=1+8' }], nextAfter: null })
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'B1', values: [[6]] })
  await execute('xlsx.cell.set_formula', { sheet: 'Sheet1', address: 'C3', formula: '=B1+1' })
  expect(await list('A1')).toMatchObject({ items: [
    { address: 'C3', formula: '=B1+1' }, { address: 'D80000', formula: '=1+8' },
  ], nextAfter: null })
  await execute('xlsx.history.undo', {})
  expect(await list('A1')).toMatchObject({ items: [{ address: 'D80000' }], nextAfter: null })
  await execute('xlsx.history.redo', {})
  const bytes = await save()
  await input.setInputFiles({ name: 'reopened-inventory.xlsx', mimeType, buffer: bytes })
  expect(await list('A1')).toMatchObject({ items: [
    { address: 'C3', formula: '=B1+1' }, { address: 'D80000', formula: '=1+8' },
  ], nextAfter: null })
  await execute('xlsx.row.insert', { sheet: 'Sheet1', row: 1, count: 1 })
  expect(await list('A1')).toMatchObject({ items: [
    { address: 'A2', formula: '=1+1' }, { address: 'C4', formula: '=B2+1' },
  ], nextAfter: 'C4' })
  expect(await list('C4')).toMatchObject({ items: [{ address: 'D80001' }], nextAfter: null })
  await execute('xlsx.history.undo', {})
  expect(await list('C3')).toMatchObject({ items: [{ address: 'D80000' }], nextAfter: null })
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

for (const [kind, formula, file] of [
  ['direct', "B1+'Rates Raw'!A1", 'linked-budget.xlsx'],
  ['literal INDIRECT', `B1+INDIRECT("'Rates Raw'!$A$1")`, 'indirect-budget.xlsx'],
  ['fixed OFFSET', "B1+OFFSET('Rates Raw'!A2,-1,0)", 'offset-budget.xlsx'],
  ['cell-driven INDIRECT', 'B1+INDIRECT(C1)', 'indirect-address.xlsx'],
  ['cell-driven OFFSET', "B1+OFFSET('Rates Raw'!A1,C1,0)", 'offset-address.xlsx'],
] as const) {
  test(`a streamed workbook recalculates its visible cross-sheet formula and saves typed edits through undo (${kind})`, async ({ page }) => {
    test.setTimeout(90_000)
    const zip = await JSZip.loadAsync(await xlsxWithA1('seed'))
    const book = 'xl/workbook.xml',
      rels = 'xl/_rels/workbook.xml.rels',
      types = '[Content_Types].xml'
    const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const part = (rows: string) =>
      `<worksheet xmlns="${ns}"><sheetData>${rows}</sheetData></worksheet>`
    const indirectCell = kind === 'cell-driven INDIRECT'
    const variable = indirectCell || kind === 'cell-driven OFFSET'
    const pointer = indirectCell ? '<c r="C1" t="inlineStr"><is><t>\'Rates Raw\'!A1</t></is></c>'
      : variable ? '<c r="C1"><v>0</v></c>' : ''
    zip.file(
      'xl/worksheets/sheet1.xml',
      part(`<row r="1"><c r="A1"><f>${formula}</f><v>5</v></c><c r="B1"><v>2</v></c>${pointer}</row>`),
    )
    const others = [
      { n: 2, name: 'Rates Raw', rows: '<row r="1"><c r="A1"><v>3</v></c></row><row r="2"><c r="A2"><v>9</v></c></row>' },
      {
        n: 3,
        name: 'Archive',
        rows: `<row r="1"><c r="A1"><f>${variable ? '1+9' : 'INDIRECT("B1")'}</f><v>10</v></c></row><row r="80000">${variable ? '<c r="C80000"><v>9</v></c>' : ''}<c r="D80000" t="inlineStr"><is><r><rPr><i/></rPr><t>Archived</t></r></is></c></row>`,
      },
    ]
    for (const { n, name, rows } of others) {
      zip.file(
        book,
        (await zip.file(book)!.async('string')).replace(
          '</sheets>',
          `<sheet name="${name}" sheetId="${n}" r:id="tab${n}"/></sheets>`,
        ),
      )
      zip.file(
        rels,
        (await zip.file(rels)!.async('string')).replace(
          '</Relationships>',
          `<Relationship Id="tab${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/></Relationships>`,
        ),
      )
      zip.file(
        types,
        (await zip.file(types)!.async('string')).replace(
          '</Types>',
          `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
        ),
      )
      zip.file(`xl/worksheets/sheet${n}.xml`, part(rows))
    }
    const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, file, {
      buffer: await zip.generateAsync({ type: 'nodebuffer' }),
      readyText: variable ? '2 个公式实时重算' : '1 个公式实时重算',
    })
    const value = () =>
      page.evaluate(() => {
        const selection = window.__codexVisualHost.lastPollArguments?.selection as
          { activeCell?: { address: string; value: unknown } } | undefined
        return selection?.activeCell?.address === 'A1' ? selection.activeCell.value : null
      })
    const showA1 = async () => {
      const box = editor.getByRole('textbox', { name: 'Name Box' })
      await box.fill('A1')
      await box.press('Enter')
    }
    await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'B1', values: [[7]] })
    await showA1()
    await expect.poll(value).toBe(10)
    await execute('xlsx.history.undo', {})
    await showA1()
    await expect.poll(value).toBe(5)
    await execute('xlsx.history.redo', {})
    await showA1()
    await expect.poll(value).toBe(10)
    if (variable) {
      await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'C1', values: [[indirectCell ? 'Archive!C80000' : 1]] })
      await showA1()
      await expect.poll(value).toBe(16)
      await execute('xlsx.history.undo', {})
      await showA1()
      await expect.poll(value).toBe(10)
      await execute('xlsx.history.redo', {})
      await showA1()
      await expect.poll(value).toBe(16)
    }
    const bytes = await save()
    const result = await JSZip.loadAsync(bytes)
    await test.info().attach(file, { body: bytes, contentType: mimeType })
    const savedCell = await page.evaluate(xml => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml')
      const cell = doc.querySelector('c[r="A1"]')
      return { formula: cell?.querySelector('f')?.textContent, cached: cell?.querySelector('v')?.textContent }
    }, await result.file('xl/worksheets/sheet1.xml')!.async('string'))
    expect(savedCell).toEqual({ formula, cached: variable ? '16' : '10' })
    expect(await result.file('xl/worksheets/sheet3.xml')!.async('string')).toBe(part(others[1]!.rows))
    await input.setInputFiles({ name: file, mimeType, buffer: bytes })
    await showA1()
    await expect.poll(value).toBe(variable ? 16 : 10)
    expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
  })
}

test('combo Select Data and typed series edits share undo and preserve native plot axes', async ({
  page,
}) => {
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'combo.xlsx')
  await execute('xlsx.range.set_values', {
    sheet: 'Sheet1',
    range: 'A1:D5',
    values: [
      ['Quarter', 'Sales', 'Cost', 'Rate'],
      ['Jan', 80, 40, 0.5],
      ['Feb', 100, 57, 0.6],
      ['Mar', 90, 59, 0.4],
      ['Apr', 110, 51, 0.8],
    ],
  })
  await execute('xlsx.chart.add', {
    sheet: 'Sheet1',
    dataRange: 'A1:D5',
    type: 'combo',
    anchorCell: 'E2',
  })
  const initial = await save()
  await input.setInputFiles({ name: 'working-combo.xlsx', mimeType, buffer: initial })
  await expect(editor.locator('.workbook-status')).toContainText('working-combo.xlsx')
  const figure = editor.locator('.xlsx-chart')
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(1)
  await figure.click({ button: 'right' })
  await editor.getByText('选择数据…', { exact: true }).click()
  const dialog = editor.getByRole('dialog', { name: '选择数据源' })
  const plots = dialog.getByLabel('系列类型')
  const axes = dialog.getByLabel('次坐标轴')
  await expect(plots).toHaveCount(3)
  await expect(axes.nth(2)).toBeChecked()
  await plots.nth(1).selectOption('line')
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(2)
  await execute('xlsx.history.undo', {})
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(1)
  await execute('xlsx.history.redo', {})
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(2)
  const categories = ['Jan', 'Feb', 'Mar', 'Apr']
  const categoriesRef = "'Sheet1'!$A$2:$A$5"
  await execute('xlsx.chart.set_series', {
    chartId: 'file-chart-xl-charts-chart1-xml',
    series: [
      {
        name: 'Sales',
        values: [80, 100, 90, 110],
        categories,
        categoriesRef,
        valuesRef: "'Sheet1'!$B$2:$B$5",
        plot: 'barChart',
      },
      { name: 'Cost adjusted', values: [41, 55, 60, 52], categories, plot: 'lineChart' },
      {
        name: 'Rate',
        values: [0.5, 0.6, 0.4, 0.8],
        categories,
        categoriesRef,
        valuesRef: "'Sheet1'!$D$2:$D$5",
        plot: 'lineChart',
        secondaryAxis: true,
      },
    ],
  })
  const bytes = await save()
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('xl/charts/chart1.xml')!.async('string')
  const groups = [...xml.matchAll(/<c:(barChart|lineChart)>([\s\S]*?)<\/c:\1>/g)]
  expect(groups.map((g) => g[1])).toEqual(['barChart', 'lineChart', 'lineChart'])
  expect(groups[1]![2]).toContain('Cost adjusted')
  expect(groups[1]![2]).toContain('<c:axId val="100000002"/>')
  expect(groups[2]![2]).toContain('Rate')
  expect(groups[2]![2]).toContain('<c:axId val="100000004"/>')
  await input.setInputFiles({ name: 'reopened-combo.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('reopened-combo.xlsx')
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(2)
  await figure.click()
  await editor.getByRole('button', { name: '图表设计', exact: true }).click()
  await editor.getByRole('button', { name: '选择数据', exact: true }).click()
  await expect(axes.nth(1)).not.toBeChecked()
  await expect(axes.nth(2)).toBeChecked()
})

test('pivot value display modes share typed, dialog and native undo state after reopen', async ({
  page,
}) => {
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(
    page,
    'show-values.xlsx',
  )
  await execute('xlsx.range.set_values', {
    sheet: 'Sheet1',
    range: 'A1:B5',
    values: [
      ['Region', 'Sales'],
      ['East', 12],
      ['West', 30],
      ['East', 8],
      ['West', 10],
    ],
  })
  const base = { targetCell: 'E1', rowFields: ['Region'], columnFields: [], pageFields: [] }
  const metric = { field: 'Sales', aggregation: 'sum', numberFormat: null, baseField: 'Region' }
  await execute('xlsx.pivot.add', {
    sourceSheet: 'Sheet1',
    sourceRange: 'A1:B5',
    targetSheet: 'Sheet1',
    name: 'ByRegion',
    ...base,
    values: [{ ...metric, showAs: 'difference', baseItem: 'East' }],
  })
  const pivotId = 'xl/pivotTables/pivotTable1.xml'
  const initial = await save()
  await input.setInputFiles({ name: 'working-pivot.xlsx', mimeType, buffer: initial })
  await expect(editor.locator('.workbook-status')).toContainText('working-pivot.xlsx')
  const update = { pivotId, ...base, values: [{ ...metric, showAs: 'rankDescending' }] }
  await execute('xlsx.pivot.update', update)
  await execute('xlsx.history.undo', {})
  const undoZip = await JSZip.loadAsync(await save())
  expect(await undoZip.file(pivotId)!.async('string')).toContain('showDataAs="difference"')
  await execute('xlsx.pivot.update', update)
  await execute('xlsx.history.undo', {})
  await execute('xlsx.history.redo', {})
  const redone = await save()
  const zip = await JSZip.loadAsync(redone)
  expect(await zip.file(pivotId)!.async('string')).toContain('pivotShowAs="rankDescending"')
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  expect(sheet).toMatch(/<c\b[^>]*r="F2"[^>]*><v>2<\/v>/)
  await input.setInputFiles({ name: 'ranked-pivot.xlsx', mimeType, buffer: redone })
  await expect(editor.locator('.workbook-status')).toContainText('ranked-pivot.xlsx')
  const name = editor.getByRole('textbox', { name: 'Name Box' })
  await name.fill('E2')
  await name.press('Enter')
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await editor.getByRole('button', { name: /编辑数据透视表/ }).click()
  const dlg = editor.getByRole('dialog')
  const showAs = dlg.getByRole('combobox', { name: '显示方式' })
  await expect(showAs).toHaveValue('rankDescending')
  await showAs.selectOption('percentDiff')
  await expect(dlg.getByLabel('基字段')).toHaveValue('Region')
  await dlg.getByLabel('基项').fill('West')
  await dlg.getByRole('button', { name: /应用|确定/ }).click()
  const changed = await JSZip.loadAsync(await save())
  expect(await changed.file(pivotId)!.async('string')).toContain(
    'showDataAs="percentDiff" baseField="0" baseItem="1"',
  )
})

test('a column and XY chart keeps each series, numeric X spacing and cell links through editing and reopening', async ({ page }) => {
  test.setTimeout(120_000)
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'source.xlsx')
  await execute('xlsx.range.set_values', {
    sheet: 'Sheet1', range: 'A1:E4',
    values: [['Region', 'Budget', 'Sample', 'Y', 'Revised'], ['North', 14, 1, 2, 4],
      ['South', 28, 2, 8, 20], ['West', 21, 10, 4, 30]],
  })
  await execute('xlsx.chart.add', { sheet: 'Sheet1', dataRange: 'A1:C4', type: 'combo', anchorCell: 'G2' })
  const zip = await JSZip.loadAsync(await save())
  const chartPath = 'xl/charts/chart1.xml'
  const source = await zip.file(chartPath)!.async('string')
  const numeric = (tag: string, column: string, values: number[]) =>
    `<c:${tag}><c:numRef><c:f>Sheet1!$${column}$2:$${column}$4</c:f><c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="3"/>` +
    values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') + `</c:numCache></c:numRef></c:${tag}>`
  const scatter = '<c:scatterChart><c:scatterStyle val="marker"/><c:ser><c:idx val="1"/><c:order val="1"/>' +
    '<c:tx><c:v>Observations</c:v></c:tx><c:marker><c:symbol val="diamond"/></c:marker>' +
    numeric('xVal', 'C', [1, 2, 10]) + numeric('yVal', 'D', [2, 8, 4]) +
    '</c:ser><c:axId val="100000003"/><c:axId val="100000004"/></c:scatterChart>'
  const xAxis = '<c:valAx><c:axId val="100000003"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
    '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="100000004"/></c:valAx>'
  zip.file(chartPath, source.replace(/<c:lineChart>[\s\S]*?<\/c:lineChart>/, () => scatter)
    .replace(/<c:catAx>[\s\S]*?<\/c:catAx>/g, axis => axis.includes('val="100000003"') ? xAxis : axis))
  await input.setInputFiles({ name: 'sales-xy.xlsx', mimeType, buffer: await zip.generateAsync({ type: 'nodebuffer' }) })
  const figure = editor.locator('.xlsx-chart')
  const bars = figure.locator('svg rect')
  const dots = figure.locator('svg circle')
  await expect(figure).toContainText('Observations')
  await expect(bars).toHaveCount(3)
  await expect(dots).toHaveCount(3)
  const spacing = () => dots.evaluateAll(elements => {
    const [a, b, c] = elements.map(el => Number(el.getAttribute('cx')))
    return (c! - b!) / (b! - a!)
  })
  await expect.poll(spacing).toBeCloseTo(8, 4)
  await figure.locator('.chart-edit-button').click()
  await figure.locator('.chart-editor-series').first().locator('input').first().fill('E2:E4')
  await figure.locator('.chart-editor-apply').click()
  await expect(figure.locator('.chart-editor-apply')).toHaveCount(0)
  await execute('xlsx.chart.update', { chartId: 'file-chart-xl-charts-chart1-xml',
    series: [{ index: 1, name: 'Measurements', categories: ['0.5', '1.5', '6.5'], values: [-2, 3, 1] }] })
  await expect(figure).toContainText('Measurements')
  await expect.poll(spacing).toBeCloseTo(5, 4)
  await execute('xlsx.history.undo', {})
  await expect(figure).toContainText('Observations')
  await expect.poll(spacing).toBeCloseTo(8, 4)
  await execute('xlsx.history.redo', {})
  await expect(figure).toContainText('Measurements')
  for (const value of [8, 12]) {
    const before = await bars.first().getAttribute('height')
    await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'E2', values: [[value]] })
    await expect(bars.first()).not.toHaveAttribute('height', before!)
  }
  const bytes = await save()
  const saved = await JSZip.loadAsync(bytes)
  const native = await saved.file(chartPath)!.async('string')
  const bar = /<c:barChart>[\s\S]*?<\/c:barChart>/.exec(native)![0]
  const xy = /<c:scatterChart>[\s\S]*?<\/c:scatterChart>/.exec(native)![0]
  expect(bar).toMatch(/<c:f>[^<]*!\$E\$2:\$E\$4<\/c:f>/)
  expect(bar).toContain('<c:pt idx="0"><c:v>12</c:v></c:pt>')
  expect(bar).toContain('<c:v>North</c:v>')
  expect(xy).toContain('<c:marker><c:symbol val="diamond"/></c:marker>')
  expect(xy).toContain('<c:xVal><c:numLit><c:formatCode>0.0</c:formatCode>')
  expect(xy).toContain('<c:yVal><c:numLit>')
  expect(xy).toContain('<c:v>-2</c:v>')
  expect(native).toContain(xAxis)
  await test.info().attach('sales-xy.xlsx', { body: bytes, contentType: mimeType })
  await input.setInputFiles({ name: 'reopened-xy.xlsx', mimeType, buffer: bytes })
  await expect(editor.locator('.workbook-status')).toContainText('reopened-xy.xlsx')
  await expect(bars).toHaveCount(3)
  await expect.poll(spacing).toBeCloseTo(5, 4)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('column, area and line groups share Select Data, native undo and exported axes', async ({ page }) => {
  test.setTimeout(90_000)
  const { editor, input, mimeType, execute, save } = await openEditableWorkbook(page, 'plan.xlsx')
  await execute('xlsx.range.set_values', { sheet: 'Sheet1', range: 'A1:D5',
    values: [['Period', 'Actual', 'Plan', 'Rate'], ['Q1', 10, 2, 0.2], ['Q2', 20, 4, 0.4],
      ['Q3', 30, 6, 0.6], ['Q4', 40, 8, 0.8]] })
  const created = await execute('xlsx.chart.add', { sheet: 'Sheet1', dataRange: 'A1:D5', type: 'combo', anchorCell: 'F2' })
  const chartId = (created?.output as { visualId: string }).visualId
  const categories = ['Q1', 'Q2', 'Q3', 'Q4']
  await execute('xlsx.chart.set_series', { chartId, series: [
    { name: 'Actual', categories, values: [10, 20, 30, 40], plot: 'barChart' },
    { name: 'Plan', categories, values: [2, 4, 6, 8], plot: 'areaChart' },
    { name: 'Rate', categories, values: [0.2, 0.4, 0.6, 0.8], plot: 'lineChart', secondaryAxis: true },
  ] })
  const figure = editor.locator('.xlsx-chart')
  await expect(figure.locator('svg rect')).toHaveCount(4)
  await expect(figure.locator('svg polygon')).toHaveCount(1)
  await expect(figure.locator('polyline[data-series-index]')).toHaveCount(1)
  const chartPath = 'xl/charts/chart1.xml'
  const areaGroup = async (bytes: Buffer) => {
    const zip = await JSZip.loadAsync(bytes)
    const xml = await zip.file(chartPath)!.async('string')
    return /<c:areaChart>[\s\S]*?<\/c:areaChart>/.exec(xml)?.[0]
  }
  const added = await save()
  expect(await areaGroup(added)).toContain('<c:axId val="100000001"/><c:axId val="100000002"/>')
  await input.setInputFiles({ name: 'file-plan.xlsx', mimeType, buffer: added })
  await expect(editor.locator('.workbook-status')).toContainText('file-plan.xlsx')
  const polygon = figure.locator('svg polygon')
  const shapeBefore = await polygon.getAttribute('points')
  await figure.click({ button: 'right' })
  await editor.getByText('选择数据…', { exact: true }).click()
  const dialog = editor.getByRole('dialog', { name: '选择数据源' })
  await expect(dialog.getByLabel('系列类型').nth(1)).toHaveValue('area')
  const axes = dialog.getByLabel('次坐标轴')
  await axes.nth(1).check()
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toHaveCount(0)
  await expect(polygon).not.toHaveAttribute('points', shapeBefore!)
  const shapeAfter = await polygon.getAttribute('points')
  await execute('xlsx.history.undo', {})
  await expect(polygon).toHaveAttribute('points', shapeBefore!)
  await execute('xlsx.history.redo', {})
  await expect(polygon).toHaveAttribute('points', shapeAfter!)
  const moved = await save()
  expect(await areaGroup(moved)).toContain('<c:axId val="100000003"/><c:axId val="100000004"/>')
  await test.info().attach('three-family.xlsx', { body: moved, contentType: mimeType })
  await input.setInputFiles({ name: 'reopened-plan.xlsx', mimeType, buffer: moved })
  await expect(editor.locator('.workbook-status')).toContainText('reopened-plan.xlsx')
  await expect(polygon).toHaveAttribute('points', shapeAfter!)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('migration-start Excel resizes and renames a file table and saves What-If samples from the mounted sheet',async({page})=>{
  const {editor,execute,save}=await openEditableWorkbook(page,'Design.xlsx',{buffer:await xlsxWithTableSource(),readyText:'Design.xlsx'})
  await editor.getByRole('button',{name:'Format as Table',exact:true}).click()
  await editor.getByRole('option',{name:'表设计',exact:true}).click()
  const dialog = editor.getByRole('dialog',{name:'表设计'})
  await dialog.locator('input[name="firstColumn"]').check()
  await dialog.locator('button[type="submit"]').click()
  await expect(dialog).toHaveCount(0)
  await execute('xlsx.history.undo',{})
  await execute('xlsx.table.set_design',{sheet:'Sheet1',table:'SalesTable',range:'A1:C3'})
  await execute('xlsx.range.set_filter_values',{sheet:'Sheet1',range:'A1:C3',column:'A',values:['East'],includeBlank:false})
  await execute('xlsx.history.undo',{})
  await execute('xlsx.table.set_design',{sheet:'Sheet1',table:'SalesTable',name:'Revenue',range:'A1:C3',firstColumn:true,bandedColumns:true,filterButton:false})
  const check=async(bytes:Buffer)=>{
    const z=await JSZip.loadAsync(bytes)
    const t=await z.file('xl/tables/table1.xml')!.async('text')
    expect(t).toContain('displayName="Revenue"')
    expect(t).toContain('ref="A1:C3"')
    expect(t).toContain('showFirstColumn="1"')
    expect(t).not.toContain('<autoFilter')
    return z
  }
  await check(await save())
  await execute('xlsx.range.set_values',{sheet:'Sheet1',range:'E4:E6',values:[[1],[3],[5]]})
  await execute('xlsx.cell.set_formula',{sheet:'Sheet1',address:'F3',formula:'=H1*2'})
  await execute('xlsx.range.set_values',{sheet:'Sheet1',range:'H1',values:[[7]]})
  await execute('xlsx.calculation.data_table',{tableRange:'E3:F6',columnInputCell:'H1'})
  await execute('xlsx.history.undo',{})
  const restored=await check(await save())
  expect(await restored.file('xl/worksheets/sheet1.xml')!.async('text')).not.toMatch(/<c\b[^>]*r="F6"[^>]*>\s*<v>10</)
  await execute('xlsx.calculation.data_table',{tableRange:'E3:F6',columnInputCell:'H1'})
  const z=await check(await save()), data=await z.file('xl/worksheets/sheet1.xml')!.async('text')
  for(const [address,value] of [['F4',2],['F5',6],['F6',10],['H1',7]]) expect(data).toMatch(new RegExp('<c\\b[^>]*r="'+address+'"[^>]*>\\s*<v>'+value+'</v>'))
  await editor.getByRole('button',{name:'数据',exact:true}).first().click()
  await editor.getByRole('button',{name:/模拟分析/}).first().click()
  await expect(editor.getByText(/模拟运算表|数据表/, {exact:false}).last()).toBeVisible()
})
