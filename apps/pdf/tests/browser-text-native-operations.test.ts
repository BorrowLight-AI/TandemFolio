/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { Blob as NodeBlob } from 'node:buffer'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import * as hostBridge from '@tandemfolio/host-bridge'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { beforeAll, describe, expect, it, vi } from 'vitest'

import {
  applyBrowserTextEdits,
  validateBrowserTextEdits,
} from '../src/domain/browser-text-edit'

async function textPdf(text: string, family: StandardFonts = StandardFonts.Helvetica): Promise<Uint8Array> {
  const document = await PDFDocument.create()
  const page = document.addPage([600, 800])
  const font = await document.embedFont(family)
  page.drawText(text, { x: 50, y: 700, size: 12, font })
  return document.save({ useObjectStreams: false })
}

async function twoRunPdf(): Promise<Uint8Array> {
  const document = await PDFDocument.create()
  const page = document.addPage([600, 800])
  const font = await document.embedFont(StandardFonts.Helvetica)
  page.drawText('Delete ', { x: 50, y: 700, size: 12, font })
  page.drawText('both', { x: 90, y: 700, size: 12, font })
  return document.save({ useObjectStreams: false })
}

describe('native browser PDF text operations', () => {
  beforeAll(() => {
    vi.stubGlobal('Blob', NodeBlob)
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      font: '',
      measureText: (text: string) => ({ width: text.length * 7 }),
    } as unknown as CanvasRenderingContext2D)
  })

  it('keeps the original standard monospace font when replacing nearby Latin text', async () => {
    const original = await textPdf('First', StandardFonts.CourierBoldOblique)
    const result = await applyBrowserTextEdits(original, [{
      pageIndex: 0, rect: [40, 690, 150, 720], oldText: 'First', newText: 'Second', fontSize: 12, newFontSize: 18,
    }])
    expect(result.skipped).toEqual([])
    const { loadPdfJsForNodeEvidence } = await import('../../../tests/visual/pdfjs-node-bootstrap')
    const { getDocument, OPS } = await loadPdfJsForNodeEvidence()
    const fontOf = async (bytes: Uint8Array) => {
      const task = getDocument({ data: bytes.slice(), useSystemFonts: true, fontExtraProperties: true })
      try {
        const page = await (await task.promise).getPage(1)
        const operators = await page.getOperatorList()
        const index = operators.fnArray.indexOf(OPS.setFont)
        if (index < 0) throw new Error('Expected a native text font')
        return (page.commonObjs.get(operators.argsArray[index]![0]) as {name: string}).name

      } finally { await task.destroy() }
    }
    expect(await fontOf(original)).toBe('Courier-BoldOblique')
    expect(await fontOf(result.bytes)).toEqual(await fontOf(original))
  })

  it('matches the actual line-end hyphen when the same PDF continues the word on another line', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([600, 800])
    const font = await doc.embedFont(StandardFonts.Helvetica)
    page.drawText('a hyphen-', { x: 50, y: 700, size: 12, font })
    page.drawText('ated word', { x: 50, y: 680, size: 12, font })
    const bytes = await doc.save()
    const edit = {
      pageIndex: 0,
      rect: [40, 699, 160, 719] as [number, number, number, number],
      oldText: 'a hyphen-',
      newText: 'the hyphen-',
      fontSize: 12,
    }
    expect(await validateBrowserTextEdits(bytes, [edit])).toMatchObject([{ reason: null }])
    const result = await applyBrowserTextEdits(bytes, [edit])
    expect(result.skipped).toEqual([])
    expect(
      await validateBrowserTextEdits(result.bytes, [
        { ...edit, oldText: edit.newText },
        { ...edit, oldText: 'no hyphen here' },
      ]),
    ).toMatchObject([{ reason: null }, { reason: 'the addressed text could not be matched' }])
  })

  it('keeps RTL vowel points and logical styles together and leaves mixed lines in input order', async () => {
    vi.spyOn(hostBridge, 'readLiveEditorBundledFontAsset').mockImplementation(async (name) => {
      const bytes = await readFile(resolve('../docs/src/renderer/fonts', name))
      return Uint8Array.from(bytes).buffer
    })
    const result = await applyBrowserTextEdits(await textPdf('First'), [
      {
        pageIndex: 0,
        rect: [40, 690, 140, 720],
        oldText: 'First',
        newText: 'שָׁלוֹם\nא2ב\nא٢ב\nאAב',
        fontSize: 12,
        newFont: 'arial',
        styleRuns: [{ start: 0, end: 3, size: 17, color: [255, 0, 0] }],
      },
    ])
    expect(result.skipped).toEqual([])
    const { loadPdfJsForNodeEvidence } = await import('../../../tests/visual/pdfjs-node-bootstrap')
    const { getDocument, OPS } = await loadPdfJsForNodeEvidence()
    const task = getDocument({ data: result.bytes.slice() })
    try {
      const page = await (await task.promise).getPage(1)
      const operators = await page.getOperatorList()
      const painted = []
      let size = 0
      let fillColor = '#000000'
      for (const [index, op] of operators.fnArray.entries()) {
        const args = operators.argsArray[index]!
        if (op === OPS.setFont) size = args[1]
        if (op === OPS.setFillRGBColor) fillColor = args[0]
        if (op !== OPS.showText) continue
        const glyphs = args[0] as { unicode: string }[]
        painted.push({ size, fillColor, text: glyphs.map((glyph) => glyph.unicode).join('') })
      }
      expect(painted.slice(0, 2)).toEqual([
        { size: 12, fillColor: '#000000', text: 'םוֹל' },
        { size: 17, fillColor: '#ff0000', text: 'שָׁ' },
      ])
      expect(
        painted
          .slice(2)
          .map((run) => run.text)
          .join(''),
      ).toBe('א2בא٢באAב')
    } finally {
      await task.destroy()
    }
  })

  it('moves an exact text run without rebuilding its glyphs', async () => {
    const result = await applyBrowserTextEdits(await textPdf('Move me'), [
      {
        pageIndex: 0,
        rect: [40, 690, 120, 720],
        oldText: 'Move me',
        newText: 'Move me',
        fontSize: 12,
        translate: [120, 0],
      },
    ])

    expect(result.skipped).toEqual([])
    await expect(
      validateBrowserTextEdits(result.bytes, [
        {
          pageIndex: 0,
          rect: [160, 690, 240, 720],
          oldText: 'Move me',
          newText: 'Move me',
          fontSize: 12,
        },
      ]),
    ).resolves.toMatchObject([{ reason: null }])
  })

  it('persists selection-level text styles as separate native text runs', async () => {
    const result = await applyBrowserTextEdits(await textPdf('Color'), [
      {
        pageIndex: 0,
        rect: [40, 690, 120, 720],
        oldText: 'Color',
        newText: 'Color',
        fontSize: 12,
        origin: [50, 700],
        newColor: [255, 0, 0],
        styleRuns: [{ start: 2, end: 5, color: [0, 0, 255], bold: true }],
      },
    ])

    expect(result.skipped).toEqual([])
    await expect(
      validateBrowserTextEdits(result.bytes, [
        {
          pageIndex: 0,
          rect: [40, 690, 140, 720],
          oldText: 'Color',
          newText: 'Color',
          fontSize: 12,
        },
      ]),
    ).resolves.toMatchObject([
      {
        reason: null,
        baseColor: [255, 0, 0],
        colorRuns: [
          { start: 0, end: 2, color: [255, 0, 0] },
          { start: 2, end: 5, color: [0, 0, 255] },
        ],
      },
    ])
  })

  it('replaces a selected fragment inside one native text object without dropping its neighbors', async () => {
    const result = await applyBrowserTextEdits(await textPdf('Hello world'), [
      {
        pageIndex: 0,
        rect: [77, 690, 120, 720],
        oldText: 'world',
        newText: 'PDF',
        fontSize: 12,
      },
    ])

    expect(result.skipped).toEqual([])
    await expect(
      validateBrowserTextEdits(result.bytes, [
        {
          pageIndex: 0,
          rect: [40, 690, 130, 720],
          oldText: 'Hello PDF',
          newText: 'Hello PDF',
          fontSize: 12,
        },
      ]),
    ).resolves.toMatchObject([{ reason: null }])
  })

  it('deletes every matched native text object when the final text is empty', async () => {
    const result = await applyBrowserTextEdits(await twoRunPdf(), [
      {
        pageIndex: 0,
        rect: [40, 690, 140, 720],
        oldText: 'Delete both',
        newText: '',
        fontSize: 12,
      },
    ])

    expect(result.skipped).toEqual([])
    await expect(
      validateBrowserTextEdits(result.bytes, [
        {
          pageIndex: 0,
          rect: [40, 690, 140, 720],
          oldText: 'Delete both',
          newText: 'Delete both',
          fontSize: 12,
        },
      ]),
    ).resolves.toEqual([{ reason: 'the addressed text could not be matched' }])
  })
})
