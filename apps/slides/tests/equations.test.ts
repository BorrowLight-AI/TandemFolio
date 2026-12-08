// @vitest-environment node
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { createBlankPptx } from '@genoffice/pptx-engine'
import {
  EQUATION_INLINE_SLIDE,
  EQUATION_TABLE_CELL_SLIDE,
} from '../../../packages/pptx-engine/tests/fixtures/powerpoint-equations'
import { createBrowserSlidesHost } from '../src/renderer/host/browser-slides-api'
import { BrowserPresentation } from '../src/renderer/host/browser-presentation'
import { EQUATION_GALLERY } from '../src/renderer/insert-presets'

async function importedSlide(xml: string) {
  const deck = await JSZip.loadAsync(await createBlankPptx())
  deck.file('ppt/slides/slide1.xml', xml)
  return BrowserPresentation.open(
    'powerpoint.pptx',
    await deck.generateAsync({ type: 'arraybuffer' }),
  )
}

describe('native PowerPoint equations in the mounted presentation', () => {
  it('inserts each Ribbon template as editable Office Math', async () => {
    const deck = await BrowserPresentation.blank()
    for (const preset of EQUATION_GALLERY) {
      const shape = await deck.insertEquation({ slideIndex: 0, latex: preset.latex })
      expect(
        deck.listEquations(0).find((eq) => eq.objectId === shape?.objectId)?.latex,
        preset.text,
      ).toBeTruthy()
    }
  })
  it('lays out an editable fraction as one tall glyph with a fraction bar in the slide render tree', async () => {
    const deck = await BrowserPresentation.blank()
    const added = await deck.insertEquation({ slideIndex: 0, latex: '\\frac{12}{5}' })
    const node = added!.slide.nodes.find((n) => n.sourceId === added!.objectId)
    if (node?.type !== 'text' && node?.type !== 'shape') throw new Error('Missing fraction shape')
    const line = node.text!.lines[0]!
    expect(line.runs).toHaveLength(1)
    const run = line.runs[0]!
    expect(run.image).toMatch(/^data:image\/svg\+xml;base64,/)
    const svg = Buffer.from(run.image!.split(',')[1]!, 'base64').toString()
    expect(svg).toContain('<rect ')
    expect(run.ascentPx! + run.equation!.descentPx).toBeGreaterThan(run.fontSizePx)
    expect(line.height).toBeGreaterThanOrEqual(run.ascentPx! + run.equation!.descentPx - 0.01)
  })
  it('inserts an editable fraction with a readable fallback and one undo entry, then reopens it', async () => {
    const presentation = await BrowserPresentation.blank()
    const added = await presentation.insertEquation({ slideIndex: 0, latex: '\\frac{12}{5}' })
    expect(added?.objectId).toBeTruthy()
    expect(presentation.canUndo).toBe(true)
    const bytes = await presentation.checkpoint()
    const file = await JSZip.loadAsync(bytes)
    const xml = await file.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(/<mc:Choice\b[^>]*Requires="a14"[^>]*>[\s\S]*?<m:f>/)
    expect(xml).toMatch(/<m:num>[\s\S]*?<m:t>12<\/m:t>/)
    expect(xml).toMatch(/<m:den>[\s\S]*?<m:t>5<\/m:t>/)
    expect(xml).toMatch(/<mc:Fallback\b[^>]*>[\s\S]*?<a:t>12\/5<\/a:t>/)
    const reopened = await BrowserPresentation.open('equation.pptx', new Uint8Array(bytes).buffer)
    const equations = reopened.listEquations(0)
    expect(equations).toMatchObject([{ latex: '\\frac{12}{5}', paragraph: 0, run: 0 }])
    await presentation.undo()
    expect(presentation.listEquations(0)).toEqual([])
    expect(presentation.canUndo).toBe(false)
    await presentation.redo()
    expect(presentation.listEquations(0)).toMatchObject([{ latex: '\\frac{12}{5}' }])
  })
  it('updates an inline PowerPoint formula in place, refreshes its fallback and can undo to the imported bytes', async () => {
    const presentation = await importedSlide(EQUATION_INLINE_SLIDE)
    const [equation] = presentation.listEquations(0)
    expect(equation).toMatchObject({ paragraph: 0, run: 1 })
    expect(equation?.latex).toBeTruthy()
    const target = { slideIndex: 0, objectId: equation!.objectId, paragraph: 0, run: 1 }
    expect(await presentation.updateEquation({ ...target, latex: '\\sqrt{49}' })).toMatchObject({
      changed: true,
    })
    expect(await presentation.updateEquation({ ...target, latex: '\\sqrt{49}' })).toMatchObject({
      changed: false,
    })
    const saved = await JSZip.loadAsync(await presentation.checkpoint())
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(/<a:t>before <\/a:t>[\s\S]*?<m:rad>[\s\S]*?<a:t> after<\/a:t>/)
    const fallback = xml.slice(xml.indexOf('<mc:Fallback'))
    expect(fallback).toContain('49')
    expect(fallback).not.toContain('<a:blipFill>')
    expect((await importedSlide(xml)).listEquations(0)[0]?.latex).toBe('\\sqrt{49}')
    await presentation.undo()
    const restored = await JSZip.loadAsync(await presentation.checkpoint())
    expect(await restored.file('ppt/slides/slide1.xml')!.async('string')).toBe(
      EQUATION_INLINE_SLIDE,
    )
    expect(presentation.canUndo).toBe(false)
  })

  it('keeps the authored size and colour when changing the structure of an imported equation', async () => {
    const styled = EQUATION_INLINE_SLIDE.replace(/<a14:m>[\s\S]*?<\/a14:m>/, (m) =>
      m.replace(
        /<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g,
        '<a:rPr sz="3200"><a:solidFill><a:srgbClr val="A13120"/></a:solidFill></a:rPr>',
      ),
    )
    const deck = await importedSlide(styled)
    const [eq] = deck.listEquations(0)
    await deck.updateEquation({ ...eq!, slideIndex: 0, latex: '\\frac{2}{9}' })
    const saved = await JSZip.loadAsync(await deck.checkpoint())
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    const math = /<a14:m>[\s\S]*?<\/a14:m>/.exec(xml)![0]
    expect(math).toMatch(
      /<m:num>[\s\S]*?<a:rPr[^>]* sz="3200"[^>]*><a:solidFill><a:srgbClr val="A13120"/,
    )
  })

  it('preserves a PowerPoint formula outside the editable LaTeX subset, including its fallback picture', async () => {
    const angled =
      '<a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
      '<m:f><m:fPr><m:type m:val="skw"/></m:fPr><m:num><m:r><m:t>3</m:t></m:r></m:num>' +
      '<m:den><m:r><m:t>7</m:t></m:r></m:den></m:f></m:oMath></a14:m>'
    const xml = EQUATION_INLINE_SLIDE.replace(/<a14:m>[\s\S]*?<\/a14:m>/, angled)
    const deck = await importedSlide(xml)
    const [eq] = deck.listEquations(0)
    expect(eq?.latex).toBeNull()
    await expect(deck.updateEquation({ ...eq!, slideIndex: 0, latex: 'x' })).rejects.toThrow(
      /LaTeX/,
    )
    expect(deck.canUndo).toBe(false)
    const saved = await JSZip.loadAsync(await deck.checkpoint())
    expect(await saved.file('ppt/slides/slide1.xml')!.async('string')).toBe(xml)
  })

  it('updates a native equation in its addressed table cell and restores the original table on undo', async () => {
    const presentation = await importedSlide(EQUATION_TABLE_CELL_SLIDE)
    const equations = presentation.listEquations(0)
    expect(equations).toHaveLength(1)
    const original = equations[0]!
    expect(original.cell).toEqual({ row: 1, column: 0 })
    expect(original.latex).toBeTruthy()
    const op = { ...original, slideIndex: 0, latex: '\\frac{7}{3}' }
    expect(await presentation.updateEquation(op)).toMatchObject({ changed: true })
    const zip = await JSZip.loadAsync(await presentation.checkpoint())
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(/<mc:Choice\b[\s\S]*?<p:graphicFrame>[\s\S]*?<m:f>/)
    expect(xml.slice(xml.indexOf('<mc:Fallback'))).toContain('<a:t>7/3</a:t>')
    expect((await importedSlide(xml)).listEquations(0)).toMatchObject([
      { cell: { row: 1, column: 0 }, latex: '\\frac{7}{3}' },
    ])
    await presentation.undo()
    const restored = await JSZip.loadAsync(await presentation.checkpoint())
    expect(await restored.file('ppt/slides/slide1.xml')!.async('string')).toBe(
      EQUATION_TABLE_CELL_SLIDE,
    )
  })

  it('edits the native equation of a grouped text box without splitting its compatibility branches', async () => {
    const frame =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></p:grpSpPr>'
    const xml = EQUATION_INLINE_SLIDE.replace(
      '<mc:AlternateContent',
      frame + '<mc:AlternateContent',
    ).replace('</mc:AlternateContent>', '</mc:AlternateContent></p:grpSp>')
    const deck = await importedSlide(xml)
    const eq = deck.listEquations(0)[0]
    expect(eq?.groupId).toBeTruthy()
    expect(
      await deck.updateEquation({ ...eq!, slideIndex: 0, latex: '\\frac{2}{9}' }),
    ).toMatchObject({ changed: true })
    const saved = await JSZip.loadAsync(await deck.checkpoint())
    const slideXml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    expect(slideXml).toMatch(/<p:grpSp>[\s\S]*?<mc:Choice\b[\s\S]*?<m:f>/)
    expect(slideXml.slice(slideXml.indexOf('<mc:Fallback'))).toContain('2/9')
    expect((await importedSlide(slideXml)).listEquations(0)).toMatchObject([
      { latex: '\\frac{2}{9}' },
    ])
    await deck.undo()
    const restored = await JSZip.loadAsync(await deck.checkpoint())
    expect(await restored.file('ppt/slides/slide1.xml')!.async('string')).toBe(xml)
  })

  it('inserts at a text offset with both halves of the existing formatted run intact', async () => {
    const presentation = await BrowserPresentation.blank()
    const box = await presentation.addElementEmu({
      slideIndex: 0,
      kind: 'textbox',
      xEmu: 1000,
      yEmu: 1000,
      widthEmu: 1000000,
      heightEmu: 500000,
      paragraphs: [{ runs: [{ text: 'left right', bold: true }] }],
    })
    const target = { objectId: box!.objectId, paragraph: 0, offset: 5 }
    await presentation.insertEquation({ slideIndex: 0, target, latex: '\\frac{2}{3}' })
    expect(presentation.listEquations(0)).toMatchObject([
      { objectId: box!.objectId, paragraph: 0, run: 1, latex: '\\frac{2}{3}' },
    ])
    const zip = await JSZip.loadAsync(await presentation.checkpoint())
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(/<a:rPr[^>]* b="1"[^>]*\/>.*?<a:t>left <\/a:t>[\s\S]*?<a14:m>/)
    expect(xml).toMatch(/<\/a14:m><a:r><a:rPr[^>]* b="1"[^>]*\/><a:t>right<\/a:t>/)
    await expect(
      presentation.insertEquation({ slideIndex: 0, target: { ...target, offset: 6 }, latex: 'x' }),
    ).rejects.toThrow(/equation|field/i)
    await presentation.undo()
    expect(presentation.listEquations(0)).toHaveLength(0)
  })

  it('retains the native table equation when the cell editor commits adjacent text', async () => {
    const presentation = await importedSlide(EQUATION_TABLE_CELL_SLIDE)
    const [eq] = presentation.listEquations(0)
    const { row, column } = eq!.cell!
    const rendered = await presentation.setTableCellContent({
      slideIndex: 0,
      tableId: eq!.objectId,
      row,
      column,
      paragraphs: [
        { srcPara: eq!.paragraph, runs: [{ srcRun: eq!.run, text: eq!.text }, { text: ' units' }] },
      ],
    })
    expect(rendered).toBeTruthy()
    const saved = await JSZip.loadAsync(await presentation.checkpoint())
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    expect((await importedSlide(xml)).listEquations(0)).toMatchObject([{ latex: eq!.latex }])
    expect(xml).toContain(' units')
  })

  it('uses one native history for typed insertion, equation discovery, UI changes and stale-target rejection', async () => {
    const host = createBrowserSlidesHost()
    await host.api.newBlank(960)
    let commandId = 0
    const execute = (operation: string, args: Record<string, unknown>) =>
      host.adapter.execute({
        commandId: 'math-' + ++commandId,
        baseRevision: commandId - 1,
        operation,
        arguments: args,
      })
    const added = await execute('pptx.equation.insert', { slideIndex: 0, latex: '\\frac{1}{2}' })
    expect(added).toMatchObject({ ok: true })
    const list = await execute('pptx.equation.list', { slideIndex: 0, limit: 1 })
    expect(list).toMatchObject({
      ok: true,
      output: { total: 1, nextOffset: null, items: [{ latex: '\\frac{1}{2}' }] },
    })
    if (!added.ok) throw new Error('Equation missing')
    const target = { slideIndex: 0, objectId: String(added.output?.objectId), paragraph: 0, run: 0 }
    expect(await host.api.updateEquation({ ...target, latex: 'a^2' })).toMatchObject({
      changed: true,
    })
    expect(
      await execute('pptx.equation.update', {
        ...target,
        expectedLatex: '\\frac{1}{2}',
        latex: 'y',
      }),
    ).toMatchObject({ ok: false })
    expect(await execute('pptx.equation.update', { ...target, latex: '\\sqrt{9}' })).toMatchObject({
      ok: true,
      output: { changed: true },
    })
    expect(await execute('pptx.history.undo', {})).toMatchObject({ ok: true })
    expect(await host.api.listEquations(0)).toMatchObject([{ latex: '{a}^{2}' }])
  })
})
