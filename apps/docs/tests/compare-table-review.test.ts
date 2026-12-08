// Modified by TandemFolio contributors for native review of plain table cell text.
import { Editor } from '@tiptap/core'
import { compareDocuments, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx, spanningQuoteTable } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { packageXmlProblems } from '../../../packages/docx-engine/tests/helpers/strict-xml'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { collectRevisions } from '../src/renderer/editor/revisions'
import { executeDocxOperation } from '../src/renderer/operations/registry'

const services = { loadStaged: () => {}, save: async () => ({ fileName: 'test.docx' }) }
const table = (rows: string[][]) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  rows[0]!.map(() => '<w:gridCol w:w="2300"/>').join('') +
  '</w:tblGrid>' +
  rows
    .map(
      (row) =>
        '<w:tr>' +
        row
          .map(
            (cell) => '<w:tc><w:tcPr><w:tcW w:w="2300" w:type="dxa"/></w:tcPr>' + cell + '</w:tc>',
          )
          .join('') +
        '</w:tr>',
    )
    .join('') +
  '</w:tbl>'
const para = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`
const oldCell = para('Pay the old price') + para('USD')
const newCell = para('Pay the new price') + para('EUR')
const stable = '<w:p w:rsidR="00112233"><w:r><w:rPr><w:b/></w:rPr><w:t>Stable</w:t></w:r></w:p>'

it('reviews both complete layouts when a changed column crosses a merged body cell', async () => {
  const doc = async (tax: boolean) => parseDocx(await buildDocx({ bodyXml: spanningQuoteTable(tax) + stable }))
  for (const insert of [true, false]) {
    const original = await doc(!insert), revised = await doc(insert)
    const tracked = await parseDocx((await compareDocuments(original, revised, { author: 'Lin' })).bytes)
    const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
    try {
      expect(collectRevisions(editor.state.doc).every(r => r.author === 'Lin')).toBe(true)
      for (const decision of ['reject', 'accept'] as const) {
        const result = await executeDocxOperation(editor, { operation: 'docx.revision.apply_decision', arguments: { scope: 'all', decision } }, services)
        expect(result).toMatchObject({ ok: true, output: { remaining: 0 } })
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
        const checked = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
        expect(checked.blocks.filter(b => b.table).map(b => b.originalXml)).toEqual([spanningQuoteTable((decision === 'accept') === insert)])
        expect(checked.internal.documentXml).toContain(stable)
        expect(editor.commands.undo()).toBe(true)
      }
    } finally { editor.destroy() }
  }
})

it.each(['accept', 'reject'] as const)(
  'reopens a native table redline and saves %s decisions without changing either input',
  async (decision) => {
    const source = async (cell: string) =>
      buildDocx({
        bodyXml: table([
          [stable, cell],
          [para('Total'), para('42')],
        ]),
      })
    const original = await source(oldCell)
    const revised = await source(newCell)
    const originalBefore = original.slice()
    const revisedBefore = revised.slice()
    const output = await compareDocuments(await parseDocx(original), await parseDocx(revised), {
      author: 'Table reviewer',
    })
    expect(output.summary.changedParagraphs).toBe(2)
    expect(await packageXmlProblems(output.bytes)).toEqual([])
    const parsed = await parseDocx(output.bytes)
    expect(parsed.internal.documentXml).toContain(stable)
    expect(parsed.internal.documentXml).toContain('<w:tbl>')
    expect(parsed.internal.documentXml).toMatch(/<w:delText[^>]*>old<\/w:delText>/)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    try {
      expect(collectRevisions(editor.state.doc).map((r) => r.author)).toEqual(
        Array(4).fill('Table reviewer'),
      )
      const answer = await executeDocxOperation(
        editor,
        { operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' } },
        services,
      )
      expect(answer).toMatchObject({ ok: true, output: { remaining: 0 } })
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const result = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const expected = await parseDocx(decision === 'accept' ? revised : original)
      expect(result.blocks[0]?.table?.rows.map((row) => row.map((cell) => cell.paras))).toEqual(
        expected.blocks[0]?.table?.rows.map((row) => row.map((cell) => cell.paras)),
      )
      expect(result.internal.documentXml).not.toMatch(/<w:(del|ins)\b/)
      expect(editor.commands.undo()).toBe(true)
      expect(collectRevisions(editor.state.doc)).toHaveLength(4)
      expect(original).toEqual(originalBefore)
      expect(revised).toEqual(revisedBefore)
    } finally {
      editor.destroy()
    }
  },
)

it('compares a single cell with completely different text', async () => {
  const doc = async (text: string) => parseDocx(await buildDocx({ bodyXml: table([[para(text)]]) }))
  const output = await compareDocuments(await doc('ABC'), await doc('XYZ'), { author: 'Single' })
  expect(output.summary.changedParagraphs).toBe(1)
  expect((await parseDocx(output.bytes)).internal.documentXml).toContain(
    '<w:delText xml:space="preserve">ABC</w:delText>',
  )
})

it('reviews wording in horizontally and vertically merged body cells without splitting their grid', async () => {
  const cell = (props: string, text: string) => '<w:tc><w:tcPr>' + props + '</w:tcPr>' + para(text) + '</w:tc>'
  const source = (value: string) => buildDocx({
    bodyXml: '<w:tbl><w:tblGrid>' + '<w:gridCol w:w="1800"/>'.repeat(3) + '</w:tblGrid>' +
      '<w:tr>' + cell('<w:gridSpan w:val="2"/>', 'Budget ' + value) + cell('', 'USD') + '</w:tr>' +
      '<w:tr>' + cell('<w:vMerge w:val="restart"/>', 'Quarter ' + value) + cell('', 'Price') + cell('', '20') + '</w:tr>' +
      '<w:tr>' + cell('<w:vMerge/>', '') + cell('', 'Tax') + cell('', '2') + '</w:tr></w:tbl>',
  })
  const [before, after] = await Promise.all([source('draft'), source('final')].map(async doc => parseDocx(await doc)))
  const tracked = await parseDocx((await compareDocuments(before!, after!)).bytes)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
  try {
    expect(collectRevisions(editor.state.doc)).toHaveLength(4)
    for (const decision of ['reject', 'accept'] as const) {
      const result = await executeDocxOperation(editor, {
        operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' },
      }, services)
      expect(result).toMatchObject({ ok: true, output: { remaining: 0 } })
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
      const reopened = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
      const expected = decision === 'reject' ? before! : after!
      const shape = (doc: typeof tracked) => doc.blocks[0]!.table!.rows.map(row =>
        row.map(c => [c.colSpan, c.vMerge, c.paras]))
      expect(shape(reopened)).toEqual(shape(expected))
      expect(reopened.blocks[0]!.table!.colWidthsTwips).toEqual([1800, 1800, 1800])
      expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})

it('reviews body merge and split alternatives without leaving a continuation after a one-item decision', async () => {
  const cell = (pr: string, value: string) => '<w:tc><w:tcPr>' + pr + '</w:tcPr>' + para(value) + '</w:tc>'
  const row = (...cells: string[]) => '<w:tr>' + cells.join('') + '</w:tr>'
  const grid = '<w:tblGrid><w:gridCol w:w="1605"/><w:gridCol w:w="1905"/></w:tblGrid>'
  const version = (wide: boolean) => buildDocx({ bodyXml: '<w:tbl>' + grid + (wide
    ? row(cell('', 'Invoice'), cell('', 'EUR')) + row(cell('<w:vMerge w:val="restart"/>', 'Travel'), cell('', 'Trip A')) +
      row(cell('<w:vMerge/>', ''), cell('', 'Trip B'))
    : row(cell('<w:gridSpan w:val="2"/>', 'Invoice')) + row(cell('', 'Team A'), cell('', 'Train')) +
      row(cell('', 'Team B'), cell('', 'Hotel'))) + row(cell('', 'Approved'), cell('', 'Finance')) + '</w:tbl>' })
  const original = await parseDocx(await version(false)), revised = await parseDocx(await version(true))
  const marked = await parseDocx((await compareDocuments(original, revised, { author: 'Lin' })).bytes)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(marked.blocks) as never })
  const save = async () => parseDocx(await saveDocx(marked, pmDocToSavePlan(editor.getJSON() as PmNode, marked.blocks).saveBlocks))
  try {
    const group = collectRevisions(editor.state.doc).find(r => r.kind === 'rowIns' && editor.state.doc.nodeAt(r.from)?.firstChild?.attrs.rowspan === 2)!
    editor.commands.setTextSelection(group.from + 3)
    await executeDocxOperation(editor, { operation: 'docx.revision.apply_decision', arguments: { scope: 'current', decision: 'reject' } }, services)
    const partial = (await save()).internal.documentXml
    expect(partial).not.toMatch(/<w:vMerge\b/)
    expect(partial).not.toContain('Trip B')
    expect(partial).toContain(grid)
    expect(partial).not.toContain('<w:tblLayout')
    expect(editor.commands.undo()).toBe(true)
    for (const decision of ['accept', 'reject'] as const) {
      await executeDocxOperation(editor, { operation: 'docx.revision.apply_decision', arguments: { scope: 'all', decision } }, services)
      const saved = await save()
      const content = (doc: typeof marked) => doc.blocks[0]!.table!.rows.map(r => r.map(c => [c.colSpan, c.vMerge, c.paras]))
      expect(content(saved)).toEqual(content(decision === 'accept' ? revised : original))
      expect(saved.blocks[0]!.table!.colWidthsTwips).toEqual([1605, 1905])
      expect(saved.internal.documentXml).toContain(row(cell('', 'Approved'), cell('', 'Finance')))
      expect(saved.internal.documentXml).not.toContain('<w:tblLayout')
      expect(saved.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
      expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})

it('reviews nested table text alongside an edit in the same outer cell and saves both decisions', async () => {
  const { compareDocxBytes } = await import('../src/renderer/editor/compare')
  const expense = (label: string, price: string) => buildDocx({
    bodyXml: table([[para(label) + table([[stable, table([[para('Q1 ' + price)]]) + para('USD')]]) + para('Approved')]]),
  })
  const original = await parseDocx(await expense('Draft', '20'))
  const bytes = await expense('Final', '25')
  const preview = await compareDocxBytes(original, { name: 'final.docx', data: bytes.slice().buffer as ArrayBuffer })
  expect(preview.ok && preview.entries.find(e => e.kind === 'changed')?.right).toContain('Q1 25')
  const tracked = await parseDocx((await compareDocuments(original, await parseDocx(bytes), { author: 'Lin' })).bytes)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
  try {
    expect(collectRevisions(editor.state.doc).map(r => r.author)).toEqual(['Lin', 'Lin', 'Lin', 'Lin'])
    for (const decision of ['accept', 'reject'] as const) {
      const result = await executeDocxOperation(editor, {
        operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' },
      }, services)
      expect(result).toMatchObject({ ok: true, output: { matched: 4, remaining: 0 } })
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
      const reopened = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
      const outer = reopened.blocks[0]!.table!.rows[0]![0]!
      expect(outer.paras).toEqual([decision === 'accept' ? 'Final' : 'Draft', 'Approved'])
      const detail = outer.nestedTables![0]!.rows[0]![1]!
      expect(detail.paras).toEqual(['USD'])
      expect(detail.nestedTables![0]!.rows[0]![0]!.paras).toEqual(['Q1 ' + (decision === 'accept' ? '25' : '20')])
      expect(reopened.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
      expect(reopened.internal.documentXml).toContain(stable)
      expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})

it('reviews inserted and removed nested rows separately while preserving an unchanged row and its properties', async () => {
  const version = (labels: string[]) => buildDocx({
    bodyXml: table([[para('Lines') + table(labels.map(label => [label === 'Stable' ? stable : para(label)]))
      .replaceAll('<w:tr>', '<w:tr><w:trPr><w:cantSplit/></w:trPr>') + para('End')]]),
  })
  const before = ['Old', 'Stable', 'Summary'], after = ['Stable', 'Summary', 'New']
  const original = await parseDocx(await version(before)), revised = await parseDocx(await version(after))
  const tracked = await parseDocx((await compareDocuments(original, revised, { author: 'Ada' })).bytes)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
    return parseDocx(await saveDocx(tracked, plan.saveBlocks))
  }
  try {
    expect(collectRevisions(editor.state.doc).map(r => [r.kind, r.author])).toEqual([['rowDel', 'Ada'], ['rowIns', 'Ada']])
    expect(editor.view.dom.querySelector('.doc-nested-table .row-rev-del')?.textContent).toBe('Old')
    for (const decision of ['accept', 'reject'] as const) {
      await executeDocxOperation(editor, {
        operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'current' },
      }, services)
      const partial = await save()
      expect(partial.blocks[0]!.table!.rows[0]![0]!.nestedTables![0]!.rowRevisions?.filter(Boolean)).toHaveLength(1)
      await executeDocxOperation(editor, {
        operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' },
      }, services)
      const reopened = await save()
      expect(reopened.blocks[0]!.table!.rows[0]![0]!.nestedTables![0]!.rows.map(row => row[0]!.paras[0]))
        .toEqual(decision === 'accept' ? after : before)
      expect(reopened.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
      expect(reopened.internal.documentXml).toContain(stable)
      expect(reopened.internal.documentXml.match(/<w:cantSplit\/>/g)).toHaveLength(3)
      while (collectRevisions(editor.state.doc).length < 2) expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})

it.each(['nested', 'outer'] as const)('restores native paragraphs and the reading order of a deeper table after paragraph changes in the %s cell', async (depth) => {
  const note = para('New payment terms')
  const inner = table([[para('Subtotals')]])
  const version = (after: boolean) => {
    const cells = table([[stable + (after ? note : '') + inner + (after ? '' : para('Old terms')) + para('Signed')]])
    return depth === 'outer' ? cells : table([[para('Report') + cells + para('End')]])
  }
  const [before, after] = await Promise.all([false, true].map(async v => parseDocx(await buildDocx({ bodyXml: version(v) }))))
  const tracked = await parseDocx((await compareDocuments(before!, after!, { author: 'Lin' })).bytes)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
  try {
    expect(collectRevisions(editor.state.doc).length).toBeGreaterThan(0)
    for (const decision of ['accept', 'reject'] as const) {
      await executeDocxOperation(editor, { operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' } }, services)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
      const out = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
      const outer = out.blocks[0]!.table!.rows[0]![0]!
      const cell = depth === 'outer' ? outer : outer.nestedTables![0]!.rows[0]![0]!
      expect(cell.paras).toEqual(decision === 'accept' ? ['Stable', 'New payment terms', 'Signed'] : ['Stable', 'Old terms', 'Signed'])
      expect(cell.nestedTableAnchors).toEqual([decision === 'accept' ? 2 : 1])
      expect(out.internal.documentXml).toContain(stable)
      expect(out.internal.documentXml).not.toMatch(/<w:(?:del|ins)\b/)
      expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})

it.each(['outer', 'nested'] as const)('preserves the other reviewer’s complete paragraph after reviewing an empty paragraph and resizing the %s table', async depth => {
  const removed = '<w:p><w:pPr><w:rPr><w:del w:id="51" w:author="Mei"/></w:rPr></w:pPr></w:p>'
  const added = '<w:p><w:pPr><w:rPr><w:ins w:id="52" w:author="Lin"/></w:rPr></w:pPr>' +
    '<w:ins w:id="53" w:author="Lin"><w:r><w:t>Approved</w:t></w:r></w:ins></w:p>'
  const content = table([[removed + stable + added]])
  const doc = await parseDocx(await buildDocx({ bodyXml: depth === 'nested' ? table([[para('Report') + content + para('End')]]) : content }))
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(doc.blocks) as never })
  try {
    expect(collectRevisions(editor.state.doc).map(r => [r.kind, r.author])).toEqual([['blockDel', 'Mei'], ['blockIns', 'Lin']])
    const review = await executeDocxOperation(editor, {
      operation: 'docx.revision.apply_decision', arguments: { decision: 'accept', scope: 'current' },
    }, services)
    expect(review).toMatchObject({ ok: true, output: { remaining: 1 } })
    expect(await executeDocxOperation(editor, {
      operation: 'docx.table.set_row_height', arguments: { tableBlockIndex: 0, rowIndex: 0, count: 1, heightTwips: 400 },
    }, services)).toMatchObject({ ok: true })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, doc.blocks)
    const saved = await parseDocx(await saveDocx(doc, plan.saveBlocks))
    const outer = saved.blocks[0]!.table!
    expect(outer.rowHeightsTwips).toEqual([400])
    const cell = depth === 'outer' ? outer.rows[0]![0]! : outer.rows[0]![0]!.nestedTables![0]!.rows[0]![0]!
    expect(cell.paras).toEqual(['Stable', 'Approved'])
    expect(cell.richParas![1]!.paraMarkIns).toMatchObject({ id: '52', author: 'Lin' })
    expect(cell.richParas![1]!.runs[0]!.ins).toMatchObject({ id: '53', author: 'Lin' })
    expect(saved.internal.documentXml).not.toContain('Mei')
  } finally { editor.destroy() }
})

it('preserves an unchanged nested hyperlink and refuses a same-ID destination change that cannot be reviewed', async () => {
  const link = '<w:p><w:hyperlink r:id="rId42"><w:r><w:t>Terms</w:t></w:r></w:hyperlink></w:p>'
  const doc = async (url: string, text: string) => parseDocx(await buildDocx({
    bodyXml: table([[para('Order') + table([[link, para(text)]]) + para('End')]]),
    extraRels: '<Relationship Id="rId42" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + url + '" TargetMode="External"/>',
  }))
  const original = await doc('https://example.com/terms1', 'Draft')
  const compatible = await compareDocuments(original, await doc('https://example.com/terms1', 'Final'))
  expect((await parseDocx(compatible.bytes)).internal.documentXml).toContain(link)
  await expect(compareDocuments(original, await doc('https://example.com/terms2', 'Draft'))).rejects.toThrow(/unsupported/i)
})

it('keeps another author’s insertion pending after accepting only the paragraph end in a table cell', async () => {
  const insertion = '<w:ins w:id="62" w:author="Lin"><w:r><w:t>2027</w:t></w:r></w:ins>'
  const paragraph = '<w:p><w:pPr><w:rPr><w:ins w:id="61" w:author="Mei"/></w:rPr></w:pPr>' +
    '<w:r><w:t>Plan </w:t></w:r>' + insertion + '</w:p>'
  const input = await parseDocx(await buildDocx({ bodyXml: table([[paragraph + stable]]) }))
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(input.blocks) as never })
  try {
    expect(collectRevisions(editor.state.doc).map(r => r.author)).toEqual(['Mei', 'Lin'])
    const applied = await executeDocxOperation(editor, {
      operation: 'docx.revision.apply_decision', arguments: { decision: 'accept', scope: 'current' },
    }, services)
    expect(applied).toMatchObject({ ok: true, output: { matched: 1, remaining: 1 } })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, input.blocks)
    const saved = await parseDocx(await saveDocx(input, plan.saveBlocks))
    expect(saved.internal.documentXml).toContain(insertion)
    expect(saved.internal.documentXml).not.toContain('Mei')
  } finally { editor.destroy() }
})

it.each([
  table([[para('Unrelated'), para('B')]]),
  table([[para('A')]]).replace('<w:tblGrid>', '<w:tblGrid><w:gridCol w:w="100"/>'),
  table([[para('B')]]).replace('<w:tcPr>', '<w:tcPr><w:gridSpan w:val="2"/>'),
])('rejects unsupported table shape changes', async (xml) => {
  const left = await parseDocx(await buildDocx({ bodyXml: table([[para('A')]]) }))
  const right = await parseDocx(await buildDocx({ bodyXml: xml }))
  await expect(compareDocuments(left, right)).rejects.toThrow(/unsupported/i)
})

it('reports a changed table in the comparison panel when the changed cell is past the 120-character preview', async () => {
  const { compareDocxBytes } = await import('../src/renderer/editor/compare')
  const draft = async (value: string) =>
    buildDocx({ bodyXml: table([[para('Unchanged caption '.repeat(12)), para(value)]]) })
  const source = await parseDocx(await draft('Original'))
  const revised = await draft('Revised')
  expect(
    await compareDocxBytes(source.blocks, {
      name: 'Revised.docx',
      data: revised.slice().buffer as ArrayBuffer,
    }),
  ).toMatchObject({ ok: true, identical: false, changed: 1 })
})

it('compares an inserted table row as one native revision on the row, retaining its row properties', async () => {
  const source = (values: string[]) =>
    buildDocx({
      bodyXml: table(values.map((value) => [para(value), para(value + ' cost')])).replaceAll(
        '<w:tr>',
        '<w:tr><w:trPr><w:cantSplit/></w:trPr>',
      ),
    })
  const output = await compareDocuments(
    await parseDocx(await source(['Apples', 'Pears'])),
    await parseDocx(await source(['Apples', 'Grapes', 'Pears'])),
    { author: 'Row reviewer' },
  )
  expect(await packageXmlProblems(output.bytes)).toEqual([])
  const reopened = await parseDocx(output.bytes)
  const model = reopened.blocks[0]!.table!
  expect(model.rows.map((row) => row[0]!.paras[0])).toEqual(['Apples', 'Grapes', 'Pears'])
  expect(model.rowRevisions?.map((r) => r?.kind ?? null)).toEqual([null, 'ins', null])
  expect(model.rawTrPrs?.[1]).toMatch(/<w:cantSplit\/><w:ins\b[^>]*w:author="Row reviewer"/)
  expect(output.summary).toMatchObject({ insertions: 1, deletions: 0, insertedParagraphs: 2 })
})

it.each(['accept', 'reject'] as const)(
  'resolves mixed row and cell revisions with one %s command and round-trips Undo/Redo',
  async (decision) => {
    const before = ['Header', 'Obsolete', 'Anchor', 'Pay old amount', 'Total', 'End']
    const after = ['Header', 'Anchor', 'Pay new amount', 'Total', 'Added', 'End']
    const fixture = (labels: string[]) =>
      buildDocx({
        bodyXml: table(labels.map((value) => [para(value), para('10')])).replace(
          '<w:tr>',
          '<w:tr><w:trPr/>',
        ),
      })
    const original = await fixture(before)
    const revised = await fixture(after)
    const originalBytes = original.slice()
    const revisedBytes = revised.slice()
    const output = await compareDocuments(await parseDocx(original), await parseDocx(revised), {
      author: 'Review',
      date: '2026-12-03T01:02:03Z',
    })
    const parsed = await parseDocx(output.bytes)
    const rows = (file: typeof parsed) =>
      file.blocks[0]!.table!.rows.map((row) => row[0]!.paras.join(''))
    const baseline = rows(parsed)
    expect(baseline).toHaveLength(7)
    expect(parsed.internal.documentXml).toMatch(
      /<w:trPr><w:del\b[^>]*w:author="Review"[^>]*\/><\/w:trPr>/,
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const save = async () => {
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const bytes = await saveDocx(parsed, plan.saveBlocks)
      expect(await packageXmlProblems(bytes)).toEqual([])
      return parseDocx(bytes)
    }
    try {
      const changes = collectRevisions(editor.state.doc)
      expect(changes.map((r) => r.kind).sort()).toEqual(['del', 'ins', 'rowDel', 'rowIns'])
      expect(changes.every((r) => r.author === 'Review' && r.date === '2026-12-03T01:02:03Z')).toBe(
        true,
      )
      const result = await executeDocxOperation(
        editor,
        {
          operation: 'docx.revision.apply_decision',
          arguments: { decision, scope: 'all' },
        },
        services,
      )
      expect(result).toMatchObject({ ok: true, output: { remaining: 0 } })
      const resolved = await save()
      expect(rows(resolved)).toEqual(decision === 'accept' ? after : before)
      expect(resolved.internal.documentXml).not.toMatch(/<w:(ins|del)\b/)
      expect(editor.commands.undo()).toBe(true)
      const undone = await save()
      expect(rows(undone)).toEqual(baseline)
      expect(undone.blocks[0]!.table!.rowRevisions).toEqual(parsed.blocks[0]!.table!.rowRevisions)
      expect(editor.commands.redo()).toBe(true)
      expect(rows(await save())).toEqual(decision === 'accept' ? after : before)
      expect(original).toEqual(originalBytes)
      expect(revised).toEqual(revisedBytes)
    } finally {
      editor.destroy()
    }
  },
)

it('keeps a text edit on its existing row when another row is inserted immediately beside it', async () => {
  const open = async (rows: string[][]) =>
    parseDocx(await buildDocx({ bodyXml: table(rows.map((row) => row.map(para))) }))
  const original = await open([
    ['Item', 'Price'],
    ['Mountain coffee beans', 'old price'],
    ['Total', '50'],
  ])
  const revised = await open([
    ['Item', 'Price'],
    ['Mountain coffee beans', 'new price'],
    ['Tea', '8'],
    ['Total', '50'],
  ])
  const output = await compareDocuments(original, revised)
  const result = await parseDocx(output.bytes)
  expect(result.blocks[0]!.table!.rowRevisions?.map((r) => r?.kind ?? null)).toEqual([
    null,
    null,
    'ins',
    null,
  ])
  expect(output.summary).toMatchObject({
    changedParagraphs: 1,
    insertedParagraphs: 2,
    deletedParagraphs: 0,
  })
})

it('refuses to import unpaired range markers around paragraphs in a deleted row', async () => {
  const body = table([
    [para('Heading')],
    ['<w:bookmarkStart w:id="28" w:name="External"/>' + para('Removed')],
  ])
  const original = await parseDocx(await buildDocx({ bodyXml: body }))
  const revised = await parseDocx(await buildDocx({ bodyXml: table([[para('Heading')]]) }))
  await expect(compareDocuments(original, revised)).rejects.toThrow(/unsupported/i)
})

it('retains literal attribute-like text when importing a deleted row from another document', async () => {
  const literal = 'Attribute w:rsidR="00112233" appears here'
  const original = await parseDocx(await buildDocx({ bodyXml: table([[stable], [para(literal)]]) }))
  const revised = await parseDocx(await buildDocx({ bodyXml: table([[stable]]) }))
  const reopened = await parseDocx((await compareDocuments(original, revised)).bytes)
  expect(reopened.blocks[0]!.table!.rows[1]![0]!.paras).toEqual([literal])
})
