import { Editor } from '@tiptap/core'
import { compareDocuments, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { packageXmlProblems } from '../../../packages/docx-engine/tests/helpers/strict-xml'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { collectRevisions } from '../src/renderer/editor/revisions'
import { executeDocxOperation } from '../src/renderer/operations/registry'

const sizes: Record<string, number> = { Name: 1741, Count: 1201, Price: 2261, Shipping: 1673 }
const table = (columns: string[], rowLabels = ['', ' 2']) =>
  buildDocx({
    bodyXml:
      '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="' +
      columns.reduce((n, c) => n + sizes[c]!, 0) +
      '"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' +
      columns.map((c) => `<w:gridCol w:w="${sizes[c]}"/>`).join('') +
      '</w:tblGrid>' +
      rowLabels
        .map(
          (suffix) =>
            '<w:tr>' +
            columns
              .map(
                (c) =>
                  `<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${sizes[c]}"/></w:tcPr><w:p><w:r><w:t>${c}${suffix}</w:t></w:r></w:p></w:tc>`,
              )
              .join('') +
            '</w:tr>',
        )
        .join('') +
      '</w:tbl>',
  })
const narrow = ['Name', 'Price']
const wide = ['Name', 'Count', 'Price', 'Shipping']

it('reopens native inserted cells in every affected row of a simple table with nonadjacent new columns', async () => {
  const result = await compareDocuments(
    await parseDocx(await table(narrow)),
    await parseDocx(await table(wide)),
    { author: 'Reviewer' },
  )
  expect(await packageXmlProblems(result.bytes)).toEqual([])
  const reopened = await parseDocx(result.bytes)
  const model = reopened.blocks[0]!.table!
  expect(model.rows.map((row) => row.map((c) => c.cellRevision?.kind ?? null))).toEqual([
    [null, 'ins', null, 'ins'],
    [null, 'ins', null, 'ins'],
  ])
  expect(reopened.internal.documentXml.match(/<w:cellIns\b/g)).toHaveLength(4)
  expect(model.colWidthsTwips).toEqual(wide.map((c) => sizes[c]))
  expect(reopened.internal.documentXml.match(/<w:pPr><w:rPr><w:ins\b/g)).toHaveLength(4)
  expect(reopened.internal.documentXml).toMatch(/<w:ins\b[^>]*><w:r><w:t>Count<\/w:t>/)
})

it.each([
  ['insert', 'accept'],
  ['insert', 'reject'],
  ['delete', 'accept'],
  ['delete', 'reject'],
] as const)(
  'restores native grid widths and row content for %s / %s, Undo and Redo',
  async (kind, decision) => {
    const before = kind === 'insert' ? narrow : wide
    const after = kind === 'insert' ? wide : narrow
    const original = await table(before),
      revised = await table(after)
    const a = original.slice(),
      b = revised.slice()
    const redline = await parseDocx(
      (
        await compareDocuments(await parseDocx(original), await parseDocx(revised), {
          author: 'Columns',
        })
      ).bytes,
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(redline.blocks) as never,
    })
    const review = () => collectRevisions(editor.state.doc)
    const save = async () => {
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, redline.blocks)
      const bytes = await saveDocx(redline, plan.saveBlocks)
      expect(await packageXmlProblems(bytes)).toEqual([])
      return parseDocx(bytes)
    }
    try {
      expect(review()).toHaveLength(2)
      const result = await executeDocxOperation(
        editor,
        { operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' } },
        { loadStaged: () => {}, save: async () => ({ fileName: 'review.docx' }) },
      )
      expect(result).toMatchObject({ ok: true, output: { remaining: 0 } })
      const expected = decision === 'accept' ? after : before
      const check = async () => {
        const doc = await save()
        const model = doc.blocks[0]!.table!
        expect(model.rows.map((row) => row.map((c) => c.paras[0]))).toEqual([
          expected,
          expected.map((x) => x + ' 2'),
        ])
        expect(model.colWidthsTwips).toEqual(expected.map((c) => sizes[c]))
        const xml = doc.internal.documentXml
        expect([...xml.matchAll(/<w:gridCol w:w="(\d+)"\s*\/>/g)].map((m) => Number(m[1]))).toEqual(
          expected.map((c) => sizes[c]),
        )
        const tblW = xml.match(/<w:tblW\b[^>]*>/)![0]
        expect(Number(tblW.match(/\bw:w="(\d+)"/)![1])).toBe(
          expected.reduce((total, c) => total + sizes[c]!, 0),
        )
        expect(xml).not.toMatch(/<w:(?:cellIns|cellDel|ins|del)\b/)
      }
      await check()
      expect(editor.commands.undo()).toBe(true)
      const undone = await save()
      expect(undone.blocks[0]!.table!.rows[1]!.filter((c) => c.cellRevision)).toHaveLength(2)
      expect(editor.commands.redo()).toBe(true)
      await check()
      expect(original).toEqual(a)
      expect(revised).toEqual(b)
    } finally {
      editor.destroy()
    }
  },
)

it('rejects only the selected column when the caret is in its last row', async () => {
  const compared = await compareDocuments(
    await parseDocx(await table(narrow)),
    await parseDocx(await table(wide)),
  )
  const parsed = await parseDocx(compared.bytes)
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  try {
    let caret = 0
    editor.state.doc.descendants((node, pos) => {
      if (node.isText && node.text === 'Shipping 2') caret = pos
    })
    editor.commands.setTextSelection(caret)
    const answer = await executeDocxOperation(
      editor,
      {
        operation: 'docx.revision.apply_decision',
        arguments: { decision: 'reject', scope: 'current' },
      },
      { loadStaged: () => {}, save: async () => ({ fileName: 'review.docx' }) },
    )
    expect(answer).toMatchObject({ ok: true, output: { remaining: 1 } })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(saved.blocks[0]!.table!.rows[0]!.map((c) => c.paras[0])).toEqual([
      'Name',
      'Count',
      'Price',
    ])
    expect(saved.blocks[0]!.table!.rows[1]![1]!.cellRevision?.kind).toBe('ins')
  } finally {
    editor.destroy()
  }
})

it('reviews changed wording in a retained column independently of added or deleted columns', async () => {
  const small = await parseDocx(await table(narrow))
  const larger = await parseDocx(await table(wide))
  const wideEdited = await parseDocx(await buildDocx({ bodyXml: larger.blocks[0]!.originalXml!.replace('Price 2</w:t>', 'Price 9</w:t>') }))
  for (const [from, to] of [[small, wideEdited], [wideEdited, small]] as const) {
    const tracked = await parseDocx((await compareDocuments(from, to)).bytes)
    const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
    try {
      expect(collectRevisions(editor.state.doc).filter(r => r.column)).toHaveLength(2)
      expect(collectRevisions(editor.state.doc).filter(r => !r.column).map(r => r.kind).sort()).toEqual(['del', 'ins'])
      for (const decision of ['accept', 'reject'] as const) {
        const applied = await executeDocxOperation(editor, {
          operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' },
        }, { loadStaged: () => {}, save: async () => ({ fileName: 'prices.docx' }) })
        expect(applied).toMatchObject({ ok: true, output: { remaining: 0 } })
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
        const reopened = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
        const expected = (decision === 'accept' ? to : from).blocks[0]!.table!
        expect(reopened.blocks[0]!.table!.rows.map(row => row.map(cell => cell.paras))).toEqual(expected.rows.map(row => row.map(cell => cell.paras)))
        expect(reopened.blocks[0]!.table!.colWidthsTwips).toEqual(expected.colWidthsTwips)
        expect(editor.commands.undo()).toBe(true)
      }
    } finally { editor.destroy() }
  }
})

it('reviews a column together with added and removed rows and restores each original grid', async () => {
  const small = await parseDocx(await table(narrow, ['', ' 1', ' 2']))
  const large = await parseDocx(await table(['Name', 'Count', 'Price'], ['', ' 2', ' 3', ' 4']))
  for (const [from, to] of [[small, large], [large, small]] as const) {
    const bytes = (await compareDocuments(from, to)).bytes
    expect(await packageXmlProblems(bytes)).toEqual([])
    const tracked = await parseDocx(bytes)
    const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(tracked.blocks) as never })
    try {
      const changes = collectRevisions(editor.state.doc)
      expect(changes.filter(r => r.column)).toHaveLength(1)
      expect(changes.filter(r => r.kind === 'rowIns' || r.kind === 'rowDel')).toHaveLength(3)
      for (const decision of ['accept', 'reject'] as const) {
        const result = await executeDocxOperation(editor, {
          operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' },
        }, { loadStaged: () => {}, save: async () => ({ fileName: 'lines.docx' }) })
        expect(result).toMatchObject({ ok: true, output: { remaining: 0 } })
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, tracked.blocks)
        const saved = await parseDocx(await saveDocx(tracked, plan.saveBlocks))
        const expected = (decision === 'accept' ? to : from).blocks[0]!.table!
        const readCells = (model: typeof expected) => model.rows.map(row => row.map(c => c.paras))
        expect(readCells(saved.blocks[0]!.table!)).toEqual(readCells(expected))
        expect(saved.blocks[0]!.table!.colWidthsTwips).toEqual(expected.colWidthsTwips)
        expect(saved.internal.documentXml).not.toMatch(/<w:(?:cellIns|cellDel|ins|del)\b/)
        expect(editor.commands.undo()).toBe(true)
      }
    } finally { editor.destroy() }
  }
})

it('refuses an invalid merge or an inconsistent grid width', async () => {
  const original = await parseDocx(await table(narrow))
  const revised = await parseDocx(await table(wide))
  const xml = revised.blocks[0]!.originalXml!
  for (const bodyXml of [
    xml.replace('<w:tcPr>', '<w:tcPr><w:gridSpan w:val="2"/>'),
    xml.replace('<w:gridCol w:w="1741"/>', '<w:gridCol w:w="1745"/>'),
  ]) {
    await expect(
      compareDocuments(original, await parseDocx(await buildDocx({ bodyXml }))),
    ).rejects.toThrow(/unsupported/i)
  }
})
