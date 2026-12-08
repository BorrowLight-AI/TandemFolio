import JSZip from 'jszip'
import { expect, it } from 'vitest'
import {
  compareDocuments,
  headerFooterRevisions,
  PAGE_MARK,
  parseDocx,
  readSections,
  saveDocx,
} from '../src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML, spanningQuoteTable, TINY_PNG_BASE64 } from './helpers/build-docx'

const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

async function headerDocument(body: string) {
  const zip = await JSZip.loadAsync(await version(true))
  zip.file('word/stories/header21.xml', `<w:hdr xmlns:w="${word}">${body}</w:hdr>`)
  return parseDocx(await zip.generateAsync({ type: 'uint8array' }))
}

async function decideHeader(bytes: Uint8Array, decision: 'accept' | 'reject') {
  const doc = await parseDocx(bytes)
  const records = headerFooterRevisions(readSections(doc), doc.hfParts)
  const blocks = doc.blocks.flatMap(block => !block.hidden && block.docxIndex !== null
    ? [{ kind: 'original' as const, docxIndex: block.docxIndex }] : [])
  return saveDocx(doc, blocks, {
    headerFooterReview: records.map((record) => ({ ...record, decision })),
  })
}

it('restores exact header table layouts when the new column crosses an existing merge', async () => {
  const tail = '<w:p><w:r><w:t>Outside</w:t></w:r></w:p>'
  const a = await headerDocument(spanningQuoteTable(false) + tail), b = await headerDocument(spanningQuoteTable(true) + tail)
  const { bytes } = await compareDocuments(a, b, { author: 'Lin' })
  for (const decision of ['reject', 'accept'] as const) {
    const saved = await parseDocx(await decideHeader(bytes, decision))
    const part = Object.values(saved.hfParts!).find(p => p.source!.xml.includes('Outside'))!
    expect(part.source!.xml).toContain(spanningQuoteTable(decision === 'accept') + tail)
    expect(part.source!.xml.match(/<w:tbl>/g)).toHaveLength(1)
    expect(part.source!.xml).not.toMatch(/<w:(?:ins|del)\b/)
  }
})

it('reviews a newly explicit section header as one change and restores the absent reference on rejection', async () => {
  const p = '<w:p><w:r><w:t>Report</w:t></w:r></w:p>'
  const original = await buildDocx({ bodyXml: p })
  const revised = await buildDocx({
    bodyXml: p,
    sectPrExtra: '<w:headerReference w:type="default" r:id="letterhead"/>',
    extraRels: '<Relationship Id="letterhead" Type="' + officeRels + '/header" Target="letterhead.xml"/>',
    extraParts: [{
      path: 'word/letterhead.xml',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="' + word + '"><w:p><w:r><w:t>Team</w:t></w:r></w:p><w:p><w:r><w:t>Internal</w:t></w:r></w:p></w:hdr>',
    }],
  })
  const { bytes } = await compareDocuments(await parseDocx(original), await parseDocx(revised), { author: 'Lin' })
  const marked = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(marked), marked.hfParts)).toMatchObject([
    { kind: 'ins', author: 'Lin', slots: ['0/header/default'] },
  ])
  expect(marked.hfParts!.letterhead!.source!.xml).toMatch(/<w:ins\b/)
  for (const decision of ['accept', 'reject'] as const) {
    const result = await parseDocx(await decideHeader(bytes, decision))
    expect(readSections(result)[0]!.headerRefs.default).toBe(decision === 'accept' ? 'letterhead' : undefined)
    expect(headerFooterRevisions(readSections(result), result.hfParts)).toEqual([])
    expect(result.headerText ?? '').toBe(decision === 'accept' ? 'TeamInternal' : '')
    const zip = await JSZip.loadAsync(result.internal.originalBytes)
    expect(!!zip.file('word/letterhead.xml')).toBe(decision === 'accept')
  }
})

it('accepts relinking a second section footer to the first and rejects it back to an independent footer', async () => {
  const p = (s: string) => '<w:p><w:r><w:t>' + s + '</w:t></w:r></w:p>'
  const ref = (id: string) => '<w:footerReference w:type="default" r:id="' + id + '"/>'
  const fixture = (linked: boolean) => {
    const parts = linked ? ['common'] : ['common', 'local']
    return buildDocx({
      bodyXml: p('First') + '<w:p><w:pPr><w:sectPr>' + ref('common') + '</w:sectPr></w:pPr></w:p>' + p('Second'),
      sectPrExtra: linked ? '' : ref('local'),
      extraRels: parts.map(id => '<Relationship Id="' + id + '" Type="' + officeRels + '/footer" Target="' + id + '.xml"/>').join(''),
      extraParts: parts.map(id => ({ path: 'word/' + id + '.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
        xml: '<w:ftr xmlns:w="' + word + '">' + p(id === 'common' ? 'Team edition' : 'Local edition') + '</w:ftr>' })),
    })
  }
  const { bytes } = await compareDocuments(await parseDocx(await fixture(false)), await parseDocx(await fixture(true)))
  const marked = await parseDocx(bytes)
  const sections = readSections(marked)
  expect(headerFooterRevisions(sections, marked.hfParts)).toMatchObject([{ kind: 'del', slots: ['1/footer/default'] }])
  const pending = marked.hfParts![sections[1]!.footerRefs.default!]!
  expect(pending.source!.xml).toMatch(/<w:del\b/)
  expect(pending.source!.xml).toMatch(/<w:ins\b/)
  for (const decision of ['accept', 'reject'] as const) {
    const saved = await parseDocx(await decideHeader(bytes, decision))
    const [first, second] = readSections(saved)
    expect(saved.hfParts![first!.footerRefs.default!]!.text).toBe('Team edition')
    if (decision === 'accept') expect(second!.footerRefs.default).toBeUndefined()
    else expect(saved.hfParts![second!.footerRefs.default!]!.text).toBe('Local edition')
    expect(headerFooterRevisions(readSections(saved), saved.hfParts)).toEqual([])
  }
})

it.each([false, true])('isolates a new first-section link to a shared header, including a concurrent break-paragraph edit (%s)', async (editText) => {
  const ref = '<w:headerReference w:type="default" r:id="title"/>'
  const fixture = (added: boolean) => buildDocx({
    bodyXml: '<w:p><w:pPr><w:sectPr>' + (added ? ref : '') + '</w:sectPr></w:pPr><w:r><w:t>The first page of the ' +
      (added && editText ? 'report' : 'draft') + '</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Second</w:t></w:r></w:p>',
    sectPrExtra: ref,
    extraRels: '<Relationship Id="title" Type="' + officeRels + '/header" Target="stories/title.xml"/>',
    extraParts: [{ path: 'word/stories/title.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="' + word + '"><w:p><w:r><w:t>Shared</w:t></w:r></w:p></w:hdr>' }],
  })
  const { bytes } = await compareDocuments(await parseDocx(await fixture(false)), await parseDocx(await fixture(true)))
  const marked = await parseDocx(bytes)
  if (editText) {
    expect(marked.blocks[0]!.runs?.filter(r => r.del).map(r => r.text)).toEqual(['draft'])
    expect(marked.blocks[0]!.runs?.filter(r => r.ins).map(r => r.text)).toEqual(['report'])
  }
  expect(headerFooterRevisions(readSections(marked), marked.hfParts)).toMatchObject([{ slots: ['0/header/default'] }])
  expect(marked.hfParts!.title!.source!.xml).not.toMatch(/<w:ins\b/)
  for (const decision of ['accept', 'reject'] as const) {
    const parsed = await parseDocx(await decideHeader(bytes, decision))
    expect(readSections(parsed).map(s => s.headerRefs.default)).toEqual([decision === 'accept' ? 'title' : undefined, 'title'])
    expect(parsed.hfParts!.title!.text).toBe('Shared')
    expect(Object.keys(parsed.hfParts!)).toEqual(['title'])
  }
})

it('accepts or rejects whole header paragraphs including their line boundaries and formatting', async () => {
  const para = (text: string) =>
    `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
  const original = ['Old line', 'Report', 'End']
  const revised = ['Report', 'New line', 'End', 'Extra']
  const { bytes, summary } = await compareDocuments(
    await headerDocument(original.map(para).join('')),
    await headerDocument(revised.map(para).join('')),
    { author: 'Lin' },
  )
  expect(summary).toMatchObject({ insertedParagraphs: 2, deletedParagraphs: 1 })
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('word/stories/header21.xml')!.async('string')).toMatch(
    /<w:pPr>.*?<w:rPr><w:del\b/,
  )
  for (const decision of ['accept', 'reject'] as const) {
    const parsed = await parseDocx(await decideHeader(bytes, decision))
    expect(parsed.headerParas?.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(
      decision === 'accept' ? revised : original,
    )
    expect(parsed.headerParas?.every((p) => p.align === 'right')).toBe(true)
    expect(headerFooterRevisions(readSections(parsed), parsed.hfParts)).toHaveLength(0)
  }
})

it('reviews a page field change as a complete native field and leaves the adjacent label alone', async () => {
  const label = '<w:r><w:t xml:space="preserve">Report · </w:t></w:r>'
  const old = '<w:fldSimple w:instr=" PAGE " w:fldLock="1"><w:r><w:t>2</w:t></w:r></w:fldSimple>'
  const field =
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>5</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const { bytes } = await compareDocuments(
    await headerDocument('<w:p>' + label + old + '</w:p>'),
    await headerDocument('<w:p>' + label + field + '</w:p>'),
  )
  const tracked = await JSZip.loadAsync(bytes)
  const path = 'word/stories/header21.xml'
  const xml = await tracked.file(path)!.async('string')
  expect(xml).toContain(label + '<w:del ')
  expect(xml).toContain('<w:delInstrText xml:space="preserve"> PAGE </w:delInstrText>')
  const reviewed = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(reviewed), reviewed.hfParts)).toHaveLength(2)
  for (const decision of ['accept', 'reject'] as const) {
    const result = await JSZip.loadAsync(await decideHeader(bytes, decision))
    const saved = await result.file(path)!.async('string')
    expect(saved).toContain(decision === 'accept' ? ' NUMPAGES ' : ' PAGE ')
    expect(saved).toContain(decision === 'accept' ? '>5</w:t>' : '>2</w:t>')
    if (decision === 'reject') expect(saved).toContain('w:fldLock="1"')
    expect(saved).not.toMatch(/<w:(?:ins|del|delInstrText)\b/)
    expect(saved.match(/w:fldCharType="begin"/g)).toHaveLength(1)
  }
})

it('reviews a nested conditional header field without splitting its inner page field or the adjacent label', async () => {
  const label = '<w:r><w:t xml:space="preserve">Report </w:t></w:r>'
  const value = (s: string) => '<w:r><w:t>' + s + '</w:t></w:r>'
  const marker = (type: string) => '<w:r><w:fldChar w:fldCharType="' + type + '"/></w:r>'
  const code = (s: string) => '<w:r><w:instrText xml:space="preserve">' + s + '</w:instrText></w:r>'
  const before = '<w:fldSimple w:instr=" IF 1 = 1 " w:fldLock="1"><w:fldSimple w:instr=" PAGE ">' +
    value('2') + '</w:fldSimple></w:fldSimple>'
  const after = marker('begin') + code(' IF ') + marker('begin') + code(' NUMPAGES ') +
    marker('separate') + value('5') + marker('end') + code(' &gt; 1 ') +
    marker('separate') + value('Many') + marker('end')
  const document = (field: string) => headerDocument('<w:p>' + label + field + '</w:p>')
  const { bytes } = await compareDocuments(await document(before), await document(after))
  const tracked = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(tracked), tracked.hfParts).map(r => r.kind)).toEqual(['del', 'ins'])
  for (const decision of ['accept', 'reject'] as const) {
    const saved = await decideHeader(bytes, decision)
    const reopened = await parseDocx(saved)
    expect(reopened.headerParas?.[0]?.runs.map(r => r.text).join('')).toBe(
      decision === 'accept' ? 'Report Many' : 'Report ' + PAGE_MARK,
    )
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('word/stories/header21.xml')!.async('string')
    expect(xml).toContain(label)
    expect(xml.match(/w:fldCharType="begin"/g)).toHaveLength(2)
    expect(xml.match(/w:fldCharType="end"/g)).toHaveLength(2)
    expect(xml).not.toMatch(/<w:(?:ins|del|delInstrText)\b/)
    if (decision === 'accept') expect(xml).toContain(after)
    else {
      expect(xml).toContain('w:fldLock="1"')
      expect(xml).toContain(' PAGE ')
      expect(xml).toContain(value('2'))
    }
  }
})

it('keeps a field that crosses paragraph breaks together when reviewing and saving either version', async () => {
  const text = (s: string) => '<w:r><w:t>' + s + '</w:t></w:r>'
  const p = (runs: string) => '<w:p>' + runs + '</w:p>'
  const field = (type: string) => '<w:r><w:fldChar w:fldCharType="' + type + '"/></w:r>'
  const first = (depth: number) => p(text('Contents') + field('begin') +
    '<w:r><w:instrText> TOC \\o "1-' + depth + '" </w:instrText></w:r>' + field('separate') + text('First'))
  const last = p(text('Last') + field('end') + text('End of contents'))
  const lines = (extra: boolean) => first(extra ? 3 : 2) + (extra ? p(text('Second')) : '') + last
  const neighbor = p(text('Outside the field'))
  const doc = (extra: boolean) => headerDocument(lines(extra) + neighbor)
  const { bytes } = await compareDocuments(await doc(false), await doc(true))
  const tracked = await parseDocx(bytes)
  const changes = headerFooterRevisions(readSections(tracked), tracked.hfParts)
  expect(changes.map(c => c.kind)).toEqual(['del', 'ins'])
  for (const decision of ['accept', 'reject'] as const) {
    const zip = await JSZip.loadAsync(await decideHeader(bytes, decision))
    const saved = await zip.file('word/stories/header21.xml')!.async('string')
    const reopened = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
    expect(headerFooterRevisions(readSections(reopened), reopened.hfParts)).toEqual([])
    expect(saved.match(/w:fldCharType="begin"/g)).toHaveLength(1)
    expect(saved.match(/w:fldCharType="end"/g)).toHaveLength(1)
    expect(saved).toContain(decision === 'accept' ? '"1-3"' : '"1-2"')
    expect(saved.match(/<w:p[ >]/g)).toHaveLength(decision === 'accept' ? 4 : 3)
    expect(saved.includes('Second')).toBe(decision === 'accept')
    expect(saved).toContain(neighbor)
  }
})

it('still reviews a Word-authored change inside the cached result of a field spanning two paragraphs', async () => {
  const first = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>'
  const addition = '<w:ins w:id="73" w:author="Reviewer"><w:r><w:t>Chapter</w:t></w:r></w:ins>'
  const last = '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
  const doc = await headerDocument(first + '<w:p>' + addition + last)
  const records = headerFooterRevisions(readSections(doc), doc.hfParts)
  expect(records.map(r => [r.id, r.author])).toEqual([['73', 'Reviewer']])
  const saved = await JSZip.loadAsync(await decideHeader(doc.internal.originalBytes, 'reject'))
  const xml = await saved.file('word/stories/header21.xml')!.async('string')
  expect(xml).toContain(first + '<w:p>' + last)
})

it('restores a deleted styled header line when both documents carry the same style definition', async () => {
  const kept = '<w:p><w:r><w:t>Report</w:t></w:r></w:p>'
  const removed =
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Edition</w:t></w:r></w:p>'
  const original = await headerDocument(removed + kept)
  const revised = await headerDocument(kept)
  const redline = await compareDocuments(original, revised)
  const rejected = await JSZip.loadAsync(await decideHeader(redline.bytes, 'reject'))
  const header = await rejected.file('word/stories/header21.xml')!.async('string')
  expect(header).toMatch(/<w:pStyle w:val="Heading1"\/>[\s\S]*?<w:t>Edition<\/w:t>/)
  const different = await JSZip.loadAsync(revised.internal.originalBytes)
  const styles = await different.file('word/styles.xml')!.async('string')
  different.file(
    'word/styles.xml',
    styles.replace('w:name w:val="heading 1"', 'w:name w:val="Alternate"'),
  )
  const changedStyle = await parseDocx(await different.generateAsync({ type: 'uint8array' }))
  await expect(compareDocuments(original, changedStyle)).rejects.toThrow(
    /Unsupported DOCX comparison/,
  )
})

it('declines a changed field whose cached drawing depends on a separate chart part', async () => {
  const old =
    '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="' +
    officeRels +
    '" r:id="chart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:fldSimple></w:p>'
  const next = '<w:p><w:r><w:t>Footer</w:t></w:r></w:p>'
  const original = await headerDocument(old)
  const revised = await headerDocument(next)
  await expect(compareDocuments(original, revised)).rejects.toThrow(/Unsupported DOCX comparison/)
})

it('preserves both header logos when equal drawing markup and relationship IDs resolve to different images', async () => {
  const revisedLogo =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+nmWQAAAAASUVORK5CYII='
  async function logo(bytes: string, target: string) {
    const zip = await JSZip.loadAsync(await version(true))
    const ns = `xmlns:w="${word}" xmlns:r="${officeRels}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`
    zip.file('word/stories/header21.xml', `<w:hdr ${ns}>${IMAGE_PARAGRAPH_XML}</w:hdr>`)
    zip.file(
      'word/stories/_rels/header21.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId10" Type="${officeRels}/image" Target="../media/${target}"/></Relationships>`,
    )
    zip.file('word/media/' + target, bytes, { base64: true })
    zip.file(
      '[Content_Types].xml',
      (await zip.file('[Content_Types].xml')!.async('string')).replace(
        '</Types>',
        '<Default Extension="png" ContentType="image/png"/></Types>',
      ),
    )
    return parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  }
  const previous = await logo(TINY_PNG_BASE64, 'old.png')
  const revised = await logo(revisedLogo, 'new.png')
  const { bytes, summary } = await compareDocuments(previous, revised)
  expect(summary).toMatchObject({ changedParagraphs: 1, insertions: 1, deletions: 1 })
  const marked = await parseDocx(bytes)
  expect(marked.headerImages?.map((i) => i.dataUrl)).toEqual(
    [TINY_PNG_BASE64, revisedLogo].map((s) => 'data:image/png;base64,' + s),
  )
  expect(headerFooterRevisions(readSections(marked), marked.hfParts)).toHaveLength(2)
  for (const decision of ['reject', 'accept'] as const) {
    const saved = await decideHeader(bytes, decision)
    const reviewed = await parseDocx(saved)
    expect(reviewed.headerImages?.map((i) => i.dataUrl)).toEqual([
      'data:image/png;base64,' + (decision === 'accept' ? revisedLogo : TINY_PNG_BASE64),
    ])
    const zip = await JSZip.loadAsync(saved)
    expect(zip.file(/^word\/media\/.+\.png$/)).toHaveLength(1)
  }
})

function version(revised: boolean) {
  const id = revised ? '21' : '9'
  const stories = [
    { kind: 'header', root: 'hdr', variant: 'default', text: revised ? 'Plan 2027' : 'Plan 2026' },
    {
      kind: 'footer',
      root: 'ftr',
      variant: 'first',
      text: revised ? 'Published copy' : 'Review copy',
    },
  ]
  return buildDocx({
    bodyXml: '<w:p><w:r><w:t>Report</w:t></w:r></w:p>',
    sectPrExtra:
      stories
        .map((s) => `<w:${s.kind}Reference w:type="${s.variant}" r:id="${s.kind}${id}"/>`)
        .join('') + '<w:titlePg/>',
    extraRels: stories
      .map(
        (s) =>
          `<Relationship Id="${s.kind}${id}" Type="${officeRels}/${s.kind}" Target="stories/${s.kind}${id}.xml"/>`,
      )
      .join(''),
    extraParts: stories.map((s) => ({
      path: `word/stories/${s.kind}${id}.xml`,
      contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${s.kind}+xml`,
      xml: `<w:${s.root} xmlns:w="${word}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${s.text}</w:t></w:r></w:p></w:${s.root}>`,
    })),
  })
}

it('compares matching header and footer variants by section and emits tracked edits in the revised parts', async () => {
  const [before, after] = await Promise.all([version(false), version(true)])
  const original = before.slice(),
    revised = after.slice()
  const { bytes, summary } = await compareDocuments(
    await parseDocx(before),
    await parseDocx(after),
    { author: 'Lin' },
  )
  expect(summary.changedParagraphs).toBe(2)
  const reopened = await parseDocx(bytes)
  const header = reopened.headerParas![0]!
  expect(
    header.runs
      .filter((r) => r.del)
      .map((r) => r.text)
      .join(''),
  ).toBe('2026')
  expect(
    header.runs
      .filter((r) => r.ins)
      .map((r) => r.text)
      .join(''),
  ).toBe('2027')
  expect(header.runs.every((r) => r.bold)).toBe(true)
  const footer = reopened.footerFirst!.paras[0]!
  expect(footer.runs.find((r) => r.del)?.del?.author).toBe('Lin')
  expect(footer.runs.find((r) => r.ins)?.text).toBe('Published')
  const zip = await JSZip.loadAsync(bytes)
  const footerXml = await zip.file('word/stories/footer21.xml')!.async('string')
  expect(footerXml).toContain('w:val="right"')
  expect(footerXml).toMatch(/<w:delText\b[^>]*>Review</)
  expect(before).toEqual(original)
  expect(after).toEqual(revised)
})

it('reviews one shared header once when two variants use different relationships to the same part', async () => {
  async function shared(revised: boolean) {
    const zip = await JSZip.loadAsync(await version(revised))
    const id = revised ? '21' : '9'
    const main = 'word/document.xml'
    const rels = 'word/_rels/document.xml.rels'
    zip.file(
      main,
      (await zip.file(main)!.async('string')).replace(
        `<w:headerReference w:type="default" r:id="header${id}"/>`,
        `<w:headerReference r:id = 'header${id}' w:type = 'default'/><w:headerReference w:type='first' r:id='alias'/>`,
      ),
    )
    zip.file(
      rels,
      (await zip.file(rels)!.async('string')).replace(
        '</Relationships>',
        `<Relationship Id="alias" Type="${officeRels}/header" Target="stories/header${id}.xml"/></Relationships>`,
      ),
    )
    return parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  }
  const [before, after] = await Promise.all([shared(false), shared(true)])
  const redline = await compareDocuments(before, after)
  expect(redline.summary.changedParagraphs).toBe(2)
  const parsed = await parseDocx(redline.bytes)
  const revisions = headerFooterRevisions(readSections(parsed), parsed.hfParts).filter((r) =>
    r.part.endsWith('header21.xml'),
  )
  expect(revisions).toHaveLength(2)
  expect(revisions[0]!.slots).toEqual(['0/header/default', '0/header/first'])
  const saved = await saveDocx(
    parsed,
    parsed.blocks.flatMap((b) =>
      !b.hidden && b.docxIndex !== null
        ? [{ kind: 'original' as const, docxIndex: b.docxIndex }]
        : [],
    ),
    {
      headerFooterReview: revisions.map((r) => ({ ...r, decision: 'reject' })),
    },
  )
  const reopened = await parseDocx(saved)
  expect([reopened.headerText, reopened.headerFirst?.text]).toEqual(['Plan 2026', 'Plan 2026'])
})

it('edits the original header part when imported section references and relationships use single quotes', async () => {
  const zip = await JSZip.loadAsync(await version(false))
  for (const path of ['word/document.xml', 'word/_rels/document.xml.rels']) {
    const xml = await zip.file(path)!.async('string')
    zip.file(
      path,
      xml.replace(/<w:headerReference\b[^>]*>|<Relationship\b[^>]* Id="header9"[^>]*>/g, (tag) =>
        tag.replaceAll('"', "'"),
      ),
    )
  }
  const doc = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  const saved = await saveDocx(doc, [{ kind: 'original', docxIndex: 0 }], {
    header: { text: 'Plan 2028' },
  })
  const result = await JSZip.loadAsync(saved)
  expect(await result.file('word/stories/header9.xml')!.async('string')).toContain('Plan 2028')
  expect(
    (await result.file('word/document.xml')!.async('string')).match(/<w:headerReference\b/g),
  ).toHaveLength(1)
})

it('declines a changed header that would copy run markup bound only in the original part', async () => {
  const src = await JSZip.loadAsync(await version(false))
  const path = 'word/stories/header9.xml'
  src.file(
    path,
    (await src.file(path)!.async('string'))
      .replace('<w:hdr ', '<w:hdr xmlns:vendor="urn:example:annotation" ')
      .replace('<w:b/>', '<w:b/><vendor:accent/>'),
  )
  const before = await parseDocx(await src.generateAsync({ type: 'uint8array' }))
  await expect(compareDocuments(before, await parseDocx(await version(true)))).rejects.toThrow(
    /Unsupported DOCX comparison/,
  )
})

it('keeps an unchanged complex header when the two packages spell its envelope differently', async () => {
  const runs = '<w:r><w:t>Confidential</w:t></w:r>'
  const table = `<w:tbl><w:tr><w:tc><w:p>${runs}</w:p></w:tc></w:tr></w:tbl>`
  async function withTable(revised: boolean) {
    const zip = await JSZip.loadAsync(await version(revised))
    zip.file(
      `word/stories/header${revised ? 21 : 9}.xml`,
      `<w:hdr xmlns:w="${word}">${revised ? '\n' : ''}${table}</w:hdr>`,
    )
    return parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  }
  const [before, after] = await Promise.all([withTable(false), withTable(true)])
  const result = await compareDocuments(before, after)
  expect(result.summary.changedParagraphs).toBe(1)
  const zip = await JSZip.loadAsync(result.bytes)
  expect(await zip.file('word/stories/header21.xml')!.async('string')).toContain('\n' + table)
})

it('compares a heading below an unchanged header layout table without regenerating its cells', async () => {
  const table =
    '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Letterhead</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
  const story = (name: string) => headerDocument(table + `<w:p><w:r><w:t>${name}</w:t></w:r></w:p>`)
  const { bytes } = await compareDocuments(await story('Draft copy'), await story('Final copy'))
  for (const decision of ['reject', 'accept'] as const) {
    const saved = await decideHeader(bytes, decision)
    const zip = await JSZip.loadAsync(saved)
    expect(await zip.file('word/stories/header21.xml')!.async('string')).toContain(table)
    expect((await parseDocx(saved)).headerText).toContain(
      decision === 'accept' ? 'Final copy' : 'Draft copy',
    )
  }
})

it('reviews insertion or removal of a whole header table without leaving an empty grid behind', async () => {
  const heading = '<w:p><w:r><w:t>Ledger</w:t></w:r></w:p>'
  const row = (text: string) => '<w:tr><w:tc><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:tc></w:tr>'
  const grid = '<w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>'
  const table = '<w:tbl>' + grid + row('Net') + row('Total') + '</w:tbl>'
  const plain = await headerDocument(heading), withTable = await headerDocument(heading + table)
  for (const adding of [true, false]) {
    const { bytes } = await compareDocuments(adding ? plain : withTable, adding ? withTable : plain)
    const doc = await parseDocx(bytes)
    const records = headerFooterRevisions(readSections(doc), doc.hfParts)
    expect(records.map(record => record.kind)).toEqual(adding ? ['ins', 'ins'] : ['del', 'del'])
    for (const decision of ['accept', 'reject'] as const) {
      const result = await parseDocx(await decideHeader(bytes, decision))
      const xml = result.hfParts!.header21!.source!.xml
      expect(xml).toContain(heading)
      if (adding === (decision === 'accept')) {
        expect(xml).toContain(grid)
        expect(xml).toContain('Net')
        expect(xml).toContain('Total')
      } else expect(xml).not.toContain('<w:tbl')
    }
  }
})

it('reviews text inside a nested header table and keeps its grid, merged cells and neighboring paragraph', async () => {
  const p = (s: string) => '<w:p><w:r><w:t>' + s + '</w:t></w:r></w:p>'
  const grid = '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
  const merge = '<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'
  const nested = (s: string) => '<w:tbl><w:tr><w:tc>' + p(s) + '</w:tc></w:tr></w:tbl>'
  const version = (label: string) => headerDocument('<w:tbl>' + grid + '<w:tr><w:tc>' +
    merge + nested(label) + p('Department') + '</w:tc></w:tr></w:tbl>' + p('Outside'))
  const { bytes } = await compareDocuments(await version('Team draft'), await version('Team final'))
  const tracked = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(tracked), tracked.hfParts).map(r => r.kind)).toEqual(['del', 'ins'])
  for (const decision of ['accept', 'reject'] as const) {
    const reviewed = await decideHeader(bytes, decision)
    const xml = await (await JSZip.loadAsync(reviewed)).file('word/stories/header21.xml')!.async('string')
    expect(xml).toContain(grid)
    expect(xml).toContain(merge)
    expect(xml).toContain(p('Department'))
    expect(xml).toContain(p('Outside'))
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/)
    const parsed = await parseDocx(reviewed)
    expect(parsed.headerText).toContain(decision === 'accept' ? 'Team final' : 'Team draft')
  }
})

it('accepts or rejects entire rows in a header table while preserving the retained cell formatting', async () => {
  const row = (s: string) => '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>' +
    s + '</w:t></w:r></w:p></w:tc></w:tr>'
  const version = (values: string[]) => headerDocument('<w:tbl>' + values.map(row).join('') + '</w:tbl>')
  const before = ['Old row', 'Subtotal', 'Total'], after = ['Subtotal', 'Total', 'New row']
  const { bytes } = await compareDocuments(await version(before), await version(after))
  const tracked = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(tracked), tracked.hfParts).map(r => r.kind)).toEqual(['del', 'ins'])
  expect(Object.values(tracked.hfParts!).some(part => /<w:trPr><w:cantSplit\/><w:del\b/.test(part.source?.xml ?? ''))).toBe(true)
  for (const decision of ['accept', 'reject'] as const) {
    const saved = await decideHeader(bytes, decision)
    const xml = await (await JSZip.loadAsync(saved)).file('word/stories/header21.xml')!.async('string')
    expect(xml).toContain('<w:tbl>' + (decision === 'accept' ? after : before).map(row).join('') + '</w:tbl>')
  }
})

it('restores both horizontal and vertical header merges from separately reviewable native rows', async () => {
  const p = (value: string) => '<w:p><w:r><w:t>' + value + '</w:t></w:r></w:p>'
  const cell = (properties: string, value: string) => '<w:tc><w:tcPr>' + properties + '</w:tcPr>' + p(value) + '</w:tc>'
  const row = (...cells: string[]) => '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cells.join('') + '</w:tr>'
  const originalRows = [row(cell('<w:gridSpan w:val="2"/>', 'Expenses')),
    row(cell('', 'Travel'), cell('', '20')), row(cell('', 'Meals'), cell('', '5'))]
  const revisedRows = [row(cell('', 'Expenses'), cell('', 'EUR')),
    row(cell('<w:vMerge w:val="restart"/>', 'Team'), cell('', 'Travel 20')),
    row(cell('<w:vMerge/>', ''), cell('', 'Meals 5'))]
  const stable = row(cell('', 'Approved'), cell('', 'Finance'))
  const start = '<w:tbl><w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="1900"/></w:tblGrid>'
  const version = (rows: string[]) => headerDocument(start + rows.join('') + stable + '</w:tbl>')
  const { bytes } = await compareDocuments(await version(originalRows), await version(revisedRows), { author: 'Lin' })
  const marked = await parseDocx(bytes)
  expect(headerFooterRevisions(readSections(marked), marked.hfParts).length).toBeGreaterThan(0)
  const path = 'word/stories/header21.xml'
  const story = await (await JSZip.loadAsync(bytes)).file(path)!.async('string')
  const firstMerged = (story.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) ?? []).find(row => row.includes('w:vMerge w:val="restart"'))!
  const rowId = firstMerged.match(/<w:ins\b[^>]*w:id="(\d+)"/)![1]
  const pending = headerFooterRevisions(readSections(marked), marked.hfParts)
  const connected = pending.find(r => r.id === rowId)!
  const single = await saveDocx(marked, [{ kind: 'original', docxIndex: 0 }], {
    headerFooterReview: [{ ...connected, decision: 'reject' }],
  })
  const partial = await (await JSZip.loadAsync(single)).file(path)!.async('string')
  expect(partial).not.toMatch(/<w:vMerge\b/)
  expect(partial).toContain('<w:del ')
  for (const decision of ['accept', 'reject'] as const) {
    const resolved = await decideHeader(bytes, decision)
    const xml = await (await JSZip.loadAsync(resolved)).file('word/stories/header21.xml')!.async('string')
    expect(xml).toContain(start + (decision === 'accept' ? revisedRows : originalRows).join('') + stable + '</w:tbl>')
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/)
  }
})

it('reviews a whole header column separately from a price change and restores its exact grid and table width', async () => {
  const outside = '<w:p w:rsidR="00112233"><w:r><w:t>Outside</w:t></w:r></w:p>'
  const version = async (wide: boolean, price: string) => {
    const widths = wide ? [2400, 815, 1800] : [2400, 1800]
    const rows = wide ? [['Item', 'Tax', 'Price'], ['Widget', '3', price]] : [['Item', 'Price'], ['Widget', price]]
    return headerDocument('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="' + widths.reduce((a,b) => a+b, 0) +
      '"/></w:tblPr><w:tblGrid>' + widths.map(w => '<w:gridCol w:w="' + w + '"/>').join('') +
      '</w:tblGrid>' + rows.map(row => '<w:tr>' + row.map((label, c) => '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="' +
        widths[c] + '"/></w:tcPr><w:p><w:r><w:t>' + label + '</w:t></w:r></w:p></w:tc>').join('') + '</w:tr>').join('') +
      '</w:tbl>' + outside)
  }
  for (const insertion of [true, false]) {
    const left = await version(!insertion, '20'), right = await version(insertion, '25')
    const { bytes } = await compareDocuments(left, right, { author: 'Ada' })
    const marked = await parseDocx(bytes)
    const records = headerFooterRevisions(readSections(marked), marked.hfParts)
    expect(records.map(r => r.author)).toEqual(['Ada', 'Ada', 'Ada'])
    const part = 'word/stories/header21.xml'
    const tagged = await (await JSZip.loadAsync(bytes)).file(part)!.async('string')
    expect(tagged.match(insertion ? /<w:cellIns\b/g : /<w:cellDel\b/g)).toHaveLength(2)
    for (const decision of ['accept', 'reject'] as const) {
      const saved = await decideHeader(bytes, decision)
      const xml = await (await JSZip.loadAsync(saved)).file(part)!.async('string')
      const wide = (decision === 'accept') === insertion
      expect(xml.match(/<w:gridCol\b/g)).toHaveLength(wide ? 3 : 2)
      expect(xml.match(/<w:tc\b/g)).toHaveLength(wide ? 6 : 4)
      expect(xml).toContain('w:type="dxa" w:w="' + (wide ? 5015 : 4200) + '"')
      expect(xml.includes('>Tax</w:t>')).toBe(wide)
      expect(xml).toMatch(new RegExp('>' + (decision === 'accept' ? '25' : '20') + '</w:t>'))
      expect(xml).not.toMatch(/<w:(?:ins|del|cellIns|cellDel)\b/)
      expect(xml).toContain(outside)
    }
  }
})

it('reviews real header revisions and preserves element-looking text inside an XML comment', async () => {
  const zip = await JSZip.loadAsync(await version(true))
  const path = 'word/stories/header21.xml'
  const revision = '<w:p><w:ins w:id="4" w:author="Lin"><w:r><w:t>2027</w:t></w:r></w:ins></w:p>'
  const comment = '<!--' + revision + '-->'
  zip.file(path, `<w:hdr xmlns:w="${word}">${comment}${revision}</w:hdr>`)
  const parsed = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
  const revisions = headerFooterRevisions(readSections(parsed), parsed.hfParts)
  expect(revisions).toHaveLength(1)
  const reviewed = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
    headerFooterReview: revisions.map((r) => ({ ...r, decision: 'accept' })),
  })
  const result = await JSZip.loadAsync(reviewed)
  expect(await result.file(path)!.async('string')).toContain(
    comment + '<w:p><w:r><w:t>2027</w:t></w:r></w:p>',
  )
})
