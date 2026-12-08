// Modified by TandemFolio contributors for section-aware Word comparison.
import { xmlChildSlices } from './generate'
import { decodeEntities } from './parse-xml-text'
import { escapeXmlAttr } from './xml-utils'

type Element = ReturnType<typeof xmlChildSlices>[number]
type StoryKind = 'header' | 'footer'
type Variant = 'default' | 'first' | 'even'
const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const namespace = 'urn:tandemfolio:word:section-reference:1'

export interface SectionReferenceRevision {
  id: string
  kind: 'ins' | 'del'
  author: string
  date?: string
  through: number
  /** Original revised relationship when the review copy isolated a shared part. */
  target?: string
}

function attribute(tag: string, name: string) {
  const match = new RegExp(`\\s${name}\\s*=\\s*(["'])(.*?)\\1`).exec(tag)
  return match ? decodeEntities(match[2]!) : undefined
}

/** Word tracks the story contents natively. An ignorable choice records the link-to-previous decision. */
export function markSectionStory(xml: string, record: SectionReferenceRevision): string {
  const root = xmlChildSlices(xml)[0]!
  const target = record.target ? ` target="${escapeXmlAttr(record.target)}"` : ''
  const date = record.date ? ` w:date="${escapeXmlAttr(record.date)}"` : ''
  const marker = `<mc:AlternateContent xmlns:mc="${compatibility}" xmlns:tf="${namespace}"><mc:Choice Requires="tf">` +
    `<tf:sectionReference kind="${record.kind}" w:id="${record.id}" w:author="${escapeXmlAttr(record.author)}"${date} through="${record.through}"${target}/>` +
    '</mc:Choice><mc:Fallback/></mc:AlternateContent>'
  if (root.xml.endsWith('/>')) return xml.slice(0, root.end - 2) + '>' + marker + `</${root.name}>` + xml.slice(root.end)
  return xml.slice(0, root.contentEnd) + marker + xml.slice(root.contentEnd)
}

export function sectionStoryRecord(xml: string): { revision: SectionReferenceRevision; element: Element } | undefined {
  if (!xml.includes(namespace)) return
  const root = xmlChildSlices(xml)[0]
  if (!root) return
  const open = (el: Element) => xml.slice(el.start, el.contentStart)
  for (const element of xmlChildSlices(xml, root)) {
    if (!element.name.endsWith(':AlternateContent')) continue
    const choice = xmlChildSlices(xml, element).find(e => e.name.endsWith(':Choice'))
    const field = choice && xmlChildSlices(xml, choice)[0]
    if (!choice || !field?.name.endsWith(':sectionReference')) continue
    const qualified = (el: Element, parents: Element[]) => {
      const name = 'xmlns:' + el.name.split(':')[0]
      return [el, ...parents].map(n => attribute(open(n), name)).find(value => value !== undefined)
    }
    if (qualified(element, [root]) !== compatibility || qualified(choice, [element, root]) !== compatibility ||
      qualified(field, [choice, element, root]) !== namespace) continue
    const tag = open(field)
    const id = attribute(tag, 'w:id'), kind = attribute(tag, 'kind'), through = attribute(tag, 'through')
    if (!id || !/^\d+$/.test(id) || !through || !/^\d+$/.test(through) ||
      !Number.isSafeInteger(Number(through)) || Number(through) < Number(id) ||
      (kind !== 'ins' && kind !== 'del')) continue
    return { element, revision: { kind, id, through: Number(through), author: attribute(tag, 'w:author') ?? '',
      date: attribute(tag, 'w:date'), target: attribute(tag, 'target') } }
  }
}

export function currentSection(xml?: string | null) {
  if (!xml?.includes('<w:sectPr')) return
  const root = xmlChildSlices(xml)[0]
  if (root?.name === 'w:sectPr') return root
  if (!root) return
  if (root.name === 'w:p') {
    const props = xmlChildSlices(xml, root).find(el => el.name === 'w:pPr')
    return props && xmlChildSlices(xml, props).find(el => el.name === 'w:sectPr')
  }
}

/** Section links are reviewed in their stories, separately from the text of the break paragraph. */
export function withoutSectionReferences(xml: string) {
  if (!xml.includes('<w:sectPr')) return xml
  const section = currentSection(xml)
  if (!section) return xml
  const children = xmlChildSlices(xml, section)
  let cursor = section.contentStart
  const keep = [xml.slice(0, section.contentStart).replace(/\/>$/, '>')]
  for (const child of children) {
    if (child.name !== 'w:headerReference' && child.name !== 'w:footerReference') continue
    keep.push(xml.slice(cursor, child.start))
    cursor = child.end
  }
  if (section.xml.endsWith('/>')) keep.push('</w:sectPr>')
  return keep.join('') + xml.slice(cursor)
}

/** Replace a current section reference in a body paragraph or the final section, preserving other XML. */
export function patchSectionReference(xml: string, kind: StoryKind, variant: Variant, target: string | null, previous?: string): string {
  const section = currentSection(xml)
  if (!section) return xml
  const ref = xmlChildSlices(xml, section).find(el => {
    if (el.name !== `w:${kind}Reference`) return false
    const type = attribute(el.xml, 'w:type') ?? 'default'
    return (type === variant || (type === 'odd' && variant === 'default')) &&
      (previous === undefined || attribute(el.xml, 'r:id') === previous)
  })
  const tag = target === null ? '' : `<w:${kind}Reference w:type="${variant}" r:id="${escapeXmlAttr(target)}"/>`
  if (ref) {
    const replacement = target === null ? '' : ref.xml.replace(/(\sr:id\s*=\s*)(["'])(.*?)\2/, (_match, prefix) => prefix + '"' + escapeXmlAttr(target) + '"')
    return xml.slice(0, ref.start) + replacement + xml.slice(ref.end)
  }
  if (target === null || previous !== undefined) return xml
  if (section.xml.endsWith('/>')) return xml.slice(0, section.end - 2) + '>' + tag + '</w:sectPr>' + xml.slice(section.end)
  return xml.slice(0, section.contentStart) + tag + xml.slice(section.contentStart)
}
