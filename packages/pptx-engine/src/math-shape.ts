// Modified by TandemFolio contributors for native PowerPoint equation shapes.
import { ommlToText } from './omml-text'
import { escapeXmlText, topLevelChildren } from './xml-utils'

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const MATH_FALLBACK_LOCKS =
  '<a:spLocks noRot="1" noChangeAspect="1" noMove="1" noResize="1" noEditPoints="1" ' +
  'noAdjustHandles="1" noChangeArrowheads="1" noChangeShapeType="1" noTextEdit="1"/>'

const BARE_MATH = /<a14:m\b[^>]*(?:\/>|>[\s\S]*?<\/a14:m>)/g
const INLINE_CHOICE =
  /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<a14:m\b[\s\S]*?<\/mc:AlternateContent>/g

/**
 * A shape or table that has come to hold an equation, wrapped the way PowerPoint
 * wraps one: the object itself as the a14 Choice, and for readers without a14 a
 * locked copy as the Fallback. PowerPoint fills that copy with a picture of the
 * object; drawing one needs a rasteriser this layer does not have, so the copy
 * keeps the text and shows each equation as its one-line reading.
 */
export function wrapMathAnchor(xml: string): string {
  if (!xml.includes('<a14:m') || !/^<p:(?:sp|graphicFrame)\b/.test(xml)) return xml
  // Former versions wrapped just the run, which already has its own fallback.
  if (!xml.replace(INLINE_CHOICE, '').includes('<a14:m')) return xml
  const fallback = fallbackShape(xml)
  return (
    `<mc:AlternateContent xmlns:mc="${MC_NS}"><mc:Choice xmlns:a14="${A14_NS}" Requires="a14">` +
    `${xml}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
  )
}

function fallbackShape(xml: string): string {
  return xml
    .replace(
      INLINE_CHOICE,
      (block) => /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(block)?.[1] ?? '',
    )
    .replace(
      BARE_MATH,
      (m) => `<a:r><a:rPr lang="en-US"/><a:t>${escapeXmlText(ommlToText(m))}</a:t></a:r>`,
    )
    .replace(/<p:cNvSpPr((?:"[^"]*"|[^">])*)\/>/, `<p:cNvSpPr$1>${MATH_FALLBACK_LOCKS}</p:cNvSpPr>`)
}

type XmlSlice = { start: number; end: number; name: string }

function children(xml: string, element: XmlSlice) {
  const open = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*?>/.exec(xml.slice(element.start, element.end))
  if (!open || open[0].endsWith('/>')) return []
  return topLevelChildren(
    xml,
    element.start + open[0].length,
    xml.lastIndexOf('</', element.end - 1),
  )
}

/** The branch PowerPoint edits when it has wrapped an entire shape or table for its math. */
export function mathShapeBranches(xml: string) {
  if (!xml.startsWith('<mc:AlternateContent') || !xml.includes('<a14:m')) return
  const wrappers = children(xml, { name: 'mc:AlternateContent', start: 0, end: xml.length })
  const primary = wrappers[0]
  if (primary?.name !== 'mc:Choice') return
  const opening = xml.slice(primary.start, xml.indexOf('>', primary.start) + 1)
  if (!/\sRequires\s*=\s*(["'])a14\1/.test(opening)) return
  const choice = children(xml, primary)[0]
  if (
    !choice ||
    !['p:sp', 'p:graphicFrame'].includes(choice.name) ||
    !xml.slice(choice.start, choice.end).includes('<a14:m')
  )
    return
  const alternate = wrappers.find((w) => w.name === 'mc:Fallback')
  const fallback = alternate && children(xml, alternate)[0]
  return { choice, fallback, wrappers }
}

/** A Choice can declare namespaces locally that its copied child still references. */
function retainNamespaces(child: string, ancestors: string[]): string {
  const bindings = new Map<string, string>()
  const declaration = /\s(xmlns:[\w.-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g
  for (const tag of ancestors)
    for (const [decl, name] of tag.matchAll(declaration)) bindings.set(name!, decl)
  const opening = child.slice(0, child.indexOf('>'))
  for (const [, name] of opening.matchAll(declaration)) bindings.delete(name!)
  const needed = [...bindings].filter(([name]) => child.includes(name.slice(6) + ':'))
  return child.replace(/^<[^\s/>]+/, (start) => start + needed.map(([, decl]) => decl).join(''))
}

/** Keep a PowerPoint-authored picture when moving it. Refresh its reading after a content edit. */
export function editMathShape(
  xml: string,
  edit: (shape: string) => string,
  moveFallback?: (shape: string) => string,
): string {
  const branches = mathShapeBranches(xml)
  if (!branches) return wrapMathAnchor(edit(xml))
  const { choice, fallback, wrappers } = branches
  const original = xml.slice(choice.start, choice.end)
  const edited = edit(original)
  if (edited === original) return xml
  const choiceTag = xml.slice(wrappers[0]!.start, xml.indexOf('>', wrappers[0]!.start) + 1)
  if (!moveFallback && !/<a14:|\sa14:/.test(edited) && wrappers.length === 2) {
    return retainNamespaces(edited, [xml.slice(0, xml.indexOf('>') + 1), choiceTag])
  }
  const result = xml.slice(0, choice.start) + edited
  if (!fallback) return result + xml.slice(choice.end)
  const replacement = moveFallback
    ? moveFallback(xml.slice(fallback.start, fallback.end))
    : retainNamespaces(fallbackShape(edited), [choiceTag])
  return result + xml.slice(choice.end, fallback.start) + replacement + xml.slice(fallback.end)
}
