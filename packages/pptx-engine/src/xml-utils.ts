// Modified by TandemFolio contributors.
/** XML escaping utilities (same as docx-engine's, used for patch generation). */

/**
 * A fast-xml-parser element node: attributes are '@_'-prefixed, text is '#text',
 * child elements are nested nodes (a single child collapses to an object instead
 * of an array). Parse trees are inherently untyped, so readers probe them through
 * the narrowing helpers below instead of `any`.
 */
export type XmlNode = Record<string, unknown>

/** View an unknown parse-tree value as an element node; non-objects read as empty. */
export function asXmlNode(v: unknown): XmlNode {
  return typeof v === 'object' && v !== null ? (v as XmlNode) : {}
}

/** Normalize fast-xml-parser's single-child collapse: always get an array of element nodes. */
export function xmlArray(v: unknown): XmlNode[] {
  if (Array.isArray(v)) return v.map(asXmlNode)
  return v ? [asXmlNode(v)] : []
}

/** DrawingML ST_Percentage stores "50%" and "50000" as the same fraction. */
export function percentFraction(raw: unknown): number | undefined {
  if (raw == null) return undefined
  const text = String(raw).trim()
  const n = Number.parseFloat(text)
  if (!Number.isFinite(n)) return undefined
  return text.endsWith('%') ? n / 100 : n / 100000
}

/** Read a literal DrawingML RGB or RGBA value without inventing a color from malformed input. */
export function srgbHexValue(raw: unknown): string | undefined {
  const text = String(raw ?? '').trim()
  return /^[0-9a-f]{6}(?:[0-9a-f]{2})?$/i.test(text) ? '#' + text.toUpperCase() : undefined
}

/** XML 1.0 forbids C0 controls (minus tab/LF/CR), U+FFFE/FFFF and lone
    surrogates even when escaped — one such byte makes the whole part
    unparseable and PowerPoint offers repair. VT/FF (common in PDF-extracted
    text) degrade to a space; the rest have no textual meaning and drop. */
// eslint-disable-next-line no-control-regex -- the forbidden chars are the subject
const XML_INVALID_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Cs}/gu

function sanitizeXmlChars(text: string): string {
  XML_INVALID_CHARS.lastIndex = 0
  if (!XML_INVALID_CHARS.test(text)) return text
  XML_INVALID_CHARS.lastIndex = 0
  return text.replace(XML_INVALID_CHARS, (ch) => (ch === '\u000B' || ch === '\u000C' ? ' ' : ''))
}

export function escapeXmlText(text: string): string {
  return sanitizeXmlChars(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;')
}

/**
 * a16:creationId extLst for a newborn <p:cNvPr> — durable identity from birth
 * (design step 0): the GUID is written into the file bytes, so ids survive
 * save→reopen, reparse, group/ungroup, and editors that renumber cNvPr ids.
 * The a16 namespace is declared inline so the fragment is valid standalone.
 */
export function creationIdExtXml(): string {
  return (
    '<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">' +
    `<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{${globalThis.crypto.randomUUID().toUpperCase()}}"/>` +
    '</a:ext>'
  )
}

export function creationIdXml(): string {
  return `<a:extLst>${creationIdExtXml()}</a:extLst>`
}

/** Largest numeric relationship ID in an OPC relationships part, in either XML quote style. */
export function maxRelationshipIdNumber(xml: string): number {
  let max = 0
  for (const match of xml.matchAll(/\sId\s*=\s*(["'])rId(\d+)\1/g)) {
    const id = Number(match[2])
    if (Number.isSafeInteger(id)) max = Math.max(max, id)
  }
  return max
}

export function hasContentTypeOverride(xml: string, path: string): boolean {
  for (const tag of xml.matchAll(/<Override\b[^>]*>/g)) {
    if (/\sPartName\s*=\s*(["'])(.*?)\1/.exec(tag[0])?.[2] === `/${path}`) return true
  }
  return false
}

export function hasDefaultFor(xml: string, extension: string): boolean {
  for (const tag of xml.matchAll(/<Default\b[^>]*>/g)) {
    if (/\sExtension\s*=\s*(["'])(.*?)\1/.exec(tag[0])?.[2] === extension) return true
  }
  return false
}

/** Scan top-level children (depth 1) in the [from,to) range of an xml fragment, returning {name,start,end}. */
export function topLevelChildren(
  xml: string,
  from: number,
  to: number,
): Array<{ name: string; start: number; end: number }> {
  const out: Array<{ name: string; start: number; end: number }> = []
  const re = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/<>!?]+)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g
  re.lastIndex = from
  let depth = 0
  let curStart = -1
  let curName = ''
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null && m.index < to) {
    if (!m[2]) continue
    const closing = m[1] === '/'
    const selfClose = m[4] === '/'
    if (!closing && !selfClose) {
      if (depth === 0) {
        curStart = m.index
        curName = m[2]!
      }
      depth++
    } else if (closing) {
      if (depth === 0) break
      depth--
      if (depth === 0) out.push({ name: curName, start: curStart, end: re.lastIndex })
    } else if (selfClose && depth === 0) {
      out.push({ name: m[2]!, start: m.index, end: re.lastIndex })
    }
  }
  return out
}
