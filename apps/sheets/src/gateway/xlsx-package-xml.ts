// Modified by TandemFolio contributors for prefix-preserving Excel package relationships and metadata.
import { childElements } from './xlsx-style-entries'

export function attr(element: string, name: string): string | undefined {
  const match = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(element)
  return match?.[1] ?? match?.[2]
}

export function resolveRelTarget(fromPart: string, target: string): string {
  const base = target.startsWith('/') ? [] : fromPart.split('/').slice(0, -1)
  for (const segment of target.split('/')) {
    if (segment === '..') base.pop()
    else if (segment !== '.' && segment !== '') base.push(segment)
  }
  return base.join('/')
}

export function unescapeXml(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, code: string) => String.fromCodePoint(Number(code)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, code: string) => String.fromCodePoint(parseInt(code, 16)))
    .replace(/&amp;/g, '&')
}

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

export function attribute(tag: string, name: string): string | null {
  const value = attr(tag, name)
  return value === undefined ? null : unescapeXml(value)
}

export function localName(name: string): string {
  return name.slice(name.indexOf(':') + 1)
}

export function prefix(name: string): string {
  return name.slice(0, name.indexOf(':') + 1)
}

export function opening(xml: string): string {
  return /^<(?:[^>"']|"[^"]*"|'[^']*')+>/.exec(xml)?.[0] ?? ''
}

export function partChildren(xml: string, tag: string) {
  const root = childElements(xml)[0]
  return root ? childElements(root.inner).filter((child) => localName(child.name) === tag) : []
}

/** Preserve the producer's namespace prefix and append before an optional extension list. */
export function appendChild(xml: string, build: (prefix: string) => string): string {
  const root = childElements(xml)[0]
  if (!root) throw new Error('Missing workbook part root.')
  const child = build(prefix(root.name))
  const tag = opening(root.xml)
  if (tag.endsWith('/>'))
    return xml.replace(root.xml, () => tag.slice(0, -2) + '>' + child + `</${root.name}>`)
  const ext = childElements(root.inner).find((entry) => localName(entry.name) === 'extLst')
  const at = ext
    ? xml.indexOf(root.xml) + tag.length + root.inner.indexOf(ext.xml)
    : xml.lastIndexOf(`</${root.name}`)
  return xml.slice(0, at) + child + xml.slice(at)
}

export function relatedPartsById(rels: string, from: string, type: string) {
  const targets = new Map<string, string>()
  for (const entry of partChildren(rels, 'Relationship')) {
    if (attribute(entry.xml, 'Type') !== type || attribute(entry.xml, 'TargetMode') === 'External')
      continue
    const id = attribute(entry.xml, 'Id')
    const target = attribute(entry.xml, 'Target')
    if (id && target) targets.set(id, resolveRelTarget(from, target))
  }
  return targets
}

export function relatedPart(rels: string, from: string, type: string): string | null {
  return relatedPartsById(rels, from, type).values().next().value ?? null
}

export function appendPartRelationship(
  relsXml: string,
  id: string,
  type: string,
  target: string,
): string {
  return appendChild(
    relsXml,
    (ns) =>
      `<${ns}Relationship Id="${id}" Type="${escapeXml(type)}" Target="${escapeXml(target)}"/>`,
  )
}
