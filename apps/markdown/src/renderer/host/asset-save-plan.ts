// Modified by TandemFolio contributors.
import { MarkdownManager } from '@tiptap/markdown'

import { decodeEntities } from '../editor/inlineTokens'

// Browser-safe adaptation of genspark-ai/genoffice Markdown asset scanning and Save As rewriting.
export interface MarkdownAssetBytes {
  readonly source: string
  readonly mime: 'image/png' | 'image/jpeg' | 'image/gif'
  readonly data: ArrayBuffer
}

export interface MarkdownCompanionFile {
  readonly relativePath: string
  readonly data: ArrayBuffer
}

interface SourceRange {
  readonly start: number
  readonly end: number
  readonly source: string
}

function escapedAt(text: string, index: number): boolean {
  let slashes = 0
  for (let cursor = index - 1; cursor >= 0 && text[cursor] === '\\'; cursor -= 1) slashes += 1
  return slashes % 2 === 1
}

function codeRanges(markdown: string): Array<{ start: number; end: number }> {
  const ranges: Array<{ start: number; end: number }> = []
  let fence: { marker: string; length: number; start: number } | null = null
  let offset = 0
  for (const lineWithBreak of markdown.match(/[^\r\n]*(?:\r\n|\r|\n|$)/g) ?? []) {
    if (!lineWithBreak) continue
    const line = lineWithBreak.replace(/(?:\r\n|\r|\n)$/, '')
    const end = offset + lineWithBreak.length
    if (fence) {
      const close = new RegExp(`^ {0,3}\\${fence.marker}{${fence.length},}[ \\t]*$`)
      if (close.test(line)) {
        ranges.push({ start: fence.start, end })
        fence = null
      }
    } else {
      const open = /^ {0,3}(`{3,}|~{3,})/.exec(line)
      if (open) fence = { marker: open[1]![0]!, length: open[1]!.length, start: offset }
      else if (/^(?: {4}|\t)/.test(line)) ranges.push({ start: offset, end })
    }
    offset = end
  }
  if (fence) ranges.push({ start: fence.start, end: markdown.length })
  for (const match of markdown.matchAll(/(`+)([^\n]*?)\1/g)) {
    const start = match.index
    if (!ranges.some((range) => start >= range.start && start < range.end)) {
      ranges.push({ start, end: start + match[0].length })
    }
  }
  return ranges.sort((left, right) => left.start - right.start)
}

function inside(ranges: ReadonlyArray<{ start: number; end: number }>, position: number): boolean {
  return ranges.some((range) => position >= range.start && position < range.end)
}

function closingBrackets(
  markdown: string,
  excluded: ReturnType<typeof codeRanges>,
): Map<number, number> {
  const stack: number[] = []
  const pairs = new Map<number, number>()
  let skip = 0
  for (let i = 0; i < markdown.length; i++) {
    while (skip < excluded.length && excluded[skip]!.end <= i) skip++
    if (skip < excluded.length && excluded[skip]!.start <= i) {
      i = excluded[skip]!.end - 1
      continue
    }
    if (markdown[i] === '\\') i++
    else if (markdown[i] === '[') stack.push(i)
    else if (markdown[i] === ']') {
      const open = stack.pop()
      if (open !== undefined) pairs.set(open, i)
    }
  }
  return pairs
}

function sourceRange(text: string, start: number, end: number): SourceRange {
  return { start, end, source: text.slice(start, end).replace(/\\([\\()[\]<> ])/g, '$1') }
}

const normalizeLabel = (label: string): string => label.trim().replace(/\s+/g, ' ').toLowerCase()

/** Rewrite only the destination of the first definition used by a rendered image. */
function imageDefinitions(
  text: string,
  labels: Set<string>,
  excluded: ReturnType<typeof codeRanges>,
): SourceRange[] {
  const ranges: SourceRange[] = []
  // The editor's lexer decides which definitions are active. A definition-like line
  // in an ordinary paragraph is prose, even if a real definition occurs later.
  const marked = new MarkdownManager().instance
  const tokens = new marked.Lexer(marked.defaults).lex(text)
  const definitionLines = new Set<number>()
  let line = 0
  for (const token of tokens) {
    const nextLine = line + (token.raw.match(/\n/g)?.length ?? 0)
    if (token.type === 'def' || token.type === 'blockquote' || token.type === 'list') {
      for (let i = line; i <= nextLine; i++) definitionLines.add(i)
    }
    line = nextLine
  }
  const definition =
    /^(?: {0,3}>[ \t]?)*(?: {0,3}(?:[-*+]|\d+[.)])[ \t]+)? {0,3}\[((?:\\[^\r\n]|[^\[\]\\\r\n])+)\]:[ \t]*(?:\r?\n[ \t]*)?(?:<((?:\\[^\r\n]|[^<>\\\r\n])*)>|((?:\\[^\r\n]|[^\s\\])+))/gm
  let offset = 0
  line = 0
  for (const match of text.matchAll(definition)) {
    for (; offset < match.index; offset++) if (text[offset] === '\n') line++
    const label = normalizeLabel(match[1]!)
    if (!labels.has(label) || !definitionLines.has(line) || inside(excluded, match.index)) continue
    const raw = match[2] ?? match[3]!
    const target = tokens.links[label]?.href
    if (target !== raw && target !== sourceRange(raw, 0, raw.length).source) continue
    labels.delete(label)
    const destination = match[2] ?? match[3]!
    const end = match.index + match[0].length - (match[2] !== undefined ? 1 : 0)
    if (destination) ranges.push(sourceRange(text, end - destination.length, end))
  }
  return ranges
}

function markdownImageRanges(
  markdown: string,
  excluded: ReturnType<typeof codeRanges>,
): SourceRange[] {
  const ranges: SourceRange[] = []
  const pairs = closingBrackets(markdown, excluded)
  const references = new Set<string>()
  for (let index = 0; index < markdown.length - 2; index += 1) {
    if (markdown[index] !== '!' || markdown[index + 1] !== '[' || escapedAt(markdown, index))
      continue
    const altEnd = pairs.get(index + 1)
    if (altEnd === undefined || inside(excluded, index)) continue
    if (markdown[altEnd + 1] !== '(') {
      const refStart = altEnd + 1
      const refEnd = markdown[refStart] === '[' ? pairs.get(refStart) : undefined
      const label = refEnd !== undefined ? markdown.slice(refStart + 1, refEnd) : ''
      references.add(normalizeLabel(label || markdown.slice(index + 2, altEnd)))
      index = refEnd ?? altEnd
      continue
    }
    let depth = 1
    let quote = ''
    let angle = false
    let close = -1
    for (let cursor = altEnd + 2; cursor < markdown.length; cursor += 1) {
      const character = markdown[cursor]!
      if (escapedAt(markdown, cursor)) continue
      if (quote) {
        if (character === quote) quote = ''
      } else if (angle) {
        if (character === '>') angle = false
      } else if (character === '<') angle = true
      else if ((character === '"' || character === "'") && /\s/.test(markdown[cursor - 1]!))
        quote = character
      else if (character === '(') depth += 1
      else if (character === ')' && --depth === 0) {
        close = cursor
        break
      }
    }
    if (close < 0) continue
    let start = altEnd + 2
    while (start < close && /\s/.test(markdown[start]!)) start++
    let end = start
    if (markdown[start] === '<') {
      start++
      end = start
      while (end < close && (markdown[end] !== '>' || escapedAt(markdown, end))) end++
    } else {
      while (end < close && (!/\s/.test(markdown[end]!) || escapedAt(markdown, end))) end++
    }
    if (end > start) ranges.push(sourceRange(markdown, start, end))
    index = close
  }
  return references.size ? ranges.concat(imageDefinitions(markdown, references, excluded)) : ranges
}

function htmlImageRanges(markdown: string, excluded: ReturnType<typeof codeRanges>): SourceRange[] {
  const ranges: SourceRange[] = []
  // Consume complete quoted attributes so markup-like text inside them stays literal.
  const tags = /<([a-z][a-z0-9-]*)(?=[\s/>])(?:[^"'<>]|"[^"]*"|'[^']*')*>/gi
  const attributes = /\s+([^\s"'=<>/]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'`=<>]+)))?/dg
  for (const tag of markdown.matchAll(tags)) {
    if (tag[1]!.toLowerCase() !== 'img' || inside(excluded, tag.index)) continue
    const sources = [...tag[0].matchAll(attributes)].filter(
      (attr) => attr[1]!.toLowerCase() === 'src',
    )
    if (sources.length !== 1) continue
    const { indices } = sources[0]!
    const value = indices?.[2] ?? indices?.[3] ?? indices?.[4]
    if (!value) continue
    const [start, end] = value
    ranges.push({
      start: tag.index + start,
      end: tag.index + end,
      source: decodeEntities(tag[0].slice(start, end)),
    })
  }
  return ranges
}

function sourceRanges(markdown: string): SourceRange[] {
  if (!markdown.includes('![') && !/<img\b/i.test(markdown)) return []
  const excluded = codeRanges(markdown)
  return [...markdownImageRanges(markdown, excluded), ...htmlImageRanges(markdown, excluded)].sort(
    (left, right) => left.start - right.start,
  )
}

export function extractMarkdownImageSources(markdown: string): string[] {
  return sourceRanges(markdown).map((range) => range.source)
}

export function rewriteMarkdownImageSources(
  markdown: string,
  rewrites: ReadonlyMap<string, string>,
  ranges = sourceRanges(markdown),
): string {
  let output = ''
  let cursor = 0
  for (const range of ranges) {
    const replacement = rewrites.get(range.source)
    if (!replacement) continue
    output += markdown.slice(cursor, range.start) + replacement
    cursor = range.end
  }
  return cursor ? output + markdown.slice(cursor) : markdown
}

function safeRelativeSource(source: string): string | null {
  if (
    !source ||
    source.includes('\0') ||
    source.includes('?') ||
    source.includes('#') ||
    source.startsWith('/') ||
    source.startsWith('\\') ||
    /^[a-z][a-z0-9+.-]*:/i.test(source)
  ) {
    return null
  }
  let decoded: string
  try {
    decoded = decodeURIComponent(source).replace(/\\/g, '/')
  } catch {
    return null
  }
  const segments = decoded.split('/')
  return segments.some((segment) => !segment || segment === '.' || segment === '..')
    ? null
    : decoded
}

function decodeDataImage(source: string): MarkdownAssetBytes | null {
  const match = /^data:(image\/(?:png|jpeg|gif));base64,([a-z0-9+/=\s]+)$/i.exec(source)
  if (!match) return null
  try {
    const binary = atob(match[2]!.replace(/\s/g, ''))
    if (binary.length < 1 || binary.length > 20_971_520) return null
    const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0))
    return {
      source,
      mime: match[1]!.toLowerCase() as MarkdownAssetBytes['mime'],
      data: bytes.buffer,
    }
  } catch {
    return null
  }
}

function safeStem(source: string): string {
  const name = source.replace(/\\/g, '/').split('/').pop() ?? 'image'
  const withoutExtension = name.replace(/\.[a-z0-9]{1,10}$/i, '')
  return (
    withoutExtension
      .replace(/[\x00-\x1f/\\:*?"<>|#%]+/g, '_')
      .replace(/\s+/g, '_')
      .replace(/^\.+/, '')
      .slice(0, 80)
      .replace(/[. ]+$/g, '') || 'image'
  )
}

async function digestPrefix(data: ArrayBuffer): Promise<string> {
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', data))
  return [...digest]
    .slice(0, 6)
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('')
}

export async function prepareMarkdownAssetSave(
  text: string,
  available: readonly MarkdownAssetBytes[],
  options: { readonly copyRelative: boolean },
): Promise<{
  readonly text: string
  readonly companionFiles: readonly MarkdownCompanionFile[]
  readonly rewrites: ReadonlyMap<string, string>
}> {
  const availableBySource = new Map(available.map((asset) => [asset.source, asset]))
  const rewrites = new Map<string, string>()
  const companionByPath = new Map<string, MarkdownCompanionFile>()
  const ranges = sourceRanges(text)
  for (const source of new Set(ranges.map((range) => range.source))) {
    const embedded = decodeDataImage(source)
    const relative = safeRelativeSource(source)
    const asset = embedded ?? (relative ? availableBySource.get(source) : undefined)
    if (!asset) continue
    if (!embedded && /^assets\/[a-z0-9_.-]+-[a-f0-9]{12}\.(?:png|jpe?g|gif)$/i.test(relative!)) {
      companionByPath.set(relative!, { relativePath: relative!, data: asset.data })
      continue
    }
    if (!embedded && !options.copyRelative) {
      continue
    }
    const extension = asset.mime === 'image/jpeg' ? 'jpg' : asset.mime.slice('image/'.length)
    const relativePath = `assets/${safeStem(embedded ? 'image' : relative!)}-${await digestPrefix(asset.data)}.${extension}`
    rewrites.set(source, relativePath)
    companionByPath.set(relativePath, { relativePath, data: asset.data })
  }
  return {
    text: rewriteMarkdownImageSources(text, rewrites, ranges),
    companionFiles: [...companionByPath.values()],
    rewrites,
  }
}
