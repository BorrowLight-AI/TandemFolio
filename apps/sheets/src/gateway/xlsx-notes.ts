// Modified by TandemFolio contributors. See docs/migration/provenance.md.
/// Legacy-comment (note) writer: replaces a worksheet's full comment set —
/// the comments part, the note shapes of the VML drawing Excel needs to show
/// them, the worksheet rels, the `<legacyDrawing>` element, and the
/// [Content_Types].xml entries. Non-note VML shapes (checkboxes, buttons)
/// survive a rewrite untouched.

import { formatAddress, parseAddress } from '../domain/cell-address'
import type { WorkbookCommentThread, WorkbookNotePicture } from '../shared/desktop-api'
import { appendPartRelationship, attr, partChildren, relatedPart, relatedPartsById } from './xlsx-package-xml'
import {
  registerContentTypeDefault,
  relativeTarget,
  relsPathFor,
  type MutablePackage,
} from './xlsx-drawing-add'
import { ensureRelationshipNamespace } from './xlsx-hyperlinks'
import { maxRelationshipId } from './xlsx-sheets'
import {
  readCommentThreads,
  syncThreadedComments,
  THREADED_COMMENTS_REL_TYPE,
  PERSONS_REL_TYPE,
} from './xlsx-threaded-comments'

export class NoteEditError extends Error {}

export interface SheetNote {
  readonly row: number
  readonly column: number
  readonly author: string
  readonly text: string
  readonly thread?: WorkbookCommentThread | undefined
  readonly picture?: WorkbookNotePicture | null | undefined
}

function decodeXml(value: string): string {
  return value
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .replace(/&#([0-9]+);/g, (_, decimal: string) => String.fromCodePoint(Number(decimal)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

const COMMENTS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
const VML_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing'
const COMMENTS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'
const CONTENT_TYPES_PATH = '[Content_Types].xml'

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function columnName(index: number): string {
  let label = ''
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) {
    label = String.fromCharCode(65 + (i % 26)) + label
  }
  return label
}

function worksheetRelsPath(worksheetPath: string): string {
  return worksheetPath.replace(/^(xl\/worksheets\/)([^/]+)$/, '$1_rels/$2.rels')
}

export async function readSheetNotes(
  worksheetPath: string,
  relsXml: string | null,
  readText: (path: string) => Promise<string | null>,
): Promise<SheetNote[]> {
  if (relsXml === null) return []
  const path = relatedPart(relsXml, worksheetPath, COMMENTS_REL_TYPE)
  const commentsXml = path && (await readText(path))
  const notes = commentsXml ? readLegacyNotes(commentsXml) : []
  const vmlPath = relatedPart(relsXml, worksheetPath, VML_REL_TYPE)
  if (notes.length && vmlPath) {
    const [vml, rels] = await Promise.all([readText(vmlPath), readText(relsPathFor(vmlPath))])
    if (vml && rels) {
      const pictures = readNotePictures(vml, relatedPartsById(rels, vmlPath, IMAGE_REL))
      notes.forEach((note, index) => {
        const picture = pictures.get(`${note.row},${note.column}`)
        if (picture) notes[index] = { ...note, picture }
      })
    }
  }
  const threadPath = relatedPart(relsXml, worksheetPath, THREADED_COMMENTS_REL_TYPE)
  if (!threadPath) return notes
  const threads = await readText(threadPath)
  if (!threads) return notes
  const bookRels = await readText('xl/_rels/workbook.xml.rels')
  const personPath = bookRels && relatedPart(bookRels, 'xl/workbook.xml', PERSONS_REL_TYPE)
  const people = personPath && (await readText(personPath))
  const byRef = new Map(notes.map((note) => [formatAddress(note.row, note.column), note]))
  for (const note of readCommentThreads(threads, people ?? ''))
    byRef.set(formatAddress(note.row, note.column), note)
  return [...byRef.values()]
}

function readLegacyNotes(commentsXml: string): SheetNote[] {
  const authorsBody = /<authors\b[^>]*>([\s\S]*?)<\/authors>/.exec(commentsXml)?.[1] ?? ''
  const authors = [...authorsBody.matchAll(/<author\b[^>]*>([\s\S]*?)<\/author>/g)].map((match) =>
    decodeXml((match[1] ?? '').replace(/<[^>]+>/g, '')),
  )
  return [...commentsXml.matchAll(/<comment\b([^>]*)>([\s\S]*?)<\/comment>/g)].flatMap((match) => {
    const attributes = match[1] ?? ''
    const ref = /\bref="([^"]+)"/.exec(attributes)?.[1]?.replace(/\$/g, '')
    const authorId = Number(/\bauthorId="([0-9]+)"/.exec(attributes)?.[1] ?? -1)
    if (!ref || !/^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(ref)) return []
    let column = 0
    const address = /^([A-Z]+)([1-9][0-9]*)$/.exec(ref)!
    for (const character of address[1]!) column = column * 26 + character.charCodeAt(0) - 64
    const text = [...(match[2] ?? '').matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
      .map((part) => decodeXml(part[1] ?? ''))
      .join('')
    return [
      {
        row: Number(address[2]) - 1,
        column: column - 1,
        author: authors[authorId] ?? '',
        text,
      },
    ]
  })
}

async function nextFreePath(
  pkg: MutablePackage,
  template: (index: number) => string,
): Promise<string> {
  for (let index = 1; index < 10_000; index += 1) {
    const candidate = template(index)
    if (!(await pkg.has(candidate))) return candidate
  }
  throw new NoteEditError('No free part name for the comments part.')
}

function buildCommentsXml(notes: readonly SheetNote[]): string {
  const authors: string[] = []
  const authorId = (author: string): number => {
    const existing = authors.indexOf(author)
    if (existing !== -1) return existing
    authors.push(author)
    return authors.length - 1
  }
  const comments = notes
    .map((note) => {
      const ref = `${columnName(note.column)}${note.row + 1}`
      return (
        `<comment ref="${ref}" authorId="${authorId(note.author)}">` +
        `<text><t xml:space="preserve">${escapeXml(note.text)}</t></text></comment>`
      )
    })
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<authors>${authors.map((author) => `<author>${escapeXml(author)}</author>`).join('')}</authors>` +
    `<commentList>${comments}</commentList></comments>`
  )
}

const VML_HEADER =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml"' +
  ' xmlns:o="urn:schemas-microsoft-com:office:office"' +
  ' xmlns:x="urn:schemas-microsoft-com:office:excel">' +
  '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
  '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"' +
  ' path="m,l,21600r21600,l21600,xe">' +
  '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>' +
  '</v:shapetype>'

function noteShape(note: SheetNote, shapeId: number): string {
  // Anchor: from one column right of the cell, spanning ~3 columns / 4 rows.
  const anchor = [note.column + 1, 15, note.row, 2, note.column + 4, 15, note.row + 4, 2].join(',')
  return (
    `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202"` +
    ' style="position:absolute;margin-left:80pt;margin-top:2pt;width:108pt;height:60pt;' +
    `z-index:${shapeId - 1024};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
    '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/>' +
    '<v:path o:connecttype="none"/>' +
    '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>' +
    `<x:Anchor>${anchor}</x:Anchor>` +
    '<x:AutoFill>False</x:AutoFill>' +
    `<x:Row>${note.row}</x:Row><x:Column>${note.column}</x:Column></x:ClientData>` +
    '</v:shape>'
  )
}

const VML_SHAPES = /<((?:[\w.-]+:)?shape)\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/\1\s*>)/g

function noteShapeCell(shape: string): string | null {
  const client =
    /<(?:[\w.-]+:)?ClientData\b[^>]*\bObjectType\s*=\s*(["'])Note\1[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?ClientData\s*>/.exec(
      shape,
    )
  if (!client) return null
  const row = /<(?:[\w.-]+:)?Row\b[^>]*>\s*(\d+)\s*<\//.exec(client[2]!)?.[1]
  const col = /<(?:[\w.-]+:)?Column\b[^>]*>\s*(\d+)\s*<\//.exec(client[2]!)?.[1]
  return row === undefined || col === undefined ? null : `${Number(row)},${Number(col)}`
}

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const VML_FILL = /<(?:[\w.-]+:)?fill\b(?:[^>"']|"[^"]*"|'[^']*')*?\/?>/i

function readNotePictures(vml: string, targets: Map<string, string>) {
  const pictures = new Map<string, Extract<WorkbookNotePicture, { kind: 'part' }>>()
  for (const [shape] of vml.matchAll(VML_SHAPES)) {
    const key = noteShapeCell(shape)
    const fill = VML_FILL.exec(shape)?.[0]
    const id = fill && (attr(fill, 'o:relid') ?? attr(fill, 'r:id'))
    if (!key || !fill || !id) continue
    const mediaPath = targets.get(id)
    if (!mediaPath) continue
    const extension = mediaPath.split('.').at(-1)?.toLowerCase()
    const mediaType =
      extension === 'png'
        ? 'image/png'
        : extension === 'gif'
          ? 'image/gif'
          : extension === 'jpg' || extension === 'jpeg'
            ? 'image/jpeg'
            : null
    if (!mediaType) continue
    const style = attr(shape, 'style') ?? ''
    const pixels = (dimension: string, fallback: number) => {
      const length = new RegExp(`(?:^|;)\\s*${dimension}\\s*:\\s*([0-9.]+)(pt|px)`, 'i').exec(style)
      return length && Number(length[1]) > 0
        ? Math.max(1, Math.round(Number(length[1]) * (length[2] === 'pt' ? 4 / 3 : 1)))
        : fallback
    }
    pictures.set(key, {
      kind: 'part',
      mediaPath,
      mediaType,
      name: decodeXml(attr(fill, 'o:title') ?? '') || mediaPath.split('/').at(-1)!,
      widthPx: pixels('width', 144),
      heightPx: pixels('height', 80),
    })
  }
  return pictures
}

async function applyNotePictures(
  pkg: MutablePackage,
  vmlPath: string,
  vml: string,
  notes: readonly SheetNote[],
  touched: Set<string>,
) {
  const edited = notes.filter((note) => note.picture !== undefined)
  if (!edited.length) return vml
  const path = relsPathFor(vmlPath)
  const hasRels = await pkg.has(path)
  const original = hasRels ? await pkg.readText(path) : EMPTY_RELS
  let rels = original
  const targets = relatedPartsById(rels, vmlPath, IMAGE_REL)
  const existing = readNotePictures(vml, targets)
  const changes = new Map<string, { fill: string; size?: string }>()
  const imageTargets = new Map([...targets].map(([id, path]) => [path, id]))
  for (const note of edited) {
    const cell = `${note.row},${note.column}`
    const picture = note.picture
    if (!picture) {
      if (existing.has(cell)) changes.set(cell, { fill: '' })
      continue
    }
    if (picture.kind === 'part' && existing.get(cell)?.mediaPath === picture.mediaPath) continue
    let mediaPath: string
    if (picture.kind === 'inline') {
      const extension = picture.mediaType.split('/')[1]!
      mediaPath = await nextFreePath(pkg, (index) => `xl/media/image${index}.${extension}`)
      const bytes = Uint8Array.from(atob(picture.base64), (c) => c.charCodeAt(0))
      pkg.addBinary(mediaPath, bytes)
      touched.add(mediaPath)
      await registerContentTypeDefault(pkg, extension, picture.mediaType, touched)
    } else {
      mediaPath = picture.mediaPath
      if (!(await pkg.has(mediaPath))) throw new NoteEditError('Missing note picture.')
    }
    let id = imageTargets.get(mediaPath)
    if (!id) {
      id = `rId${maxRelationshipId(rels) + 1}`
      rels = appendPartRelationship(rels, id, IMAGE_REL, relativeTarget(vmlPath, mediaPath))
      imageTargets.set(mediaPath, id)
    }
    // Match Excel's maximum 255-point note frame while retaining the image aspect ratio.
    const scale = Math.min(0.75, 255 / Math.max(picture.widthPx, picture.heightPx))
    const pt = (pixels: number) => Math.max(1, Math.round(pixels * scale * 100) / 100)
    changes.set(cell, {
      fill: `<v:fill xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" o:relid="${escapeXml(id)}" o:title="${escapeXml(picture.name)}" recolor="t" rotate="t" type="frame"/>`,
      size: `width:${pt(picture.widthPx)}pt;height:${pt(picture.heightPx)}pt`,
    })
  }
  if (rels !== original) {
    if (hasRels) pkg.write(path, rels)
    else pkg.add(path, rels)
    touched.add(path)
  }
  if (!changes.size) return vml
  return vml.replace(VML_SHAPES, (shape) => {
    const change = changes.get(noteShapeCell(shape) ?? '')
    if (!change) return shape
    const tag = /^<(?:[^>"']|"[^"]*"|'[^']*')+>/.exec(shape)![0]
    let rest = shape.slice(tag.length)
    const oldFill = VML_FILL.exec(rest)
    if (oldFill) rest = rest.replace(VML_FILL, () => change.fill)
    else rest = change.fill + rest
    if (!change.size) return tag + rest
    const size = change.size
    const style = (attr(tag, 'style') ?? '')
      .split(';')
      .filter((rule) => !/^\s*(?:width|height)\s*:/i.test(rule) && rule.trim())
    const styled = ` style="${escapeXml(decodeXml(style.join(';')))};${size}"`
    const root = /\sstyle=(?:"[^"]*"|'[^']*')/.test(tag)
      ? tag.replace(/\sstyle=(?:"[^"]*"|'[^']*')/, () => styled)
      : tag.slice(0, -1) + styled + '>'
    return root + rest
  })
}

// Comments XML owns note text. Excel keeps the cell's image, geometry and
// display settings on its VML shape, so reuse that shape for retained cells.
function updateNoteShapes(vml: string, notes: readonly SheetNote[]): string {
  const pending = new Map(notes.map((note) => [`${note.row},${note.column}`, note]))
  const remaining = vml.replace(VML_SHAPES, (shape) => {
    const cell = noteShapeCell(shape)
    return cell === null || pending.delete(cell) ? shape : ''
  })
  if (!pending.size) return remaining
  // Controls, OLE previews and note shapes share the same VML ID space.
  const used = new Set(
    [...vml.matchAll(/\b(?:id|spid)\s*=\s*(["'])_x0000_s(\d+)\1/gi)].map((match) =>
      Number(match[2]),
    ),
  )
  let id = 1025
  let added = ''
  for (const note of pending.values()) {
    while (used.has(id)) id++
    added += noteShape(note, id++)
  }
  const end = remaining.lastIndexOf('</xml>')
  if (end === -1) throw new NoteEditError('Cannot append a note to this VML drawing.')
  return remaining.slice(0, end) + added + remaining.slice(end)
}

function ensureContentTypeOverride(contentTypes: string, partName: string): string {
  if (contentTypes.includes(`PartName="/${partName}"`)) return contentTypes
  return contentTypes.replace(
    '</Types>',
    `<Override PartName="/${partName}" ContentType="${COMMENTS_CONTENT_TYPE}"/></Types>`,
  )
}

function ensureVmlDefault(contentTypes: string): string {
  if (/<Default\b[^>]*Extension="vml"/.test(contentTypes)) return contentTypes
  return contentTypes.replace(
    '</Types>',
    '<Default Extension="vml"' +
      ' ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>',
  )
}

function removePartEntry(xml: string, tag: string, key: string, value: string): string {
  const entry = partChildren(xml, tag).find(
    (child) => decodeXml(attr(child.xml, key) ?? '') === value,
  )
  return entry ? xml.replace(entry.xml, '') : xml
}

const EMPTY_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '</Relationships>'

/// CT_Worksheet order: legacyDrawing follows drawing and precedes these.
const AFTER_LEGACY_DRAWING =
  /<legacyDrawingHF\b|<picture\b|<oleObjects\b|<controls\b|<webPublishItems\b|<tableParts\b|<extLst\b/

function ensureLegacyDrawingElement(worksheetXml: string, rid: string): string {
  worksheetXml = ensureRelationshipNamespace(worksheetXml)
  if (/<legacyDrawing\b/.test(worksheetXml)) return worksheetXml
  const element = `<legacyDrawing r:id="${rid}"/>`
  const anchor = AFTER_LEGACY_DRAWING.exec(worksheetXml)
  if (anchor) {
    return worksheetXml.slice(0, anchor.index) + element + worksheetXml.slice(anchor.index)
  }
  const end = worksheetXml.lastIndexOf('</worksheet>')
  if (end === -1) throw new NoteEditError('Worksheet has no closing element.')
  return worksheetXml.slice(0, end) + element + worksheetXml.slice(end)
}

/// Replaces the worksheet's whole comment set (empty list removes it).
export async function applySheetNotes(
  pkg: MutablePackage,
  worksheetPath: string,
  notes: readonly SheetNote[],
  touchedEntries: Set<string>,
): Promise<void> {
  const relsPath = worksheetRelsPath(worksheetPath)
  const hasRels = await pkg.has(relsPath)
  let relsXml = hasRels ? await pkg.readText(relsPath) : EMPTY_RELS
  const existingCommentsPath = relatedPart(relsXml, worksheetPath, COMMENTS_REL_TYPE)
  const existingVmlPath = relatedPart(relsXml, worksheetPath, VML_REL_TYPE)
  let relsChanged = false

  const existingNotes =
    existingCommentsPath && (await pkg.has(existingCommentsPath))
      ? readLegacyNotes(await pkg.readText(existingCommentsPath))
      : []
  const byAddress = (note: SheetNote) => [formatAddress(note.row, note.column), note] as const
  const threaded = await syncThreadedComments(
    pkg,
    worksheetPath,
    relsXml,
    new Map(notes.map(byAddress)),
    new Map(existingNotes.map(byAddress)),
    touchedEntries,
  )
  if (threaded.relsXml !== relsXml) {
    relsXml = threaded.relsXml
    relsChanged = true
  }
  if (threaded.partRemoved && threaded.partPath) {
    relsXml = removePartEntry(relsXml, 'Relationship', 'Type', THREADED_COMMENTS_REL_TYPE)
    relsChanged = true
    const types = await pkg.readText(CONTENT_TYPES_PATH)
    const next = removePartEntry(types, 'Override', 'PartName', '/' + threaded.partPath)
    if (next !== types) {
      pkg.write(CONTENT_TYPES_PATH, next)
      touchedEntries.add(CONTENT_TYPES_PATH)
    }
  }
  const legacyNotes = notes.map((note) => {
    const mirror = threaded.legacy.get(formatAddress(note.row, note.column))
    return mirror ? { ...note, ...mirror } : note
  })
  if (notes.length === 0) {
    if (existingCommentsPath === null) {
      if (relsChanged) {
        pkg.write(relsPath, relsXml)
        touchedEntries.add(relsPath)
      }
      return
    }
    pkg.remove(existingCommentsPath)
    touchedEntries.add(existingCommentsPath)
    relsXml = removePartEntry(relsXml, 'Relationship', 'Type', COMMENTS_REL_TYPE)
    const contentTypes = await pkg.readText(CONTENT_TYPES_PATH)
    const stripped = removePartEntry(
      contentTypes,
      'Override',
      'PartName',
      '/' + existingCommentsPath,
    )
    if (stripped !== contentTypes) {
      pkg.write(CONTENT_TYPES_PATH, stripped)
      touchedEntries.add(CONTENT_TYPES_PATH)
    }
    if (existingVmlPath !== null && (await pkg.has(existingVmlPath))) {
      const remaining = updateNoteShapes(await pkg.readText(existingVmlPath), [])
      if (/<(?:[\w.-]+:)?shape\b/.test(remaining)) {
        pkg.write(existingVmlPath, remaining)
      } else {
        pkg.remove(existingVmlPath)
        relsXml = removePartEntry(relsXml, 'Relationship', 'Type', VML_REL_TYPE)
        const worksheetXml = await pkg.readText(worksheetPath)
        const withoutLegacy = worksheetXml.replace(/<legacyDrawing\b[^>]*\/>/, '')
        if (withoutLegacy !== worksheetXml) {
          pkg.write(worksheetPath, withoutLegacy)
          touchedEntries.add(worksheetPath)
        }
      }
      touchedEntries.add(existingVmlPath)
    }
    pkg.write(relsPath, relsXml)
    touchedEntries.add(relsPath)
    return
  }

  // Comments part: rewrite in place, or allocate a fresh one.
  let commentsPath = existingCommentsPath
  if (commentsPath === null) {
    commentsPath = await nextFreePath(pkg, (index) => `xl/comments${index}.xml`)
    const rid = `rId${maxRelationshipId(relsXml) + 1}`
    const target = `../${commentsPath.replace(/^xl\//, '')}`
    relsXml = appendPartRelationship(relsXml, rid, COMMENTS_REL_TYPE, target)
    relsChanged = true
    pkg.add(commentsPath, buildCommentsXml(legacyNotes))
  } else {
    pkg.write(commentsPath, buildCommentsXml(legacyNotes))
  }
  touchedEntries.add(commentsPath)

  if (existingVmlPath !== null && (await pkg.has(existingVmlPath))) {
    const original = await pkg.readText(existingVmlPath)
    const updated = await applyNotePictures(
      pkg,
      existingVmlPath,
      updateNoteShapes(original, notes),
      notes,
      touchedEntries,
    )
    if (original !== updated) {
      pkg.write(existingVmlPath, updated)
      touchedEntries.add(existingVmlPath)
    }
  } else {
    const shapes = notes.map((note, index) => noteShape(note, 1025 + index)).join('')
    const vmlPath = await nextFreePath(pkg, (index) => `xl/drawings/vmlDrawing${index}.vml`)
    const rid = `rId${maxRelationshipId(relsXml) + 1}`
    relsXml = appendPartRelationship(
      relsXml,
      rid,
      VML_REL_TYPE,
      `../drawings/${vmlPath.split('/').pop()}`,
    )
    relsChanged = true
    pkg.add(
      vmlPath,
      await applyNotePictures(pkg, vmlPath, `${VML_HEADER}${shapes}</xml>`, notes, touchedEntries),
    )
    touchedEntries.add(vmlPath)
    const worksheetXml = await pkg.readText(worksheetPath)
    const withLegacy = ensureLegacyDrawingElement(worksheetXml, rid)
    if (withLegacy !== worksheetXml) {
      pkg.write(worksheetPath, withLegacy)
      touchedEntries.add(worksheetPath)
    }
  }

  const contentTypes = await pkg.readText(CONTENT_TYPES_PATH)
  const updatedTypes = ensureVmlDefault(ensureContentTypeOverride(contentTypes, commentsPath))
  if (updatedTypes !== contentTypes) {
    pkg.write(CONTENT_TYPES_PATH, updatedTypes)
    touchedEntries.add(CONTENT_TYPES_PATH)
  }

  if (relsChanged) {
    if (hasRels) pkg.write(relsPath, relsXml)
    else pkg.add(relsPath, relsXml)
    touchedEntries.add(relsPath)
  }
}
