// Modified by TandemFolio contributors for the mounted browser workbook. See docs/migration/provenance.md.
/// Keeps `xl/threadedComments/*.xml` in step with a note rewrite. Excel
/// stores a modern comment twice: the thread part holds the real text and
/// the legacy comments part only mirrors it behind a "[Threaded comment]"
/// notice. Rewriting the mirror alone leaves Excel showing the stale thread.

import type { WorkbookCommentThread } from '../shared/desktop-api'
import { parseAddress } from '../domain/cell-address'
import type { SheetNote } from './xlsx-notes'
import { appendChild, appendPartRelationship, attribute, escapeXml, localName, opening, partChildren, prefix, relatedPart, unescapeXml } from './xlsx-package-xml'
import { childElements } from './xlsx-style-entries'
import { maxRelationshipId } from './xlsx-sheets'

export const THREADED_COMMENTS_REL_TYPE =
  'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'
export const PERSONS_REL_TYPE = 'http://schemas.microsoft.com/office/2017/10/relationships/person'
const THREADED_COMMENTS_CONTENT_TYPE = 'application/vnd.ms-excel.threadedcomments+xml'
const PERSONS_CONTENT_TYPE = 'application/vnd.ms-excel.person+xml'
const THREADED_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
const WORKBOOK_PATH = 'xl/workbook.xml'
const WORKBOOK_RELS_PATH = 'xl/_rels/workbook.xml.rels'
const DEFAULT_PERSONS_PATH = 'xl/persons/person.xml'
const CONTENT_TYPES_PATH = '[Content_Types].xml'

const MIRROR_NOTICE =
  '[Threaded comment]\n\n' +
  'Your version of Excel allows you to read this threaded comment; however, any edits to it ' +
  'will get removed if the file is opened in a newer version of Excel. Learn more: ' +
  'https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    '

export interface LegacyCommentEntry {
  readonly author: string
  readonly text: string
}

type SheetThread = WorkbookCommentThread

export interface ThreadedNote extends LegacyCommentEntry {
  /// Object: write this thread. `null`: the cell is a plain note now (a
  /// thread it had is dropped). Absent: legacy-only caller, see below.
  readonly thread?: SheetThread | null | undefined
}

interface ThreadedPackage {
  has(path: string): Promise<boolean>
  readText(path: string): Promise<string>
  write(path: string, content: string): void
  add(path: string, content: string): void
  remove(path: string): void
}

interface ThreadEntry {
  readonly raw: string
  readonly ref: string
  readonly name: string
  readonly id: string
  readonly personId: string
  readonly dT: string
  readonly done: boolean
  readonly parentId: string | null
  readonly text: string
}

/// Stable person GUID derived from the display name, so the same user maps
/// to one `<person>` across sessions without storing anything (FNV-1a over
/// four seeds, laid out as a braced GUID like Excel's).
export function personIdFor(displayName: string): string {
  const words: string[] = []
  for (let seed = 0; seed < 4; seed += 1) {
    let hash = (0x811c9dc5 ^ (seed * 0x9e3779b9)) >>> 0
    for (const char of `${seed}:${displayName}`) {
      hash ^= char.codePointAt(0)!
      hash = Math.imul(hash, 0x01000193) >>> 0
    }
    words.push(hash.toString(16).padStart(8, '0').toUpperCase())
  }
  const hex = words.join('')
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`
}

function parseThreads(xml: string): Map<string, ThreadEntry[]> {
  const threads = new Map<string, ThreadEntry[]>()
  for (const element of partChildren(xml, 'threadedComment')) {
    const tag = opening(element.xml)
    const ref = attribute(tag, 'ref')?.replaceAll('$', '').toUpperCase()
    if (!ref || !/^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(ref)) continue
    const body = childElements(element.inner).find((child) => localName(child.name) === 'text')
    const entry: ThreadEntry = {
      raw: element.xml,
      name: element.name,
      ref,
      id: attribute(tag, 'id') ?? '',
      personId: attribute(tag, 'personId') ?? '',
      dT: attribute(tag, 'dT') ?? '',
      done: ['1', 'true'].includes(attribute(tag, 'done') ?? ''),
      parentId: attribute(tag, 'parentId'),
      text: unescapeXml(body?.inner ?? ''),
    }
    const list = threads.get(ref)
    if (list) list.push(entry)
    else threads.set(ref, [entry])
  }
  return threads
}

export function readCommentThreads(threads: string, people: string): SheetNote[] {
  const authors = new Map(
    partChildren(people, 'person').map((person) => [
      attribute(person.xml, 'id'),
      attribute(person.xml, 'displayName') ?? '',
    ]),
  )
  const message = (entry: ThreadEntry) => ({
    id: entry.id,
    personId: entry.personId,
    author: authors.get(entry.personId) ?? '',
    dT: entry.dT,
  })
  const notes: SheetNote[] = []
  for (const [ref, entries] of parseThreads(threads)) {
    const root = entries.find((entry) => !entry.parentId)
    if (!root) continue
    const replies = entries.flatMap((entry) =>
      entry.parentId ? [{ ...message(entry), parentId: entry.parentId, text: entry.text }] : [],
    )
    notes.push({
      ...parseAddress(ref),
      text: root.text,
      author: authors.get(root.personId) ?? '',
      thread: { ...message(root), done: root.done, replies },
    })
  }
  return notes
}

/// What the viewer shows for a thread (mirrors the sidecar reader): root
/// text followed by each reply in document order.
export function threadDisplayText(entries: readonly { readonly text: string }[]): string {
  return entries.map((entry) => entry.text).join('\n\n')
}

export function threadedMirrorText(text: string): string {
  return `${MIRROR_NOTICE}${text}`
}

/// Excel's legacy mirror of a whole thread: the notice, the root under
/// "Comment:", then each reply under its own "Reply:" line.
export function threadMirrorText(rootText: string, replies: readonly { text: string }[]): string {
  return (
    threadedMirrorText(rootText) + replies.map((reply) => `\nReply:\n    ${reply.text}`).join('')
  )
}

function entryXml(
  ref: string,
  entry: { id: string; personId: string; dT: string; text: string },
  parentId: string | null,
  done: boolean,
  ns: string,
  original: ThreadEntry | undefined,
): string {
  if (original) {
    const tag = opening(original.raw)
    let next = tag
    const set = (key: string, value: string | null) => {
      const matcher = new RegExp(`\\s+${key}\\s*=\\s*(?:"[^"]*"|'[^']*')`)
      const field = value === null ? '' : ` ${key}="${escapeXml(value)}"`
      if (matcher.test(next)) next = next.replace(matcher, () => field)
      else if (field) next = next.replace(/\/?>$/, (end) => field + end)
    }
    if (ref !== original.ref) set('ref', ref)
    if (done !== original.done) set('done', done ? '1' : null)
    if (entry.personId !== original.personId) set('personId', entry.personId)
    if (entry.dT !== original.dT) set('dT', entry.dT)
    if (parentId !== original.parentId) set('parentId', parentId)
    const raw = next + original.raw.slice(tag.length)
    return entry.text === original.text ? raw : replaceEntryText(raw, entry.text)
  }
  return (
    `<${ns}threadedComment ref="${escapeXml(ref)}" dT="${escapeXml(entry.dT)}"` +
    ` personId="${escapeXml(entry.personId)}" id="${escapeXml(entry.id)}"` +
    (parentId === null ? '' : ` parentId="${escapeXml(parentId)}"`) +
    (done ? ' done="1"' : '') +
    `><${ns}text>${escapeXml(entry.text)}</${ns}text></${ns}threadedComment>`
  )
}

function sameThread(entries: readonly ThreadEntry[], note: ThreadedNote, thread: SheetThread) {
  const root = entries.find((entry) => entry.parentId === null)
  if (!root) return false
  const replies = entries.filter((entry) => entry !== root)
  if (
    root.id !== thread.id ||
    root.personId !== thread.personId ||
    root.dT !== thread.dT ||
    root.done !== thread.done ||
    root.text !== note.text ||
    replies.length !== thread.replies.length
  ) {
    return false
  }
  return replies.every((entry, index) => {
    const reply = thread.replies[index]!
    return (
      entry.id === reply.id &&
      entry.personId === reply.personId &&
      entry.dT === reply.dT &&
      entry.text === reply.text &&
      entry.parentId === (reply.parentId ?? thread.id)
    )
  })
}

interface PersonsPart {
  readonly path: string
  readonly exists: boolean
  xml: string
  readonly ids: Set<string>
}

async function readPersons(pkg: ThreadedPackage): Promise<PersonsPart> {
  let path = DEFAULT_PERSONS_PATH
  if (await pkg.has(WORKBOOK_RELS_PATH)) {
    const rels = await pkg.readText(WORKBOOK_RELS_PATH)
    path = relatedPart(rels, WORKBOOK_PATH, PERSONS_REL_TYPE) ?? path
  }
  if (!(await pkg.has(path))) {
    return {
      path: DEFAULT_PERSONS_PATH,
      exists: false,
      xml:
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        `<personList xmlns="${THREADED_NS}"></personList>`,
      ids: new Set(),
    }
  }
  const xml = await pkg.readText(path)
  const ids = new Set(
    partChildren(xml, 'person')
      .map((entry) => attribute(entry.xml, 'id'))
      .filter((id): id is string => id !== null),
  )
  return { path, exists: true, xml, ids }
}

function ensurePerson(persons: PersonsPart, id: string, displayName: string): boolean {
  if (persons.ids.has(id)) return false
  persons.ids.add(id)
  const name = escapeXml(displayName)
  persons.xml = appendChild(
    persons.xml,
    (ns) =>
      `<${ns}person displayName="${name}" id="${escapeXml(id)}" userId="${name}" providerId="None"/>`,
  )
  return true
}

async function ensureContentType(
  pkg: ThreadedPackage,
  partName: string,
  contentType: string,
  touchedEntries: Set<string>,
): Promise<void> {
  const contentTypes = await pkg.readText(CONTENT_TYPES_PATH)
  if (contentTypes.includes(`PartName="/${partName}"`)) return
  pkg.write(
    CONTENT_TYPES_PATH,
    contentTypes.replace(
      '</Types>',
      `<Override PartName="/${partName}" ContentType="${contentType}"/></Types>`,
    ),
  )
  touchedEntries.add(CONTENT_TYPES_PATH)
}

async function savePersons(
  pkg: ThreadedPackage,
  persons: PersonsPart,
  touchedEntries: Set<string>,
): Promise<void> {
  if (persons.exists) {
    pkg.write(persons.path, persons.xml)
    touchedEntries.add(persons.path)
    return
  }
  pkg.add(persons.path, persons.xml)
  touchedEntries.add(persons.path)
  const hasRels = await pkg.has(WORKBOOK_RELS_PATH)
  const rels = hasRels
    ? await pkg.readText(WORKBOOK_RELS_PATH)
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const updated = appendPartRelationship(
    rels,
    `rId${maxRelationshipId(rels) + 1}`,
    PERSONS_REL_TYPE,
    'persons/person.xml',
  )
  if (hasRels) pkg.write(WORKBOOK_RELS_PATH, updated)
  else pkg.add(WORKBOOK_RELS_PATH, updated)
  touchedEntries.add(WORKBOOK_RELS_PATH)
  await ensureContentType(pkg, persons.path, PERSONS_CONTENT_TYPE, touchedEntries)
}

function replaceEntryText(raw: string, text: string): string {
  const element = childElements(raw)[0]!
  const body = childElements(element.inner).find((child) => localName(child.name) === 'text')
  const escaped = escapeXml(text)
  if (body)
    return raw.replace(
      body.xml,
      () => opening(body.xml).replace(/\/>$/, '>') + escaped + `</${body.name}>`,
    )
  return appendChild(raw, (ns) => `<${ns}text>${escaped}</${ns}text>`)
}

async function nextFreeThreadPath(pkg: ThreadedPackage): Promise<string> {
  for (let index = 1; index < 10_000; index += 1) {
    const candidate = `xl/threadedComments/threadedComment${index}.xml`
    if (!(await pkg.has(candidate))) return candidate
  }
  throw new Error('No free part name for the threaded comments part.')
}

export interface ThreadedSyncResult {
  /// Legacy entries to emit for threaded cells (keyed by cell reference);
  /// a note missing here is a plain legacy note.
  readonly legacy: Map<string, LegacyCommentEntry>
  /// True when the part was removed and its rel / content type must go.
  readonly partRemoved: boolean
  readonly partPath: string | null
  /// Worksheet rels after the sync (a new thread part adds its rel).
  readonly relsXml: string
}

/// Applies the note set to the thread part. Structured notes (`thread`
/// set) are written as given — unchanged threads keep their XML and legacy
/// mirror verbatim; `thread: null` drops the cell's thread (convert to
/// note). Legacy-only notes keep the older contract: an edited text rewrites
/// the root and folds the replies away, a removed note drops the thread, and
/// a thread whose person is unknown falls back to a plain legacy note.
export async function syncThreadedComments(
  pkg: ThreadedPackage,
  worksheetPath: string,
  relsXml: string,
  notes: ReadonlyMap<string, ThreadedNote>,
  existingLegacy: ReadonlyMap<string, LegacyCommentEntry>,
  touchedEntries: Set<string>,
): Promise<ThreadedSyncResult> {
  let partPath = relatedPart(relsXml, worksheetPath, THREADED_COMMENTS_REL_TYPE)
  if (partPath !== null && !(await pkg.has(partPath))) partPath = null
  const structured = [...notes].filter(
    (entry): entry is [string, ThreadedNote & { thread: SheetThread }] =>
      entry[1].thread !== null && entry[1].thread !== undefined,
  )
  const none: ThreadedSyncResult = { legacy: new Map(), partRemoved: false, partPath, relsXml }
  if (partPath === null && structured.length === 0) return none

  const xml = partPath === null ? null : await pkg.readText(partPath)
  const threads = xml === null ? new Map<string, ThreadEntry[]>() : parseThreads(xml)
  const persons = await readPersons(pkg)
  let personsChanged = false
  const legacy = new Map<string, LegacyCommentEntry>()
  let updated =
    xml ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      `<ThreadedComments xmlns="${THREADED_NS}"></ThreadedComments>`
  const written = new Set<string>()
  const originalById = new Map([...threads.values()].flat().map((entry) => [entry.id, entry]))
  const ns = prefix(childElements(updated)[0]!.name)

  const writeThread = (ref: string, note: ThreadedNote, thread: SheetThread): string => {
    personsChanged = ensurePerson(persons, thread.personId, thread.author) || personsChanged
    for (const reply of thread.replies) {
      personsChanged = ensurePerson(persons, reply.personId, reply.author) || personsChanged
    }
    legacy.set(ref, {
      author: `tc=${thread.id}`,
      text: threadMirrorText(note.text, thread.replies),
    })
    written.add(ref)
    return (
      entryXml(
        ref,
        { ...thread, text: note.text },
        null,
        thread.done,
        ns,
        originalById.get(thread.id),
      ) +
      thread.replies
        .map((reply) =>
          entryXml(ref, reply, reply.parentId ?? thread.id, false, ns, originalById.get(reply.id)),
        )
        .join('')
    )
  }

  for (const [ref, entries] of threads) {
    const note = notes.get(ref)
    const root = entries.find((entry) => entry.parentId === null) ?? entries[0]!
    if (note === undefined || note.thread === null) {
      for (const entry of entries) updated = updated.replace(entry.raw, '')
      continue
    }
    const mirror = existingLegacy.get(ref)
    if (note.thread !== undefined) {
      if (sameThread(entries, note, note.thread)) {
        legacy.set(
          ref,
          mirror ?? {
            author: `tc=${root.id}`,
            text: threadMirrorText(note.text, note.thread.replies),
          },
        )
        written.add(ref)
        continue
      }
      // Replies go first: the rewritten block repeats unchanged reply XML.
      for (const entry of entries) {
        if (entry !== root) updated = updated.replace(entry.raw, '')
      }
      updated = updated.replace(root.raw, () => writeThread(ref, note, note.thread!))
      continue
    }
    // Callers that read the legacy part (CLI) hand the mirror text back.
    const untouched = note.text === threadDisplayText(entries) || note.text === mirror?.text
    if (untouched && mirror !== undefined) {
      legacy.set(ref, mirror)
      continue
    }
    if (!persons.ids.has(root.personId)) {
      for (const entry of entries) updated = updated.replace(entry.raw, '')
      continue
    }
    for (const entry of entries) {
      const replacement = entry === root ? replaceEntryText(entry.raw, note.text) : ''
      updated = updated.replace(entry.raw, () => replacement)
    }
    legacy.set(ref, { author: `tc=${root.id}`, text: threadedMirrorText(note.text) })
  }

  const additions = structured
    .filter(([ref]) => !written.has(ref))
    .map(([ref, note]) => writeThread(ref, note, note.thread))
    .join('')
  if (additions.length > 0) {
    updated = appendChild(updated, () => additions)
  }

  if (personsChanged) await savePersons(pkg, persons, touchedEntries)
  if (updated === xml) return { legacy, partRemoved: false, partPath, relsXml }
  if (!partChildren(updated, 'threadedComment').length) {
    if (partPath !== null) {
      pkg.remove(partPath)
      touchedEntries.add(partPath)
    }
    return { legacy, partRemoved: partPath !== null, partPath, relsXml }
  }
  if (partPath === null) {
    partPath = await nextFreeThreadPath(pkg)
    pkg.add(partPath, updated)
    relsXml = appendPartRelationship(
      relsXml,
      `rId${maxRelationshipId(relsXml) + 1}`,
      THREADED_COMMENTS_REL_TYPE,
      `../${partPath.replace(/^xl\//, '')}`,
    )
    await ensureContentType(pkg, partPath, THREADED_COMMENTS_CONTENT_TYPE, touchedEntries)
  } else {
    pkg.write(partPath, updated)
  }
  touchedEntries.add(partPath)
  return { legacy, partRemoved: false, partPath, relsXml }
}
