// Modified by TandemFolio contributors from the GenOffice community embedded-files writer.
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFStream,
  PDFString,
} from 'pdf-lib'
import type { PDFObject } from 'pdf-lib'
import type { PdfAttachmentEdit } from '../shared/ipc'

type AttachmentAdd = Extract<PdfAttachmentEdit, { kind: 'add' }>
type NameString = PDFString | PDFHexString
type Slot = { key: NameString; existing: PDFObject } | { key: NameString; added: AttachmentAdd }

function flatEntries(doc: PDFDocument, tree: PDFDict): Map<string, Slot> {
  if (tree.has(PDFName.of('Kids')))
    throw new Error('Editing a hierarchical PDF attachment tree is unsupported.')
  const array = tree.lookupMaybe(PDFName.of('Names'), PDFArray)
  const slots = new Map<string, Slot>()
  for (let i = 0; array && i < array.size(); i += 2) {
    const key = doc.context.lookup(array.get(i))
    const existing = array.get(i + 1)
    if (
      !(key instanceof PDFHexString || key instanceof PDFString) ||
      !existing ||
      slots.has(key.decodeText())
    ) {
      throw new Error('The PDF attachment tree has a missing or ambiguous entry.')
    }
    slots.set(key.decodeText(), { key, existing })
  }
  return slots
}

/** Inspect native metadata without inflating embedded payloads. PDF.js can still read nested trees. */
export async function inspectAttachmentStorage(bytes: Uint8Array) {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false })
  const tree = doc.catalog
    .lookupMaybe(PDFName.of('Names'), PDFDict)
    ?.lookupMaybe(PDFName.of('EmbeddedFiles'), PDFDict)
  const sizes = new Map<string, number>()
  if (tree) {
    for (const [name, entry] of flatEntries(doc, tree)) {
      if (!('existing' in entry)) continue
      const spec = doc.context.lookupMaybe(entry.existing, PDFDict)
      const ef = spec?.lookupMaybe(PDFName.of('EF'), PDFDict)
      const stream = ef?.lookup(PDFName.of('UF')) ?? ef?.lookup(PDFName.of('F'))
      if (!(stream instanceof PDFStream)) continue
      const size = stream.dict
        .lookupMaybe(PDFName.of('Params'), PDFDict)
        ?.lookupMaybe(PDFName.of('Size'), PDFNumber)
        ?.asNumber()
      if (size !== undefined && Number.isSafeInteger(size) && size >= 0) sizes.set(name, size)
    }
  }
  return sizes
}

function compareKeys(a: NameString, b: NameString): number {
  const left = a.asBytes(),
    right = b.asBytes()
  for (let i = 0; i < Math.min(left.length, right.length); i++) {
    if (left[i] !== right[i]) return left[i]! - right[i]!
  }
  return left.length - right.length
}

function newFileSpec(doc: PDFDocument, key: NameString, file: AttachmentAdd) {
  const ctx = doc.context
  const content = ctx.register(
    ctx.stream(file.data, {
      Type: 'EmbeddedFile',
      Subtype: 'application/octet-stream',
      Params: { Size: file.data.byteLength },
    }),
  )
  return ctx.register(
    ctx.obj({
      Type: 'Filespec',
      F: key,
      UF: key,
      EF: { F: content, UF: content },
      ...(file.description ? { Desc: PDFHexString.fromText(file.description) } : {}),
    }),
  )
}

/** Edit the catalog's flat embedded-files name tree, retaining other name trees and existing file specs. */
export function applyAttachmentEdits(doc: PDFDocument, edits: readonly PdfAttachmentEdit[]): void {
  if (!edits.length) return
  const ctx = doc.context
  const namesKey = PDFName.of('Names')
  const filesKey = PDFName.of('EmbeddedFiles')
  const names = doc.catalog.lookupMaybe(namesKey, PDFDict) ?? ctx.obj({})
  const tree = names.lookupMaybe(filesKey, PDFDict) ?? ctx.obj({})
  const slots = flatEntries(doc, tree)
  const removedSpecs = new Set<PDFObject>()
  for (const edit of edits) {
    if (edit.kind === 'remove') {
      const slot = slots.get(edit.name)
      if (slot && 'existing' in slot) removedSpecs.add(slot.existing)
      if (!slots.delete(edit.name)) throw new Error('Attachment not found: ' + edit.name)
    } else {
      if (slots.has(edit.name)) throw new Error('Attachment name already used: ' + edit.name)
      slots.set(edit.name, { key: PDFHexString.fromText(edit.name), added: edit })
    }
  }
  const entries = ctx.obj([])
  for (const slot of [...slots.values()].sort((a, b) => compareKeys(a.key, b.key))) {
    entries.push(slot.key)
    entries.push('existing' in slot ? slot.existing : newFileSpec(doc, slot.key, slot.added))
    if ('existing' in slot) removedSpecs.delete(slot.existing)
  }
  const associations = doc.catalog.lookupMaybe(PDFName.of('AF'), PDFArray)
  if (associations && removedSpecs.size) {
    for (let i = associations.size() - 1; i >= 0; i--) {
      if (removedSpecs.has(associations.get(i))) associations.remove(i)
    }
    if (!associations.size()) doc.catalog.delete(PDFName.of('AF'))
  }
  tree.set(namesKey, entries)
  tree.delete(PDFName.of('Limits'))
  if (!names.has(filesKey)) names.set(filesKey, ctx.register(tree))
  if (!doc.catalog.has(namesKey)) doc.catalog.set(namesKey, ctx.register(names))
}
