import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFRef,
  PDFString,
} from 'pdf-lib'
import { applyBookmarkEdit } from '../shared/bookmark-edits'
import type { BookmarkEdit } from '../shared/ipc'

type Entry = {
  ref: PDFRef
  dict: PDFDict
  title: string
  originalTitle: string
  items: Entry[]
  open: boolean
}

const key = PDFName.of

/** Retain each original item dictionary, including arbitrary destination, action and style fields. */
export function applyBookmarkEdits(
  document: PDFDocument,
  edits: readonly BookmarkEdit[],
  deletedPages: readonly number[] = [],
): void {
  if (!edits.length) return
  const { context, catalog } = document
  const existing = catalog.get(key('Outlines'))
  const root = existing ? context.lookup(existing, PDFDict) : context.obj({ Type: 'Outlines' })
  const rootRef = existing instanceof PDFRef ? existing : context.register(root)
  const visited = new Set<PDFRef>()
  function readItems(parent: PDFDict, depth: number): Entry[] {
    const items: Entry[] = []
    for (let ref = parent.get(key('First')); ref;) {
      if (!(ref instanceof PDFRef) || visited.has(ref) || depth > 64)
        throw new Error('This outline cannot be edited without losing its structure.')
      visited.add(ref)
      const dict = context.lookup(ref, PDFDict)
      const titleValue = dict.lookup(key('Title'))
      if (!(titleValue instanceof PDFString || titleValue instanceof PDFHexString))
        throw new Error('A bookmark has no readable title.')
      const title = titleValue.decodeText()
      items.push({
        ref,
        dict,
        title,
        originalTitle: title,
        items: readItems(dict, depth + 1),
        open: (dict.lookupMaybe(key('Count'), PDFNumber)?.asNumber() ?? 0) >= 0,
      })
      ref = dict.get(key('Next'))
    }
    return items
  }
  const pages = document.getPages()
  let tree = readItems(root, 0)
  for (const edit of edits) {
    tree = applyBookmarkEdit(tree, edit, (title, index) => {
      const page = pages[index]
      if (!page) throw new Error('The bookmark page does not exist.')
      const dict = context.obj({ Title: PDFHexString.fromText(title), Dest: [page.ref, 'Fit'] })
      return {
        dict,
        ref: context.register(dict),
        title,
        originalTitle: title,
        items: [],
        open: true,
      }
    })
  }

  const removed = new Set(deletedPages.map((i) => pages[i]?.ref))
  function survives({ dict }: Entry) {
    if (!removed.size) return true
    const action = dict.lookupMaybe(key('A'), PDFDict)
    const dest =
      dict.lookup(key('Dest')) ??
      (action?.get(key('S')) === key('GoTo') ? action.lookup(key('D')) : undefined)
    const page = dest instanceof PDFArray ? dest.get(0) : undefined
    return !(page instanceof PDFRef && removed.has(page))
  }
  function setLink(parent: PDFDict, name: string, ref?: PDFRef) {
    if (ref) parent.set(key(name), ref)
    else parent.delete(key(name))
  }
  function linkItems(parent: PDFDict, parentRef: PDFRef, nodes: Entry[], open: boolean): number {
    const kept = nodes.filter(survives)
    setLink(parent, 'First', kept[0]?.ref)
    setLink(parent, 'Last', kept.at(-1)?.ref)
    let count = kept.length
    kept.forEach((entry, index) => {
      const { dict, ref, title } = entry
      if (title !== entry.originalTitle) dict.set(key('Title'), PDFHexString.fromText(title))
      dict.set(key('Parent'), parentRef)
      setLink(dict, 'Prev', kept[index - 1]?.ref)
      setLink(dict, 'Next', kept[index + 1]?.ref)
      const visibleChildren = linkItems(dict, ref, entry.items, entry.open)
      if (entry.open) count += visibleChildren
    })
    if (count) parent.set(key('Count'), PDFNumber.of(open ? count : -count))
    else parent.delete(key('Count'))
    return count
  }
  if (linkItems(root, rootRef, tree, true)) catalog.set(key('Outlines'), rootRef)
  else catalog.delete(key('Outlines'))
}
