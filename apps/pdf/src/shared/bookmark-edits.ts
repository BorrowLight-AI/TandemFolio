import type { BookmarkEdit } from './ipc'

/** A zero-based sibling path addresses an item in the currently displayed outline. */
export interface BookmarkNode<T> {
  title: string
  items?: T[]
}

export function applyBookmarkEdit<T extends BookmarkNode<T>>(
  nodes: T[],
  edit: BookmarkEdit,
  create: (title: string, page: number) => T,
): T[] {
  if (edit.kind !== 'delete' && (!edit.title.trim() || edit.title.length > 4096))
    throw new Error('A bookmark needs a title of at most 4096 characters.')
  if (edit.kind === 'add') return [...nodes, create(edit.title, edit.pageIndex)]
  if (!edit.path.length || edit.path.length > 64) throw new Error('Invalid bookmark path.')
  const modify = (siblings: T[], depth: number): T[] => {
    const index = edit.path[depth]!
    const node = siblings[index]
    if (!Number.isInteger(index) || !node) throw new Error('Bookmark no longer exists.')
    const next = [...siblings]
    if (depth + 1 !== edit.path.length) {
      next[index] = { ...node, items: modify(node.items ?? [], depth + 1) }
    } else {
      if (edit.expectedTitle !== undefined && node.title !== edit.expectedTitle)
        throw new Error('The bookmark title has changed.')
      if (edit.kind === 'delete') next.splice(index, 1)
      else next[index] = { ...node, title: edit.title }
    }
    return next
  }
  return modify(nodes, 0)
}

/** Keep only edits queued after the saved snapshot and readdress their page targets. */
export function remainingBookmarkEdits(
  edits: readonly BookmarkEdit[],
  saved: readonly BookmarkEdit[],
  pages: ReadonlyMap<number, number>,
): BookmarkEdit[] {
  const written = new Set(saved)
  return edits.flatMap((edit): BookmarkEdit[] => {
    if (written.has(edit)) return []
    if (edit.kind !== 'add') return [edit]
    const pageIndex = pages.get(edit.pageIndex)
    return pageIndex === undefined ? [] : [{ ...edit, pageIndex }]
  })
}
