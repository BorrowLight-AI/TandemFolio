/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import { buildNoteThreads, parsePdfDate, findThreadRoot, flattenThread, savedNoteKey } from '../src/renderer/note-threads'
import type { SavedNoteAnnot } from '../src/renderer/note-threads'

const saved = (overrides: Partial<SavedNoteAnnot>): SavedNoteAnnot => ({
  pageIndex: 0,
  objNum: 1,
  type: 'note',
  rect: [100, 682, 120, 700],
  color: [1, 0.78, 0.13],
  author: 'Alice',
  contents: 'Root',
  timeMs: 1_000,
  inReplyTo: null,
  ...overrides,
})

describe('PDF comment thread projection', () => {
  it('orders saved replies by creation time under their root', () => {
    const threads = buildNoteThreads(
      [
        saved({ objNum: 1 }),
        saved({ objNum: 3, contents: 'Late', inReplyTo: 1, timeMs: 3_000 }),
        saved({ objNum: 2, contents: 'Early', inReplyTo: 1, timeMs: 2_000 }),
      ],
      [],
    )

    expect(threads).toHaveLength(1)
    expect(threads[0]!.replies.map((reply) => reply.contents)).toEqual(['Early', 'Late'])
  })
})

it('rejects a day the month does not have instead of rolling it into the next month', () => {
    // D:20240231000000 used to normalise to 2024-03-02, dating the note two days late
    expect(parsePdfDate('D:20240231000000')).toBeNull()
    expect(parsePdfDate('D:20240431000000')).toBeNull() // April has 30
    expect(parsePdfDate('D:20230229000000')).toBeNull() // 2023 is not a leap year
    expect(parsePdfDate('D:20240131Z')).toBe(Date.UTC(2024, 0, 31))
    expect(parsePdfDate('D:20240229Z')).toBe(Date.UTC(2024, 1, 29))
  })

it('handles a deeply nested reply chain without overflowing the stack', () => {
    // Chromium's renderer stack is far smaller than Node's, so a chain that
    // merely loads would throw a RangeError mid-render and unmount the margin.
    const DEPTH = 20_000
    const notes: SavedNoteAnnot[] = []
    for (let i = 1; i <= DEPTH; i++) {
      notes.push(
        saved({
          objNum: i,
          contents: `note ${i}`,
          timeMs: i,
          inReplyTo: i === 1 ? null : i - 1,
        }),
      )
    }

    const roots = buildNoteThreads(notes, [])
    const flat = flattenThread(roots[0]!)

    expect(flat).toHaveLength(DEPTH)
    expect(flat[DEPTH - 1]!.depth).toBe(DEPTH - 1)
    expect(findThreadRoot(roots, savedNoteKey(DEPTH))).toBe(roots[0])
  })
