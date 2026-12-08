// Modified by TandemFolio contributors.
import { describe, expect, it } from 'vitest'
import { computePlayOrder } from '../src/renderer/slideshow-utils'
import { currentAfterHistory } from '../src/renderer/history-selection'

describe('slide navigation', () => {
  it('plays only a valid start slide', () => {
    expect(computePlayOrder([], 0)).toEqual([])
    expect(computePlayOrder([{}, {}], 5)).toEqual([])
    expect(computePlayOrder([{}, {}], -1)).toEqual([])
    expect(computePlayOrder([{}, {}], 1)).toEqual([0, 1])
  })

  it('keeps the selected part across an undo or redo that reorders the deck', () => {
    const initial = ['A', 'B', 'C'].map((path) => ({ path }))
    const moved = [initial[0]!, initial[2]!, initial[1]!]
    expect(currentAfterHistory(initial, 2, 'B')).toBe(1)
    expect(currentAfterHistory(moved, 1, 'B')).toBe(2)
    expect(currentAfterHistory(initial.slice(0, 2), 2, 'C')).toBe(1)
    expect(currentAfterHistory([], 2)).toBe(0)
    expect(currentAfterHistory(initial, -2)).toBe(0)
  })
})
