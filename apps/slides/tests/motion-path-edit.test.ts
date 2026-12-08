// Modified by TandemFolio contributors for mounted motion-path editing.
import { describe, expect, it } from 'vitest'
import { canvasMotionPathOf, motionPathToPx } from '../src/renderer/motion-path-edit'
import { samplePathPoints } from '../src/renderer/animation-play'

const frame = { x: 200, y: 100, w: 1000, h: 500 }

describe('editing a native motion path', () => {
  it('previews the same relative curve endpoint and closing line shown on the canvas', () => {
    const path = 'M .1 .2 l .2 0 c 0 .1 .2 .1 .2 .3 z E'
    const points = samplePathPoints(path)
    expect(points[0]).toEqual({ x: 0.1, y: 0.2 })
    expect(points.at(-2)?.x).toBeCloseTo(0.5)
    expect(points.at(-2)?.y).toBeCloseTo(0.5)
    expect(points.at(-1)).toEqual(points[0])
    expect(motionPathToPx(path, frame)![2]!.pts.slice(-2)).toEqual([700, 350])
  })

  it('keeps unsupported or incomplete native paths out of vertex editing', () => {
    for (const path of [
      'M 0 0 A 1 1 0 0 1 .2 .3',
      'M 0 0 C .1 0 .2 .3',
      'M 0 0 L 0 .3 E L 0 1',
      'M 0 0 Z 1 2',
    ]) {
      const effect = { sourceId: 'rect', effect: 'motionPath', motionPath: path }
      expect(motionPathToPx(path, frame), path).toBeNull()
      expect(canvasMotionPathOf(effect, 0, true, 0), path).toBeNull()
    }
  })
})
