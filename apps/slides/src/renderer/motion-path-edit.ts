// Modified by TandemFolio contributors for mounted motion-path editing.
/**
 * A motion path as the canvas edits it: absolute M/L/C/Z commands in slide px, the
 * path's own 0,0 being where its object sits. The file keeps fractions of the slide.
 */
import type { PathCmd } from './edit-points'

interface Frame {
  /** the object's centre: the path's 0,0 (slide px) */
  x: number
  y: number
  /** slide size (px) */
  w: number
  h: number
}

/** Decode the M/L/C/Z subset without discarding unknown native commands or filling missing coordinates. */
export function parseMotionPath(path: string): PathCmd[] | null {
  const tokens = path.match(/[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|[^\s,]/gi) ?? []
  if (tokens.at(-1)?.toUpperCase() === 'E') tokens.pop()
  if (tokens[0]?.toUpperCase() !== 'M') return null
  const out: PathCmd[] = []
  let op: PathCmd['op'] = 'M'
  let relative = false
  let x = 0,
    y = 0,
    sx = 0,
    sy = 0
  for (let i = 0; i < tokens.length;) {
    const token = tokens[i]!
    if (/^[MLCZ]$/i.test(token)) {
      op = token.toUpperCase() as PathCmd['op']
      relative = token !== op
      i++
      if (op === 'Z') {
        out.push({ op, pts: [] })
        x = sx
        y = sy
        continue
      }
    } else if (op === 'Z') return null
    const count = op === 'C' ? 6 : 2
    if (i + count > tokens.length) return null
    const pts: number[] = []
    for (let j = 0; j < count; j++) {
      const n = Number(tokens[i++]) + (relative ? (j % 2 ? y : x) : 0)
      if (!Number.isFinite(n)) return null
      pts.push(n)
    }
    out.push({ op, pts })
    x = pts[count - 2]!
    y = pts[count - 1]!
    if (op === 'M') {
      sx = x
      sy = y
      op = 'L'
    }
  }
  return out.some((cmd) => cmd.op === 'L' || cmd.op === 'C') ? out : null
}

export function motionPathToPx(path: string, f: Frame): PathCmd[] | null {
  if (!(f.w > 0 && f.h > 0)) return null
  return (
    parseMotionPath(path)?.map(({ op, pts }) => ({
      op,
      pts: pts.map((n, i) => (i % 2 ? f.y + n * f.h : f.x + n * f.w)),
    })) ?? null
  )
}

const num = (v: number): string => String(Math.round(v * 100000) / 100000)

/** The path back in fractions of the slide, as the file keeps it. */
export function motionPathFromPx(cmds: readonly PathCmd[], f: Frame): string {
  return cmds
    .map((c) => {
      if (c.op === 'Z') return 'Z'
      const vals = c.pts.map((v, i) => num(i % 2 ? (v - f.y) / f.h : (v - f.x) / f.w))
      return `${c.op} ${vals.join(' ')}`
    })
    .join(' ')
}

export function moveMotionPath(cmds: readonly PathCmd[], dx: number, dy: number): PathCmd[] {
  return cmds.map((c) => ({ op: c.op, pts: c.pts.map((v, i) => v + (i % 2 ? dy : dx)) }))
}

/**
 * The path drawn on the slide for the effect the Animations tab is on. Edit Points belongs
 * to the effect it was turned on for: another effect's path is drawn plain.
 */
export function canvasMotionPathOf(
  anim: { sourceId: string; effect: string; motionPath?: string } | undefined,
  index: number,
  shown: boolean,
  editedIndex: number | null,
): { sourceId: string; path: string; editing: boolean } | null {
  if (
    !shown ||
    anim?.effect !== 'motionPath' ||
    !anim.motionPath ||
    !parseMotionPath(anim.motionPath)
  )
    return null
  return { sourceId: anim.sourceId, path: anim.motionPath, editing: editedIndex === index }
}

/** The direction of the arrows at each end of the path. */
export function motionPathEnds(cmds: readonly PathCmd[]): {
  start: { x: number; y: number; angle: number }
  end: { x: number; y: number; angle: number }
} | null {
  const pts: Array<[number, number]> = []
  let first: [number, number] | null = null
  for (const c of cmds) {
    if (c.op === 'Z') {
      if (first) pts.push(first)
      continue
    }
    for (let i = 0; i < c.pts.length; i += 2) pts.push([c.pts[i]!, c.pts[i + 1]!])
    if (c.op === 'M') first = [c.pts[0]!, c.pts[1]!]
  }
  if (pts.length < 2) return null
  const heading = (a: [number, number], from: number, step: number): number => {
    // the first point that is not on top of `a` gives the direction
    for (let i = from; i >= 0 && i < pts.length; i += step) {
      const b = pts[i]!
      if (Math.hypot(b[0] - a[0], b[1] - a[1]) > 1e-6) {
        return step > 0
          ? Math.atan2(b[1] - a[1], b[0] - a[0])
          : Math.atan2(a[1] - b[1], a[0] - b[0])
      }
    }
    return 0
  }
  const s = pts[0]!
  const e = pts[pts.length - 1]!
  return {
    start: { x: s[0], y: s[1], angle: heading(s, 1, 1) },
    end: { x: e[0], y: e[1], angle: heading(e, pts.length - 2, -1) },
  }
}
