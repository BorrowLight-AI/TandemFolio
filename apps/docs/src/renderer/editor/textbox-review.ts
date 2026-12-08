// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import type { Run, TextboxDisplay, TrackedChangeRecord } from '@genoffice/docx-engine'

export interface TextboxReviewDecision {
  record: TrackedChangeRecord
  mode: 'accept' | 'reject'
}

export function reviewTextboxRuns(
  boxes: TextboxDisplay[] | null | undefined,
  { record, mode }: TextboxReviewDecision,
) {
  if (!boxes || !record.id) return boxes
  const key =
    record.tag === 'w:moveFrom' || record.kind === 'del'
      ? 'del'
      : record.tag === 'w:moveTo' || record.kind === 'ins'
        ? 'ins'
        : record.tag === 'w:rPrChange'
          ? 'rPrChange'
          : null
  if (!key) return boxes
  return boxes.map((box) => ({
    ...box,
    paras: box.paras.map((para) => ({
      ...para,
      runs: para.runs.flatMap((run) => {
        const info = run[key]
        if (!info || info.id !== record.id || (record.author && info.author !== record.author))
          return [run]
        if ((key === 'del' && mode === 'accept') || (key === 'ins' && mode === 'reject')) return []
        const next: Run = { ...run }
        if (key === 'rPrChange' && mode === 'reject') {
          for (const k of [
            'bold',
            'italic',
            'underline',
            'strike',
            'color',
            'sizeHalfPoints',
            'font',
            'fontAscii',
            'charSpacingTwips',
            'charScalePct',
            'highlight',
            'vertAlign',
            'styleId',
          ] as const)
            delete next[k]
          Object.assign(next, run.rPrChange?.old)
        }
        delete next[key]
        return [next]
      }),
    })),
  }))
}
