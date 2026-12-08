// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { describe, expect, it } from 'vitest'
import { arrangeFormFields } from '../src/renderer/form-arrange'
import type { DesignField } from '../src/renderer/FormDesignLayer'
import { pdfRectToCss } from '../src/renderer/annotations'

const geom = { pw: 400, ph: 600, rot: 90, x0: 10, y0: 20, userUnit: 2 }
function widget(id: string, rect: DesignField['rect'], pageIndex = 0): DesignField {
  return { id, name: id, kind: 'text', pageIndex, rect, required: false, existing: true }
}
describe('form arrangement on the displayed page', () => {
  it('distributes visible gaps on a rotated, cropped page and leaves other pages alone', () => {
    const fields = [
      widget('a', [30, 40, 60, 60]),
      widget('b', [30, 80, 60, 110]),
      widget('c', [30, 210, 60, 235]),
      widget('d', [30, 80, 60, 110], 1),
    ]
    const edits = arrangeFormFields(fields, 'distributeH', () => geom)
    expect(edits.map((e) => e.id)).toEqual(['b'])
    const boxes = fields
      .slice(0, 3)
      .map((f) => pdfRectToCss(geom, edits.find((e) => e.id === f.id)?.changes.rect ?? f.rect, 1))
    expect(boxes[1]!.left - boxes[0]!.left - boxes[0]!.width).toBeCloseTo(
      boxes[2]!.left - boxes[1]!.left - boxes[1]!.width,
    )
  })
})

import { duplicateFormFields, projectFormDesign } from '../src/renderer/form-design'

it('duplicates selected radio options as a separate group, retaining their option values and initial selection', () => {
  const design = projectFormDesign(null, {
    fields: ['yes', 'no'].map((value, i) => ({
      id: value,
      input: {
        name: 'answer',
        kind: 'radio',
        exportValue: value,
        checked: i === 0,
        pageIndex: 0,
        rect: [30, 40 + i * 40, 60, 60 + i * 40],
      },
    })),
    widgets: [],
  })
  const copies = duplicateFormFields([...design.fields.values()], design.catalog, () => geom)
  expect(copies.map((f) => [f.name, f.exportValue, f.checked])).toEqual([
    ['answer_1', 'yes', true],
    ['answer_1', 'no', false],
  ])
  expect(copies[0]!.rect).not.toEqual(design.fields.get('yes')!.rect)
})
