// Modified by TandemFolio contributors for the mounted PDF editor. See docs/migration/provenance.md.
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRadioGroup,
  PDFRef,
  PDFSignature,
  PDFString,
  TextAlignment,
  degrees,
  rgb,
  type PDFPage,
} from 'pdf-lib'
import type { FormFieldInput, FormWidgetEditInput } from '../shared/ipc'

const FIELD_BORDER = rgb(0.45, 0.45, 0.45)
const FIELD_BORDER_WIDTH = 1

/** The box pdf-lib's addToPage pads by the border and rotates about (x, y), chosen so the final /Rect equals `rect` on a page rotated by `rot`. */
function widgetBox(
  rect: FormFieldInput['rect'],
  rot: number,
): { x: number; y: number; width: number; height: number } {
  const x1 = Math.min(rect[0], rect[2])
  const y1 = Math.min(rect[1], rect[3])
  const w = Math.abs(rect[2] - rect[0])
  const h = Math.abs(rect[3] - rect[1])
  const bw = FIELD_BORDER_WIDTH
  const b = bw / 2
  switch (((rot % 360) + 360) % 360) {
    case 90:
      return { x: x1 + w - b, y: y1 + b, width: h - bw, height: w - bw }
    case 180:
      return { x: x1 + w - b, y: y1 + h - b, width: w - bw, height: h - bw }
    case 270:
      return { x: x1 + b, y: y1 + h - b, width: h - bw, height: w - bw }
    default:
      return { x: x1 + b, y: y1 + b, width: w - bw, height: h - bw }
  }
}

function addSignatureField(pdfDoc: PDFDocument, page: PDFPage, f: FormFieldInput): void {
  const form = pdfDoc.getForm()
  const rect = [
    Math.min(f.rect[0], f.rect[2]),
    Math.min(f.rect[1], f.rect[3]),
    Math.max(f.rect[0], f.rect[2]),
    Math.max(f.rect[1], f.rect[3]),
  ]
  const dict = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: 'Widget',
    FT: 'Sig',
    T: PDFHexString.fromText(f.name),
    Ff: (f.required ? 2 : 0) | (f.readOnly ? 1 : 0),
    F: 4,
    Rect: rect,
    P: page.ref,
    MK: { BC: [0.45, 0.45, 0.45] },
  })
  const ref = pdfDoc.context.register(dict)
  form.acroForm.addField(ref)
  page.node.addAnnot(ref)
}

const ALIGNMENT = {
  left: TextAlignment.Left,
  center: TextAlignment.Center,
  right: TextAlignment.Right,
} as const

/** Acrobat's AFDate_* viewer scripts: format on display, validate on keystroke (what WPS/Acrobat write for date fields) */
function installDateActions(pdfDoc: PDFDocument, widget: PDFDict, format: string): void {
  if (!['yyyy-mm-dd', 'mm/dd/yyyy', 'dd/mm/yyyy', 'yyyy/mm/dd'].includes(format))
    throw new Error('Unsupported PDF date format.')
  const fmt = format
  const js = (code: string) => pdfDoc.context.obj({ S: 'JavaScript', JS: PDFString.of(code) })
  widget.set(
    PDFName.of('AA'),
    pdfDoc.context.obj({
      F: js(`AFDate_FormatEx("${fmt}");`),
      K: js(`AFDate_KeystrokeEx("${fmt}");`),
    }),
  )
}

/** Create the authored AcroForm fields as real widgets; pages are addressed by index after rotations. */
export function applyFormFields(pdfDoc: PDFDocument, fields: FormFieldInput[]): void {
  const form = pdfDoc.getForm()
  const pages = pdfDoc.getPages()
  for (const f of fields) {
    const page = pages[f.pageIndex]
    if (!page) throw new Error('Unknown PDF form page.')
    const existing = f.name ? form.getFieldMaybe(f.name) : undefined
    if (!f.name || (existing && !(f.kind === 'radio' && existing instanceof PDFRadioGroup))) {
      throw new Error(`A form field named "${f.name}" already exists`)
    }
    if (!existing && form.getFields().some((x) => x.getName().startsWith(`${f.name}.`))) {
      throw new Error(`A form field group named "${f.name}" already exists`)
    }
    if (f.kind === 'signature') {
      addSignatureField(pdfDoc, page, f)
      continue
    }
    const rot = page.getRotation().angle
    const box = widgetBox(f.rect, rot)
    const common = {
      ...box,
      borderWidth: FIELD_BORDER_WIDTH,
      borderColor: FIELD_BORDER,
      backgroundColor: undefined,
      rotate: degrees(rot),
    }
    if (f.kind === 'checkbox') {
      const cb = form.createCheckBox(f.name)
      if (f.required) cb.enableRequired()
      if (f.readOnly) cb.enableReadOnly()
      cb.addToPage(page, common)
      if (f.checked) cb.check()
      continue
    }
    if (f.kind === 'radio') {
      const group = existing instanceof PDFRadioGroup ? existing : form.createRadioGroup(f.name)
      if (f.required) group.enableRequired()
      if (f.readOnly) group.enableReadOnly()
      const option = f.exportValue || `option_${group.getOptions().length + 1}`
      if (group.getOptions().includes(option)) throw new Error('Duplicate radio option: ' + option)
      group.addOptionToPage(option, page, common)
      if (f.checked) group.select(option)
      continue
    }
    if (f.kind === 'choice') {
      const dd = form.createDropdown(f.name)
      if (f.required) dd.enableRequired()
      if (f.readOnly) dd.enableReadOnly()
      const options = (f.options ?? []).map((o) => o.trim()).filter(Boolean)
      dd.addOptions(options)
      dd.addToPage(page, common)
      if (f.value && options.includes(f.value)) dd.select(f.value)
      continue
    }
    const tf = form.createTextField(f.name)
    if (f.required) tf.enableRequired()
    if (f.readOnly) tf.enableReadOnly()
    if (f.multiLine) tf.enableMultiline()
    if (f.maxLen && f.maxLen > 0) tf.setMaxLength(Math.floor(f.maxLen))
    tf.setAlignment(ALIGNMENT[f.textAlignment ?? 'left'])
    tf.addToPage(page, common)
    // Value and size after placement: addToPage draws the appearance eagerly with Helvetica, which
    // throws on non-WinAnsi text; set afterwards they only mark the field dirty for refreshFieldAppearances
    if (f.value) tf.setText(f.value)
    if (f.fontSize && f.fontSize > 0) tf.setFontSize(f.fontSize)
    if (f.dateFormat) {
      // pdf-lib keeps field and widget as separate objects; viewers look for /AA on either
      installDateActions(pdfDoc, tf.acroField.dict, f.dateFormat)
      const widget = tf.acroField.getWidgets().at(-1)
      if (widget) installDateActions(pdfDoc, widget.dict, f.dateFormat)
    }
  }
}

/** pdf.js widget ids are the annotation's object ref: "12R" or "12R3" */
function widgetRef(id: string): PDFRef | null {
  const m = /^(\d+)R(\d*)$/.exec(id)
  return m ? PDFRef.of(Number(m[1]), m[2] ? Number(m[2]) : 0) : null
}

function detachAnnot(pdfDoc: PDFDocument, ref: PDFRef): void {
  for (const page of pdfDoc.getPages()) {
    const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
    if (!annots) continue
    for (let i = annots.size() - 1; i >= 0; i--) {
      if (annots.get(i) === ref) annots.remove(i)
    }
  }
}

/** Move, re-flag or remove widgets that already exist in the file (Form Design on a saved form). */
export function applyFormWidgetEdits(pdfDoc: PDFDocument, edits: FormWidgetEditInput[]): void {
  const form = pdfDoc.getForm()
  for (const e of edits) {
    const field = form.getFieldMaybe(e.fieldName)
    const widgets = field?.acroField.getWidgets() ?? []
    const ref = widgetRef(e.widgetId)
    const byRef = ref ? pdfDoc.context.lookupMaybe(ref, PDFDict) : undefined
    // PDFium may renumber objects within this save. Recover only a unique widget with
    // the same field name, original page and original bounds.
    const page = pdfDoc.getPages()[e.pageIndex]
    const candidates = widgets
      .map((widget, index) => ({ widget, index }))
      .filter(({ widget }) => {
        if (widget.P() && widget.P() !== page?.ref) return false
        const r = widget.getRectangle()
        const box = [r.x, r.y, r.x + r.width, r.y + r.height]
        return box.every((v, i) => Math.abs(v - e.originalRect[i]!) < 0.05)
      })
    const match =
      candidates.find(({ widget }) => widget.dict === byRef) ??
      (candidates.length === 1 ? candidates[0] : undefined)
    if (!field || !match) throw new Error('The saved PDF widget has changed: ' + e.fieldName)
    if (field instanceof PDFSignature && field.acroField.dict.has(PDFName.of('V')))
      throw new Error('A signed widget cannot be edited.')
    const idx = match.index
    const dict = widgets[idx]!.dict
    const kids = field.acroField.Kids()
    const annotRef = kids && kids.size() > 0 ? (kids.get(idx) as PDFRef) : field.ref
    if (e.remove) {
      if (widgets.length <= 1) {
        form.removeField(field)
      } else {
        if (field instanceof PDFRadioGroup) {
          if (field.acroField.getValue() === widgets[idx]!.getOnValue()) field.clear()
          field.acroField.removeExportValue(idx)
        }
        field.acroField.removeWidget(idx)
        detachAnnot(pdfDoc, annotRef)
      }
      continue
    }
    if (e.rect) {
      const r = [
        Math.min(e.rect[0], e.rect[2]),
        Math.min(e.rect[1], e.rect[3]),
        Math.max(e.rect[0], e.rect[2]),
        Math.max(e.rect[1], e.rect[3]),
      ]
      dict.set(PDFName.of('Rect'), pdfDoc.context.obj(r))
      // A resized appearance stream would be stretched into the new box; regenerate it on save
      if (!(field instanceof PDFSignature)) {
        ;(field as unknown as { markAsDirty(): void }).markAsDirty()
      }
    }
    if (e.readOnly !== undefined) {
      if (e.readOnly) field.enableReadOnly()
      else field.disableReadOnly()
    }
    if (e.required !== undefined) {
      if (e.required) field.enableRequired()
      else field.disableRequired()
    }
  }
}
