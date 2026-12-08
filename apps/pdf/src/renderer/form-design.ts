// Modified by TandemFolio contributors for designing widgets through the mounted PDF editor.
import type { FormFieldInput, FormWidgetEditInput } from '../shared/ipc'
import type { FormDesignState, LocalFormField } from './edit-state'
import {
  catalogForFormPages,
  widgetsFromAnnotations,
  type FormCatalog,
  type FormWidget,
} from './form-catalog'
import { geomDispSize, pdfRectToCss, type PageGeom } from './annotations'
import { boxToRect, clampBox, designWidgetId, DATE_FORMATS, widgetDesignId, type DesignField } from './FormDesignLayer'

export const emptyFormDesign: FormDesignState = { fields: [], widgets: [] }
export type FieldChanges = Partial<Omit<FormFieldInput, 'kind' | 'pageIndex'>>
export type DesignChange = { id: string; changes: FieldChanges } | { id: string; remove: true }

function pendingWidget({ id, input: f }: LocalFormField): FormWidget {
  const widget = widgetsFromAnnotations(
    [
      {
        id,
        subtype: 'Widget',
        fieldType: { text: 'Tx', checkbox: 'Btn', radio: 'Btn', choice: 'Ch', signature: 'Sig' }[
          f.kind
        ],
        fieldName: f.name,
        rect: f.rect,
        required: f.required,
        readOnly: f.readOnly,
        multiLine: f.multiLine,
        maxLen: f.maxLen,
        textAlignment: ['left', 'center', 'right'].indexOf(f.textAlignment ?? 'left'),
        checkBox: f.kind === 'checkbox',
        radioButton: f.kind === 'radio',
        buttonValue: f.exportValue,
        fieldValue:
          f.kind === 'checkbox'
            ? f.checked
              ? 'Yes'
              : 'Off'
            : f.kind === 'radio'
              ? f.checked
                ? f.exportValue
                : 'Off'
              : f.value,
        exportValue: f.kind === 'checkbox' ? 'Yes' : undefined,
        options: f.options?.map((option) => ({ exportValue: option, displayValue: option })),
      },
    ],
    f.pageIndex,
  )[0]!
  return { ...widget, dateFormat: f.dateFormat }
}

export function projectFormDesign(base: FormCatalog | null, state: FormDesignState) {
  const fields = new Map<string, DesignField>()
  const byPage = new Map<number, FormWidget[]>()
  const edits = new Map(state.widgets.map((edit) => [edit.widgetId, edit]))
  const flags = new Map<string, Pick<FormWidgetEditInput, 'required' | 'readOnly'>>()
  const radioSelections = new Map<string, string>()
  for (const { input } of state.fields) {
    if (input.kind === 'radio' && input.checked && input.exportValue)
      radioSelections.set(input.name, input.exportValue)
  }
  for (const edit of state.widgets) {
    const prior = flags.get(edit.fieldName)
    flags.set(edit.fieldName, {
      required: edit.required ?? prior?.required,
      readOnly: edit.readOnly ?? prior?.readOnly,
    })
  }
  const append = (widget: FormWidget, pending?: LocalFormField) => {
    if (widget.kind === 'radio')
      widget = {
        ...widget,
        value:
          radioSelections.get(widget.fieldName) ??
          base?.fields.get(widget.fieldName)?.value ??
          widget.value,
      }
    const id = pending ? pending.id : widgetDesignId(widget.id)
    fields.set(id, {
      id,
      name: widget.fieldName,
      kind: widget.kind,
      pageIndex: widget.pageIndex,
      rect: widget.rect,
      required: widget.required,
      existing: !pending,
      pending,
    })
    let page = byPage.get(widget.pageIndex)
    if (!page) byPage.set(widget.pageIndex, (page = []))
    page.push(widget)
  }
  for (const w of base?.widgets ?? []) {
    const change = edits.get(w.id)
    if (change?.remove) continue
    const flag = flags.get(w.fieldName)
    append({
      ...w,
      rect: change?.rect ?? w.rect,
      required: flag?.required ?? w.required,
      readOnly: flag?.readOnly ?? w.readOnly,
    })
  }
  for (const f of state.fields) append(pendingWidget(f), f)
  return { fields, catalog: state === emptyFormDesign ? base : catalogForFormPages(byPage) }
}

export function validateField(
  field: FormFieldInput,
  catalog: FormCatalog | null,
  exceptId?: string,
) {
  if (
    !field.name.trim() ||
    field.name.trim() !== field.name ||
    /[./\\\u0000-\u001f]/u.test(field.name)
  )
    throw new Error('Choose a unique field name without dots or path separators.')
  const peers =
    catalog?.widgets.filter((w) => w.id !== exceptId && w.fieldName === field.name) ?? []
  if (
    peers.some((w) => w.kind !== 'radio' || field.kind !== 'radio') ||
    catalog?.widgets.some((w) => w.fieldName.startsWith(field.name + '.'))
  )
    throw new Error('The field name is already in use.')
  if (
    field.kind === 'radio' &&
    (!field.exportValue?.trim() || peers.some((w) => w.buttonValue === field.exportValue))
  )
    throw new Error('Choose a unique radio option within this group.')
  if (
    field.kind === 'choice' &&
    (new Set(field.options).size !== (field.options?.length ?? 0) ||
      field.options?.some((o) => !o.trim()) ||
      (field.value && !field.options?.includes(field.value)))
  )
    throw new Error('Choose distinct, nonempty options and a listed default value.')
  if (field.kind === 'text' && field.maxLen && (field.value?.length ?? 0) > field.maxLen)
    throw new Error('The default text exceeds the field length.')
  if (
    field.dateFormat &&
    (field.kind !== 'text' || !DATE_FORMATS.some((f) => f === field.dateFormat))
  )
    throw new Error('Unsupported PDF date format.')
  if (
    (field.kind !== 'text' &&
      [field.multiLine, field.maxLen, field.fontSize, field.textAlignment].some(
        (v) => v !== undefined,
      )) ||
    (field.options !== undefined && field.kind !== 'choice') ||
    (field.exportValue !== undefined && field.kind !== 'radio') ||
    (field.checked !== undefined && field.kind !== 'checkbox' && field.kind !== 'radio') ||
    (field.value !== undefined && field.kind !== 'text' && field.kind !== 'choice')
  )
    throw new Error('These properties do not apply to this field kind.')
}

/** After an in-place save, late independent widgets follow the pages that survived it. */
export function remainingFormDesign(
  current: FormDesignState,
  written: FormDesignState,
  pages: Map<number, number>,
  nextCatalog?: FormCatalog | null,
): FormDesignState {
  if (current === written) return emptyFormDesign
  const fields = current.fields.flatMap((f) => {
    const pageIndex = pages.get(f.input.pageIndex)
    return written.fields.includes(f) || pageIndex === undefined
      ? []
      : [{ ...f, input: { ...f.input, pageIndex } }]
  })
  const widgets = current.widgets.flatMap((w) => {
    const pageIndex = pages.get(w.pageIndex)
    if (written.widgets.includes(w) || pageIndex === undefined) return []
    const matches = nextCatalog?.widgets.filter(
      (item) =>
        item.fieldName === w.fieldName &&
        item.pageIndex === pageIndex &&
        item.rect.every((v, i) => Math.abs(v - w.originalRect[i]!) < 0.05),
    )
    const widgetId =
      matches?.find((item) => item.id === w.widgetId)?.id ??
      (matches?.length === 1 ? matches[0]!.id : w.widgetId)
    return [{ ...w, pageIndex, widgetId }]
  })
  return fields.length || widgets.length ? { fields, widgets } : emptyFormDesign
}


export function duplicateFormFields(fields: DesignField[], catalog: FormCatalog | null, pageGeom: (index: number) => PageGeom): FormFieldInput[] {
  const taken = new Set(catalog?.fields.keys())
  const radioNames = new Map<string,string>()
  const saved = new Map(catalog?.widgets.map(w => [w.id,w]))
  return fields.map(field => {
    let original = field.pending?.input
    if (!original) {
      const w = saved.get(designWidgetId(field.id) ?? '')
      if (!w || w.signed || w.password || w.comb) throw new Error('This saved field cannot be duplicated.')
      original = { kind: w.kind, pageIndex: w.pageIndex, name: w.fieldName, rect: w.rect, required: w.required, readOnly: w.readOnly,
        ...(w.kind === 'text' ? { value: w.value, multiLine: w.multiLine, maxLen: w.maxLen ?? undefined,
          textAlignment: w.textAlignment, dateFormat: w.dateFormat ?? undefined } : {}),
        ...(w.kind === 'choice' ? { options: w.options.map(o => o.exportValue), value: w.value } : {}),
        ...(w.kind === 'checkbox' ? { checked: w.checked } : {}),
        ...(w.kind === 'radio' ? { exportValue: w.buttonValue, checked: w.value === w.buttonValue } : {}),
      }
    }
    let name = original.kind === 'radio' ? radioNames.get(original.name) : undefined
    if (!name) {
      const stem = original.name.replace(/[./\\]/g, '_').replace(/_\d+$/, '')
      let n = 1
      do { name = stem + '_' + n++ } while (taken.has(name) || [...taken].some(existing => existing.startsWith(name + '.')))
      taken.add(name)
      if (original.kind === 'radio') radioNames.set(original.name,name)
    }
    const geom = pageGeom(field.pageIndex)
    const size = geomDispSize(geom), box = pdfRectToCss(geom,field.rect,1)
    const rect = boxToRect(geom,clampBox({...box,left:box.left+12,top:box.top+12},size.width,size.height))
    return {...original, name, rect}
  })
}
