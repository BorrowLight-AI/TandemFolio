// Modified by TandemFolio contributors from the GenOffice community measured Line writer.
import {
  PDFHexString,
  PDFName,
  PDFNumber,
  type PDFDocument,
  type PDFFont,
  type PDFPage,
} from 'pdf-lib'
import type { DrawingInput } from '../shared/ipc'

type MeasuredLine = Extract<DrawingInput, { kind: 'measure' }>

async function labelAppearance(
  doc: PDFDocument,
  font: PDFFont,
  label: string,
  size: number,
  color: number[],
) {
  const supported = font.getCharacterSet()
  if ([...label].every((character) => supported.includes(character.codePointAt(0)!))) {
    const width = font.widthOfTextAtSize(label, size)
    return {
      width,
      resources: { Font: { F1: font.ref } },
      paint: `BT /F1 ${size} Tf ${-width / 2} 0 Td ${font.encodeText(label)} Tj ET`,
    }
  }
  // Keep Unicode units visible even in readers without the editor's local fonts.
  const canvas = document.createElement('canvas')
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('The measurement label could not be rendered.')
  const pixels = 48
  ctx.font = pixels + 'px sans-serif'
  canvas.width = Math.ceil(ctx.measureText(label).width) + 4
  canvas.height = pixels * 1.5
  ctx.font = pixels + 'px sans-serif'
  ctx.fillStyle = `rgb(${color.map((v) => Math.round(v * 255)).join(' ')})`
  ctx.fillText(label, 2, pixels)
  const image = await doc.embedPng(canvas.toDataURL('image/png'))
  const width = (image.width * size) / pixels
  return {
    width,
    resources: { XObject: { Label: image.ref } },
    paint: `q ${width} 0 0 ${1.5 * size} ${-width / 2} ${-0.5 * size} cm /Label Do Q`,
  }
}

export async function addMeasuredLine(
  doc: PDFDocument,
  page: PDFPage,
  line: MeasuredLine,
  font: PDFFont,
) {
  const [x, y] = line.from,
    [x2, y2] = line.to
  const unit = page.node.lookupMaybe(PDFName.of('UserUnit'), PDFNumber)?.asNumber() || 1
  const size = 9 / unit
  const label = await labelAppearance(doc, font, line.label, size, line.color)
  let angle = Math.atan2(y2 - y, x2 - x)
  if (Math.abs(angle) > Math.PI / 2) angle += Math.PI
  const c = Math.cos(angle),
    s = Math.sin(angle)
  const mx = (x + x2) / 2 - (6 * s) / unit,
    my = (y + y2) / 2 + (6 * c) / unit
  const xs = [x, x2],
    ys = [y, y2]
  for (const along of [-label.width / 2, label.width / 2]) {
    for (const above of [-size / 2, size]) {
      xs.push(mx + c * along - s * above)
      ys.push(my + s * along + c * above)
    }
  }
  const pad = line.width / 2 + 1
  const rect = [
    Math.min(...xs) - pad,
    Math.min(...ys) - pad,
    Math.max(...xs) + pad,
    Math.max(...ys) + pad,
  ]
  const rgb = line.color.join(' ')
  const matrix = [c, s, -s, c, mx, my]
    .map((value) => PDFNumber.of(Number(value.toFixed(8))).toString())
    .join(' ')
  const ap = doc.context.stream(
    `${rgb} RG ${line.width} w ${x} ${y} m ${x2} ${y2} l S\nq ${rgb} rg ${matrix} cm ${label.paint} Q`,
    {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: rect,
      Resources: label.resources,
    },
  )
  page.node.addAnnot(
    doc.context.register(
      doc.context.obj({
        Type: 'Annot',
        Subtype: 'Line',
        Rect: rect,
        L: [...line.from, ...line.to],
        C: line.color,
        Contents: PDFHexString.fromText(line.label),
        F: 4,
        P: page.ref,
        BS: { W: line.width },
        AP: { N: doc.context.register(ap) },
      }),
    ),
  )
}
