// TandemFolio browser adaptation of the community Markdown per-page image export.
import JSZip from 'jszip'
import { clonePrintContent, printStyles } from './printHtml'

const PAGE_WIDTH = (210 * 96) / 25.4
const PAGE_HEIGHT = (297 * 96) / 25.4
const TEXT_WIDTH = Math.floor((170 * 96) / 25.4)
const TEXT_HEIGHT = Math.floor((257 * 96) / 25.4)
// Integer CSS pixels keep every column on its page, including very long documents.
const STRIDE = Math.round(PAGE_WIDTH)
const MARGIN_X = (PAGE_WIDTH - TEXT_WIDTH) / 2
const MARGIN_Y = (PAGE_HEIGHT - TEXT_HEIGHT) / 2
// Standard PNG pHYs chunk: 7559 pixels per metre on both axes (192 DPI), with CRC.
const DENSITY = Uint8Array.of(
  0,
  0,
  0,
  9,
  112,
  72,
  89,
  115,
  0,
  0,
  29,
  135,
  0,
  0,
  29,
  135,
  1,
  143,
  229,
  241,
  101,
)

async function pagePng(canvas: HTMLCanvasElement): Promise<Uint8Array<ArrayBuffer>> {
  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob((result) => {
      if (result) resolve(result)
      else reject(new Error('The browser could not encode the page.'))
    }, 'image/png'),
  )
  const bytes = new Uint8Array(await blob.arrayBuffer())
  const view = new DataView(bytes.buffer)
  for (let pos = 8; pos + 12 <= bytes.length; pos += 12 + view.getUint32(pos)) {
    const type = view.getUint32(pos + 4)
    if (type === 0x70485973) {
      // pHYs
      bytes.set(DENSITY, pos)
      return bytes
    }
    if (type === 0x49444154) break // IDAT
  }
  const output = new Uint8Array(bytes.length + DENSITY.length)
  output.set(bytes.subarray(0, 33)) // immediately after IHDR
  output.set(DENSITY, 33)
  output.set(bytes.subarray(33), 33 + DENSITY.length)
  return output
}

/** Snapshot readable images already in the editor. An unavailable image keeps its alt text. */
async function preparePictures(source: HTMLElement, clone: HTMLElement): Promise<void> {
  const originals = source.querySelectorAll('img')
  await Promise.all(
    [...clone.querySelectorAll('img')].map(async (copy, i) => {
      const original = originals[i]!
      try {
        if (!original.complete && !original.src.startsWith('data:')) throw new Error('unloaded')
        await original.decode()
        if (!original.src.startsWith('data:')) {
          const bitmap = document.createElement('canvas')
          bitmap.width = original.naturalWidth
          bitmap.height = original.naturalHeight
          bitmap.getContext('2d')!.drawImage(original, 0, 0)
          copy.src = bitmap.toDataURL('image/png')
        }
        copy.removeAttribute('srcset')
        copy.removeAttribute('loading')
      } catch {
        copy.replaceWith(document.createTextNode(copy.alt ? '[' + copy.alt + ']' : ''))
      }
    }),
  )
}

/** Fragment a print copy of the mounted DOM, then rasterize one A4 viewport at a time. */
export async function exportMarkdownPngPages(editorRoot: HTMLElement) {
  const flow = clonePrintContent(editorRoot)
  const direction = getComputedStyle(editorRoot).direction
  const pictures = preparePictures(editorRoot, flow)
  flow.className = 'md-print-body'
  flow.removeAttribute('style')
  flow.removeAttribute('dir')
  if (direction === 'rtl') {
    for (const child of flow.children)
      if (!child.hasAttribute('dir')) child.setAttribute('dir', 'rtl')
  }
  const style = document.createElement('style')
  style.textContent =
    printStyles(Boolean(flow.querySelector('.katex')))
      .replace(/\bbody\s*\{/g, '.md-print-body {')
      .replace(/@media print/g, '@media all') +
    `.md-print-body{width:${TEXT_WIDTH}px;height:${TEXT_HEIGHT}px;column-width:${TEXT_WIDTH}px;column-gap:${STRIDE - TEXT_WIDTH}px;column-fill:auto;direction:ltr}
     .md-print-body img{max-height:${TEXT_HEIGHT}px;object-fit:contain}`
  const scratch = document.createElement('div')
  scratch.setAttribute('aria-hidden', 'true')
  scratch.inert = true
  scratch.style.cssText =
    'position:fixed;top:0;left:0;width:0;height:0;overflow:hidden;opacity:0;pointer-events:none'
  const shadow = scratch.attachShadow({ mode: 'closed' })
  shadow.append(style, flow)
  document.body.append(scratch)
  let pageCount: number, source: string
  try {
    await pictures
    await Promise.all([...flow.querySelectorAll('img')].map((img) => img.decode()))
    flow.getBoundingClientRect() // resolve fonts used by the print copy before measuring columns
    await document.fonts.ready
    pageCount = Math.max(1, Math.ceil((flow.scrollWidth - TEXT_WIDTH) / STRIDE) + 1)
    const width = Math.round(PAGE_WIDTH * 2),
      height = Math.round(PAGE_HEIGHT * 2)
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
    svg.setAttribute('width', String(width))
    svg.setAttribute('height', String(height))
    for (let page = 0; page < pageCount; page++) {
      const view = document.createElementNS(svg.namespaceURI, 'view')
      view.id = 'page-' + page
      view.setAttribute('viewBox', `${page * STRIDE} 0 ${PAGE_WIDTH} ${PAGE_HEIGHT}`)
      svg.append(view)
    }
    const content = document.createElementNS(svg.namespaceURI, 'foreignObject')
    content.setAttribute('x', String(MARGIN_X))
    content.setAttribute('y', String(MARGIN_Y))
    content.setAttribute('width', String(flow.scrollWidth))
    content.setAttribute('height', String(TEXT_HEIGHT))
    content.append(style, flow)
    svg.append(content)
    source =
      'data:image/svg+xml;charset=utf-8,' +
      encodeURIComponent(new XMLSerializer().serializeToString(svg))
  } finally {
    scratch.remove()
  }
  const zip = new JSZip()
  const canvas = document.createElement('canvas')
  canvas.width = Math.round(PAGE_WIDTH * 2)
  canvas.height = Math.round(PAGE_HEIGHT * 2)
  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('Canvas is unavailable.')
  try {
    for (let page = 0; page < pageCount; page++) {
      const image = new Image()
      image.src = source + '#page-' + page
      await image.decode()
      ctx.fillStyle = '#fff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      ctx.drawImage(image, 0, 0)
      const number = String(page + 1).padStart(Math.max(2, String(pageCount).length), '0')
      zip.file('page-' + number + '.png', await pagePng(canvas))
    }
    return { data: await zip.generateAsync({ type: 'arraybuffer' }), pageCount }
  } finally {
    canvas.width = canvas.height = 0
  }
}
