/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
/**
 * Incremental image loading: each decoded image is surfaced in small batches
 * instead of waiting for the whole deck (385 pictures used to render nothing
 * until the last one settled). Loaded/in-flight urls are tracked across calls
 * so re-collecting urls after an edit never reloads or discards progress.
 */
import type { RenderFill, RenderNode, RenderTextLayout } from '@genoffice/pptx-render'
import { metafileToDataUrl } from '@genoffice/docx-engine/metafile'

export type ApplyImages = (entries: ReadonlyArray<readonly [string, HTMLImageElement]>) => void

/** EMF/WMF data URLs: browsers cannot decode metafiles — rasterize to PNG first (keyed by the original url). */
const METAFILE_RE = /^data:(image\/x-(?:emf|wmf)|image\/(?:emf|wmf));base64,/

async function rasterizeMetafile(url: string): Promise<string | null> {
  const m = METAFILE_RE.exec(url)
  if (!m) return null
  const b64 = url.slice(url.indexOf(',') + 1)
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  const mime = m[1]!.includes('emf') ? 'image/x-emf' : 'image/x-wmf'
  return metafileToDataUrl(bytes, mime)
}

/** Collect only image resources used by this render tree. */
export function collectSlideImageUrls(
  nodes: readonly RenderNode[],
  urls: Set<string>,
  background?: RenderFill,
): void {
  const addFill = (fill?: RenderFill) => {
    if (fill?.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
  }
  const addText = (text?: RenderTextLayout) => {
    for (const line of text?.lines ?? [])
      for (const run of line.runs) if (run.image) urls.add(run.image)
  }
  addFill(background)
  for (const node of nodes) {
    if (node.type === 'picture' && node.dataUrl) urls.add(node.dataUrl)
    if (node.type === 'picture' || node.type === 'shape' || node.type === 'text') addFill(node.fill)
    if (node.type === 'shape' || node.type === 'text') {
      addFill(node.fillOverlay)
      addText(node.text)
    }
    if (node.type === 'chart') {
      addFill(node.bgFill)
      addFill(node.plotRect?.fill)
    }
    if (node.type === 'table') {
      addFill(node.bgFill)
      for (const cell of node.cells) {
        addFill(cell.fill)
        addText(cell.text)
      }
    }
    if (node.type === 'group') collectSlideImageUrls(node.children, urls)
  }
}

export async function decodeSlideImage(url: string): Promise<HTMLImageElement> {
  const src = METAFILE_RE.test(url) ? await rasterizeMetafile(url) : url
  if (!src) throw new Error('The selected image could not be decoded.')
  const image = new Image()
  image.src = src
  await image.decode()
  return image
}

export function createImageLoader(apply: ApplyImages, batchSize = 16, delayMs = 100) {
  const loaded = new Map<string, HTMLImageElement>()
  const loading = new Set<string>()
  const buf = new Map<string, HTMLImageElement>()
  let timer: ReturnType<typeof setTimeout> | null = null
  let disposed = false

  const flush = () => {
    if (timer) {
      clearTimeout(timer)
      timer = null
    }
    if (disposed || buf.size === 0) return
    const entries = [...buf]
    buf.clear()
    apply(entries)
  }

  return {
    load(urls: Iterable<string>) {
      for (const u of urls) {
        if (loaded.has(u) || loading.has(u)) continue
        loading.add(u)
        void decodeSlideImage(u)
          .then(
            (img) => {
              loaded.set(u, img)
              if (!disposed) buf.set(u, img)
            },
            () => {},
          )
          .finally(() => {
            loading.delete(u)
            if (buf.size >= batchSize || loading.size === 0) flush()
            else if (!timer && buf.size > 0) timer = setTimeout(flush, delayMs)
          })
      }
    },
    // Only guards setState after unmount; in-flight loads keep filling `loaded`
    dispose() {
      disposed = true
      if (timer) clearTimeout(timer)
    },
  }
}
