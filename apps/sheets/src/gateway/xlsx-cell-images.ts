// Modified by TandemFolio contributors. Adapted from the community XLSX richdata reader.
import type { WorkbookCellPicture, WorkbookCellPicturePart } from '../shared/desktop-api'
import {
  allocatePartPath,
  appendRelationship,
  registerContentTypeDefault,
  registerContentTypeOverride,
  relativeTarget,
  relsPathFor,
  type MutablePackage,
} from './xlsx-drawing-add'
import {
  appendChild,
  attr,
  escapeXml,
  localName,
  opening,
  prefix,
  partChildren,
  relatedPartsById,
  relatedPart,
  unescapeXml,
} from './xlsx-package-xml'
import { childElements } from './xlsx-style-entries'

const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RICH_REL = 'http://schemas.microsoft.com/office/2017/06/relationships'
const WORKBOOK = 'xl/workbook.xml'
const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RICH_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
const LINK_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel'
const PART_TYPES = {
  metadata: OFFICE_REL + '/sheetMetadata',
  structures: RICH_REL + '/rdRichValueStructure',
  values: RICH_REL + '/rdRichValue',
  links: 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel',
}

function index(value: string | undefined): number {
  return value !== undefined && /^\d+$/.test(value.trim()) ? Number(value) : -1
}

export async function readCellPictures(
  workbookRels: string,
  read: (path: string) => Promise<string | null>,
): Promise<Map<number, WorkbookCellPicturePart>> {
  const pictures = new Map<number, WorkbookCellPicturePart>()
  if (!workbookRels.includes('/richValueRel')) return pictures
  const path = (type: string) => relatedPart(workbookRels, WORKBOOK, type)
  const metadataPath = path(PART_TYPES.metadata),
    structurePath = path(PART_TYPES.structures)
  const valuePath = path(PART_TYPES.values),
    linksPath = path(PART_TYPES.links)
  if (!metadataPath || !structurePath || !valuePath || !linksPath) return pictures
  const [metadata, structures, values, links, rels] = await Promise.all([
    read(metadataPath),
    read(structurePath),
    read(valuePath),
    read(linksPath),
    read(relsPathFor(linksPath)),
  ])
  if (!metadata || !structures || !values || !links || !rels) return pictures
  const targets = relatedPartsById(rels, linksPath, OFFICE_REL + '/image')
  const media = partChildren(links, 'rel').map((node) => {
    const id = /\s[\w.-]+:id\s*=\s*["']([^"']+)["']/.exec(node.xml)?.[1]
    return id ? targets.get(id) : undefined
  })
  const keys = partChildren(structures, 's').map((node) =>
    attr(node.xml, 't') === '_localImage'
      ? partChildren(node.xml, 'k').map((key) => attr(key.xml, 'n'))
      : [],
  )
  const richValues = partChildren(values, 'rv').map((node) => {
    const layout = keys[index(attr(node.xml, 's'))]
    if (!layout) return
    const fields = partChildren(node.xml, 'v')
    const mediaPath = media[index(fields[layout.indexOf('_rvRel:LocalImageIdentifier')]?.inner)]
    const text = fields[layout.indexOf('Text')]?.inner
    return mediaPath ? { mediaPath, ...(text ? { name: unescapeXml(text) } : {}) } : undefined
  })
  const types = partChildren(metadata, 'metadataTypes')[0]
  if (!types) return pictures
  const richType =
    partChildren(types.xml, 'metadataType').findIndex(
      (node) => attr(node.xml, 'name') === 'XLRICHVALUE',
    ) + 1
  const future = partChildren(metadata, 'futureMetadata').find(
    (node) => attr(node.xml, 'name') === 'XLRICHVALUE',
  )
  const valueMetadata = partChildren(metadata, 'valueMetadata')[0]
  if (!richType || !future || !valueMetadata) return pictures
  const richIndexes = partChildren(future.xml, 'bk').map((record) => {
    const rvb = /<(?:[\w.-]+:)?rvb\b[^>]*>/.exec(record.inner)?.[0]
    return rvb ? index(attr(rvb, 'i')) : -1
  })
  partChildren(valueMetadata.xml, 'bk').forEach((record, at) => {
    const rc = partChildren(record.xml, 'rc').find(
      (node) => index(attr(node.xml, 't')) === richType,
    )
    const picture = rc && richValues[richIndexes[index(attr(rc.xml, 'v'))] ?? -1]
    if (!picture) return
    const { mediaPath } = picture
    const extension = mediaPath.split('.').pop()?.toLowerCase()
    const mediaType =
      extension === 'png'
        ? 'image/png'
        : extension === 'gif'
          ? 'image/gif'
          : extension === 'jpg' || extension === 'jpeg'
            ? 'image/jpeg'
            : undefined
    if (mediaType) pictures.set(at + 1, { kind: 'part', ...picture, mediaType, vm: at + 1 })
  })
  return pictures
}

type InlinePicture = Extract<WorkbookCellPicture, { kind: 'inline' }>
const PARTS = {
  metadata: [
    'xl/metadata.xml',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
    'metadata',
    SHEET_NS,
  ],
  structures: [
    'xl/richData/rdrichvaluestructure.xml',
    'application/vnd.ms-excel.rdrichvaluestructure+xml',
    'rvStructures',
    RICH_NS,
  ],
  values: [
    'xl/richData/rdrichvalue.xml',
    'application/vnd.ms-excel.rdrichvalue+xml',
    'rvData',
    RICH_NS,
  ],
  links: [
    'xl/richData/richValueRel.xml',
    'application/vnd.ms-excel.richvaluerel+xml',
    'richValueRels',
    LINK_NS,
  ],
} as const

/** Count the physical entries. Existing indexes can also be referenced from other worksheets. */
function appendCounted(
  xml: string,
  child: string,
  by: number,
  build: (prefix: string) => string,
): string {
  const count = partChildren(xml, child).length + by
  const appended = appendChild(xml, build)
  const root = opening(childElements(appended)[0]!.xml)
  const tag = /\scount\s*=/.test(root)
    ? root.replace(/\scount\s*=\s*["'][^"']*["']/, ` count="${count}"`)
    : root.replace(/>$/, ` count="${count}">`)
  return appended.replace(root, () => tag)
}

function metadataSection(xml: string, name: string, before: string[], richOnly = false) {
  const existing = partChildren(xml, name).find(
    (node) => !richOnly || attr(opening(node.xml), 'name') === 'XLRICHVALUE',
  )
  if (existing) return { xml, element: existing.xml }
  const root = childElements(xml)[0]!
  const element = `<${prefix(root.name)}${name}${richOnly ? ' name="XLRICHVALUE"' : ''} count="0"/>`
  const next = childElements(root.inner).find((node) => before.includes(localName(node.name)))
  return {
    element,
    xml: next ? xml.replace(next.xml, () => element + next.xml) : appendChild(xml, () => element),
  }
}

/** Each cell's one-based vm addresses valueMetadata → futureMetadata → rich value. */
function appendMetadata(xml: string, richBase: number, count: number) {
  const types = metadataSection(xml, 'metadataTypes', [
    'metadataStrings',
    'mdxMetadata',
    'futureMetadata',
    'cellMetadata',
    'valueMetadata',
  ])
  const typeEntries = partChildren(types.element, 'metadataType')
  let typeIndex = typeEntries.findIndex((node) => attr(node.xml, 'name') === 'XLRICHVALUE') + 1
  xml = types.xml
  if (!typeIndex) {
    typeIndex = typeEntries.length + 1
    const updated = appendCounted(
      types.element,
      'metadataType',
      1,
      (ns) =>
        `<${ns}metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>`,
    )
    xml = types.xml.replace(types.element, () => updated)
  }
  const future = metadataSection(xml, 'futureMetadata', ['cellMetadata', 'valueMetadata'], true)
  const futureBase = partChildren(future.element, 'bk').length
  const updatedFuture = appendCounted(future.element, 'bk', count, (ns) =>
    Array.from(
      { length: count },
      (_, i) =>
        `<${ns}bk><${ns}extLst><${ns}ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}">` +
        `<xlrd:rvb xmlns:xlrd="${RICH_NS}" i="${richBase + i}"/></${ns}ext></${ns}extLst></${ns}bk>`,
    ).join(''),
  )
  xml = future.xml.replace(future.element, () => updatedFuture)
  const records = metadataSection(xml, 'valueMetadata', [])
  const vmBase = partChildren(records.element, 'bk').length
  const updatedRecords = appendCounted(records.element, 'bk', count, (ns) =>
    Array.from(
      { length: count },
      (_, i) => `<${ns}bk><${ns}rc t="${typeIndex}" v="${futureBase + i}"/></${ns}bk>`,
    ).join(''),
  )
  return { xml: records.xml.replace(records.element, () => updatedRecords), vmBase }
}

/** Append native records without shifting earlier rich values or dynamic arrays. */
export async function appendCellPictures(
  pkg: MutablePackage,
  images: readonly InlinePicture[],
): Promise<WorkbookCellPicturePart[]> {
  if (!images.length) return []
  const workbookRels = await pkg.readText(relsPathFor(WORKBOOK))
  const touched = new Set<string>()
  async function openPart(key: keyof typeof PARTS) {
    const [defaultPath, contentType, root, namespace] = PARTS[key]
    const type = PART_TYPES[key]
    const declared = relatedPart(workbookRels, WORKBOOK, type)
    const path = declared ?? defaultPath
    if (!declared)
      await appendRelationship(pkg, relsPathFor(WORKBOOK), type, relativeTarget(WORKBOOK, path))
    await registerContentTypeOverride(pkg, path, contentType, touched)
    const xml = (await pkg.has(path)) ? await pkg.readText(path) : `<${root} xmlns="${namespace}"/>`
    if (localName(childElements(xml)[0]?.name ?? '') !== root)
      throw new Error(`Invalid XLSX rich-value part: ${path}`)
    return { path, xml }
  }
  const structures = await openPart('structures')
  const values = await openPart('values')
  const links = await openPart('links')
  const metadata = await openPart('metadata')
  const fields = ['_rvRel:LocalImageIdentifier', 'CalcOrigin', 'Text']
  const layouts = partChildren(structures.xml, 's')
  let layout = layouts.findIndex(
    (node) =>
      attr(node.xml, 't') === '_localImage' &&
      partChildren(node.xml, 'k')
        .map((key) => attr(key.xml, 'n'))
        .join('|') === fields.join('|'),
  )
  if (layout < 0) {
    layout = layouts.length
    const updated = appendCounted(structures.xml, 's', 1, (ns) => {
      const keys = fields
        .map((key) => `<${ns}k n="${key}" t="${key === 'Text' ? 's' : 'i'}"/>`)
        .join('')
      return `<${ns}s t="_localImage">${keys}</${ns}s>`
    })
    pkg.write(structures.path, updated)
  }
  const richBase = partChildren(values.xml, 'rv').length
  const linkBase = partChildren(links.xml, 'rel').length
  const parts: string[] = []
  const relationshipIds: string[] = []
  for (const image of images) {
    const extension = image.mediaType.slice('image/'.length)
    const path = await allocatePartPath(pkg, 'xl/media/image', `.${extension}`)
    pkg.addBinary(
      path,
      Uint8Array.from(atob(image.base64), (char) => char.charCodeAt(0)),
    )
    await registerContentTypeDefault(pkg, extension, image.mediaType, touched)
    relationshipIds.push(
      await appendRelationship(
        pkg,
        relsPathFor(links.path),
        OFFICE_REL + '/image',
        relativeTarget(links.path, path),
      ),
    )
    parts.push(path)
  }
  pkg.write(
    links.path,
    appendChild(links.xml, (ns) =>
      relationshipIds.map((id) => `<${ns}rel xmlns:r="${OFFICE_REL}" r:id="${id}"/>`).join(''),
    ),
  )
  pkg.write(
    values.path,
    appendCounted(values.xml, 'rv', images.length, (ns) =>
      images
        .map(
          (image, i) =>
            `<${ns}rv s="${layout}"><${ns}v>${linkBase + i}</${ns}v><${ns}v>5</${ns}v>` +
            `<${ns}v>${escapeXml(image.name)}</${ns}v></${ns}rv>`,
        )
        .join(''),
    ),
  )
  const records = appendMetadata(metadata.xml, richBase, images.length)
  pkg.write(metadata.path, records.xml)
  return images.map((image, i) => ({
    kind: 'part',
    vm: records.vmBase + i + 1,
    mediaPath: parts[i]!,
    mediaType: image.mediaType,
    name: image.name,
  }))
}
