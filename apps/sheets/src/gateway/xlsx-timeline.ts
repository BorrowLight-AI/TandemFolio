/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
// Native timeline parts (MS-XLSX 2.1.7, 2.1.8 and 2.6.111–116).
import { pivotSerialDate } from '../domain/pivot-grouping'
import { TIMELINE_LEVELS, monthKeyOf, timelineCalendarRange, validTimelineDate, type CalendarRange } from '../domain/pivot-timeline'
import { insertRootExt } from './xlsx-root-tail'
import type { WorkbookTimelineControl, WorkbookTimelinePart } from '../shared/desktop-api'
import {
  allocatePartPath,
  registerContentTypeOverride,
  relsPathFor,
  resolveRelTarget,
  type MutablePackage,
} from './xlsx-drawing-add'
import { parseRelationships, removeRelationshipById } from './xlsx-sheets'
import {
  addExtRef,
  addSlicerDefinedName,
  appendOrReuseRelationship,
  attr,
  decodeAttribute,
  ensureControlFrame,
  pivotCacheDefinitionPathOf,
  x14PivotCacheIdOf,
  ensureWorksheetRef,
  escapeAttribute,
  findRelationshipTo,
  nativeReportConnections,
  REPORT_CONNECTIONS,
  pivotCacheIdOf,
  reportConnectionKeys,
  resolveReportConnections,
  removeControlFrame,
  removeExtRef,
  removePartWithSatellites,
  removePivotCacheSlicerExt,
  removeSlicerDefinedName,
  removeWorksheetRef,
  sanitizeNameBase,
  type ExtWiring,
  type SlicerPartReader,
} from './xlsx-slicer'

const NS = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
const BASE = 'http://schemas.microsoft.com/office/2011/relationships/'
const CACHE_REL = BASE + 'timelineCache'
const VIEW_REL = BASE + 'timeline'
const WB = 'xl/workbook.xml'
const WB_RELS = relsPathFor(WB)
const WORKSHEET: ExtWiring = {
  uri: '{7E03D99C-DC04-49d9-9315-930204A7B6E9}',
  prefix: 'x15',
  namespace: NS,
  container: 'timelineRefs',
  item: 'timelineRef',
}
const WORKBOOK: ExtWiring = {
  uri: '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}',
  prefix: 'x15',
  namespace: NS,
  container: 'timelineCacheRefs',
  item: 'timelineCacheRef',
}
const VIEW_TAG = /<((?:[\w.-]+:)?timeline)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/g
const STATE_TAG = /<((?:[\w.-]+:)?state)\b[^>]*>([\s\S]*?)<\/\1>/
const RANGE_TAG = /<(?:[\w.-]+:)?selection\b[^>]*\/>/
const BOUNDS_TAG = /<(?:[\w.-]+:)?bounds\b[^>]*\/>/
type Timeline = Omit<WorkbookTimelineControl, 'sheetId'> & { worksheetPath: string }
export interface TimelineStateWrite {
  readonly timelines: readonly Timeline[]
  readonly removals: readonly { readonly name: string; readonly partPath: string }[]
}

function value(xml: string, name: string): string {
  return decodeAttribute(attr(xml, name) ?? '')
}

function readDateRange(tag: string | undefined): CalendarRange | null {
  if (!tag) return null
  const date = (name: string) => /^(\d{4}-\d{2}-\d{2})(?:T|$)/.exec(value(tag, name))?.[1] ?? ''
  const start = date('startDate'), end = date('endDate')
  return start <= end && validTimelineDate(start) && validTimelineDate(end) ? { start, end } : null
}

function dateAttributes(dates: CalendarRange): string {
  return `startDate="${dates.start}T00:00:00" endDate="${dates.end}T00:00:00"`
}

function levelOf(tag: string, name: string) {
  const valueOfLevel = value(tag, name)
  return /^[0-3]$/.test(valueOfLevel) ? TIMELINE_LEVELS[Number(valueOfLevel)] : undefined
}

function availableName(base: string, names: Set<string>): string {
  let candidate = base
  for (let index = 2; names.has(candidate.toLowerCase()); index++) candidate = base + '_' + index
  names.add(candidate.toLowerCase())
  return candidate
}

async function linkedParts(reader: SlicerPartReader, paths: Set<string>, owner: string) {
  const rels = relsPathFor(owner)
  if (!paths.has(rels)) return []
  return parseRelationships(await reader.readText(rels))
    .filter((rel) => !rel.external && rel.id)
    .map((rel) => ({
      id: rel.id!,
      type: rel.type,
      path: resolveRelTarget(owner, rel.target),
    }))
    .filter((rel) => paths.has(rel.path))
}

/** Resolve the view and its cache from the host relationships. Respect the pivot's hosting tabId. */
export async function readTimelineParts(reader: SlicerPartReader): Promise<WorkbookTimelinePart[]> {
  const paths = new Set(await reader.paths())
  if (![...paths].some((path) => /^xl\/timelines\/[^/]+\.xml$/.test(path))) return []
  const workbook = await reader.readText(WB)
  const links = await linkedParts(reader, paths, WB)
  const pivotBindings = new Map<string, string>()
  const views: { sheetId: string; worksheetPath: string; partPath: string }[] = []
  for (const sheet of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const sheetId = value(sheet[0], 'sheetId')
    const owner = links.find((rel) => rel.id === value(sheet[0], 'r:id'))?.path
    if (!owner) continue
    for (const link of await linkedParts(reader, paths, owner)) {
      if (link.type === VIEW_REL)
        views.push({ sheetId: 'sheet-' + sheetId, worksheetPath: owner, partPath: link.path })
      if (link.type.endsWith('/pivotTable')) {
        const pivot = await reader.readText(link.path)
        pivotBindings.set(sheetId + ':' + value(pivot, 'name'), link.path)
      }
    }
  }
  const caches = new Map<
    string,
    Omit<WorkbookTimelinePart, 'worksheetPath' | 'partPath' | 'name' | 'sheetId' | 'caption' | 'range'> & { range: CalendarRange | null }
  >()
  for (const rel of links.filter((link) => link.type === CACHE_REL)) {
    const xml = await reader.readText(rel.path)
    const root = /<(?:[\w.-]+:)?timelineCacheDefinition\b[^>]*>/.exec(xml)?.[0]
    const state = STATE_TAG.exec(xml)
    const pivotPaths = resolveReportConnections(reportConnectionKeys(xml) ?? [], pivotBindings)
    const pivotPath = pivotPaths[0]
    if (
      !root ||
      !state ||
      !pivotPath ||
      !['unknown', 'dateBetween', 'dateEqual'].includes(value(state[0], 'filterType'))
    )
      continue
    const bounds = readDateRange(BOUNDS_TAG.exec(state[2]!)?.[0])
    const selection = RANGE_TAG.exec(state[2]!)?.[0]
    const range = readDateRange(selection)
    if (!bounds || (selection && !range)) continue
    const cacheName = value(root, 'name')
    caches.set(cacheName, {
      pivotPath,
      pivotPaths,
      cachePath: rel.path,
      cacheName,
      sourceName: value(root, 'sourceName'),
      minMonth: monthKeyOf(bounds.start)!,
      maxMonth: monthKeyOf(bounds.end)!,
      dateBounds: bounds,
      range,
    })
  }
  const controls: WorkbookTimelinePart[] = []
  for (const view of views) {
    for (const tag of (await reader.readText(view.partPath)).matchAll(VIEW_TAG)) {
      const cache = caches.get(value(tag[0], 'cache'))
      const level = levelOf(tag[0], 'level'), selectionLevel = levelOf(tag[0], 'selectionLevel')
      if (cache && level && selectionLevel) {
        const dates = cache.range
        const months = dates && { start: monthKeyOf(dates.start)!, end: monthKeyOf(dates.end)! }
        const full = months && timelineCalendarRange(months)
        controls.push({
          ...view,
          ...cache,
          level,
          selectionLevel,
          range: selectionLevel === 'month' && full && full.start === dates?.start && full.end === dates.end ? months : dates,
          name: value(tag[0], 'name'),
          caption: value(tag[0], 'caption') || cache.sourceName,
        })
      }
    }
  }
  return controls
}

const DEF_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition'
const REC_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords'
const TIMELINE_DEF_WIRING: ExtWiring = {
  uri: '{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}',
  prefix: 'x15',
  namespace: NS,
  container: 'timelineCachePivotCaches',
  item: 'pivotCache',
  unprefixedItem: true,
}
const DEF_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
const REC_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml'

// A timeline's private cache expresses the selected dimension as Excel dates.
function timelineDates(xml: string, field: string, date1904: boolean): string {
  return xml.replace(/<cacheField\b[^>]*>[\s\S]*?<\/cacheField>/g, (block) => {
    if (value(block, 'name') !== field) return block
    return block.replace(
      /<sharedItems\b([^>]*?)>([\s\S]*?)<\/sharedItems>/,
      (_all, attributes: string, body: string) => {
        const tags = body.replace(/<(s|n|d)\b[^>]*\/>/g, (tag, type: string) => {
          const raw = value(tag, 'v')
          if (type === 'd') return tag
          let date: Date
          if (type === 'n') {
            date = pivotSerialDate(Number(raw), date1904)
          } else {
            const iso = /^(\d{4})-(\d{2})-(\d{2})(?:$|T)/.exec(raw)
            date = new Date(iso ? raw.replace(/^(\d{4}-\d{2}-\d{2})$/, '$1T00:00:00Z') : raw)
          }
          if (!Number.isFinite(date.getTime()))
            throw new Error('A source timeline member is not a date.')
          return `<d v="${date
            .toISOString()
            .replace(/\.000Z$/, '')
            .replace(/Z$/, '')}"/>`
        })
        const flags = attributes.replace(
          /\s(?:contains(?:MixedTypes|SemiMixedTypes|NonDate|String|Number|Integer|Date)|minValue|maxValue)="[^"]*"/g,
          '',
        )
        return `<sharedItems${flags} containsDate="1" containsNonDate="0" containsString="0" containsSemiMixedTypes="0">${tags}</sharedItems>`
      },
    )
  })
}

/** MS-XLSX 2.3.5.1.2 requires the timeline and its target PivotTable to use
 * separate PivotCaches with the same native source. Copy the cache and its
 * records; editing or removing the timeline must never change the pivot's data. */
async function validateTimelineSources(pkg: MutablePackage, book: string, owner: string, paths: readonly string[]) {
  const cacheIds = new Set(await Promise.all([owner, ...paths].map(path => pivotCacheIdOf(pkg, path))))
  if (cacheIds.size === 1) return
  const sources = await Promise.all([...cacheIds].map(async id => {
    const path = await pivotCacheDefinitionPathOf(pkg, book, id)
    const source = path && /<worksheetSource\b[^>]*>/.exec(await pkg.readText(path))?.[0]
    if (!source || !value(source, 'sheet') || !value(source, 'ref') || value(source, 'r:id'))
      throw new Error('A native shared timeline needs a local worksheet source.')
    return [value(source, 'sheet').toLowerCase(), value(source, 'ref').replaceAll('$', '').toUpperCase()]
  }))
  if (sources.some(source => source[0] !== sources[0]![0] || source[1] !== sources[0]![1]))
    throw new Error('Connected timeline reports must use the same worksheet source.')
}

async function createTimelinePivotCache(
  pkg: MutablePackage,
  book: string,
  control: Timeline,
  touched: Set<string>,
) {
  const cacheId = await pivotCacheIdOf(pkg, control.pivotPath)
  const source = await pivotCacheDefinitionPathOf(pkg, book, cacheId)
  if (!source) throw new Error('Missing the source pivot cache of the timeline.')
  let xml = await pkg.readText(source)
  if (
    !/<cacheSource\b[^>]*\btype="worksheet"/.test(xml) ||
    ![...xml.matchAll(/<cacheField\b[^>]*>/g)].some(
      (tag) => value(tag[0], 'name') === control.sourceName,
    )
  ) {
    throw new Error('The timeline needs a matching field in a native worksheet pivot cache.')
  }
  xml = timelineDates(
    xml,
    control.sourceName,
    /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/.test(book),
  )
  const path = await allocatePartPath(pkg, 'xl/pivotCache/pivotCacheDefinition', '.xml')
  let previous = 0
  for (const entry of await pkg.paths()) {
    if (/^xl\/pivotCache\/[^/]+\.xml$/.test(entry) && !entry.includes('/pivotCacheRecords')) {
      previous = Math.max(previous, x14PivotCacheIdOf(await pkg.readText(entry)) ?? 0)
    }
  }
  const id = previous + 1
  // Only replace the two cache-specific extensions. All cache fields, ordering
  // and the original data source survive the clone.
  xml = xml.replace(
    /<ext\b[^>]*\buri="\{(?:725AE2AE-9491-48BE-B2B4-4EB974FC3084|5DA0FC9A-693D-419C-AD59-312A39285967)\}"[^>]*>[\s\S]*?<\/ext>/gi,
    '',
  )
  const ext =
    '<ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    `<x14:pivotCacheDefinition pivotCacheId="${id}"/></ext>` +
    `<ext uri="{5DA0FC9A-693D-419c-AD59-312A39285967}" xmlns:x15="${NS}"><x15:timelinePivotCacheDefinition timelineData="1"/></ext>`
  const patched = insertRootExt(xml, 'pivotCacheDefinition', ext)
  if (!patched) throw new Error('Unsupported timeline pivot cache definition.')
  xml = patched
  // The root's r:id is optional when the cache has no stored records.
  const sourceRels = relsPathFor(source)
  if (await pkg.has(sourceRels)) {
    const rels = parseRelationships(await pkg.readText(sourceRels))
    if (rels.some((rel) => rel.external || rel.type !== REC_REL) || rels.length > 1) {
      throw new Error('Unsupported additional relationship in the timeline source pivot cache.')
    }
    const record = rels[0]
    if (record) {
      const old = resolveRelTarget(source, record.target)
      const next = await allocatePartPath(pkg, 'xl/pivotCache/pivotCacheRecords', '.xml')
      pkg.add(next, await pkg.readText(old))
      await registerContentTypeOverride(pkg, next, REC_TYPE, touched)
      const relId = await appendOrReuseRelationship(
        pkg,
        relsPathFor(path),
        REC_REL,
        path,
        next,
        touched,
      )
      xml = xml.replace(/<pivotCacheDefinition\b[^>]*>/, (tag) =>
        tag.replace(/\sr:id="[^"]*"/, '').replace(/>$/, ` r:id="${relId}">`),
      )
    }
  } else
    xml = xml.replace(/<pivotCacheDefinition\b[^>]*>/, (tag) => tag.replace(/\sr:id="[^"]*"/, ''))
  pkg.add(path, xml)
  await registerContentTypeOverride(pkg, path, DEF_TYPE, touched)
  const relId = await appendOrReuseRelationship(pkg, WB_RELS, DEF_REL, WB, path, touched)
  const nextCacheId =
    1 +
    Math.max(
      0,
      ...[...book.matchAll(/<(?:[\w.-]+:)?pivotCache\b[^>]*\bcacheId="(\d+)"/g)].map((m) =>
        Number(m[1]),
      ),
    )
  return {
    id,
    book: addExtRef(book, TIMELINE_DEF_WIRING, relId, '</workbook>', ` cacheId="${nextCacheId}"`),
  }
}

async function removeTimelinePivotCache(
  pkg: MutablePackage,
  book: string,
  id: number,
  touched: Set<string>,
) {
  const paths = new Set(await pkg.paths())
  const links = await linkedParts(pkg, paths, WB)
  for (const linked of links.filter((link) => link.type === CACHE_REL)) {
    const state = STATE_TAG.exec(await pkg.readText(linked.path))
    if (state && Number(value(state[0], 'pivotCacheId')) === id) return book
  }
  const list =
    /<(?:[\w.-]+:)?timelineCachePivotCaches\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?timelineCachePivotCaches>/.exec(
      book,
    )?.[1]
  if (!list) return book
  for (const tag of list.matchAll(/<(?:[\w.-]+:)?pivotCache\b[^>]*>/g)) {
    const binding = links.find((link) => link.type === DEF_REL && link.id === value(tag[0], 'r:id'))
    if (!binding) continue
    const xml = await pkg.readText(binding.path)
    if (
      x14PivotCacheIdOf(xml) !== id ||
      !/<(?:[\w.-]+:)?timelinePivotCacheDefinition\b[^>]*\btimelineData="(?:1|true)"/.test(xml)
    )
      continue
    const refs = await linkedParts(pkg, paths, binding.path)
    // Preserve record data in authored packages that share a records part.
    for (const record of refs.filter((link) => link.type === REC_REL)) {
      let shared = false
      for (const other of links.filter(
        (link) => link.type === DEF_REL && link.path !== binding.path,
      )) {
        if ((await linkedParts(pkg, paths, other.path)).some((ref) => ref.path === record.path)) {
          shared = true
          break
        }
      }
      if (!shared) await removePartWithSatellites(pkg, record.path, touched)
    }
    await removePartWithSatellites(pkg, binding.path, touched)
    pkg.write(WB_RELS, removeRelationshipById(await pkg.readText(WB_RELS), binding.id))
    return removeExtRef(book, TIMELINE_DEF_WIRING, binding.id)
  }
  return book
}

async function removeTimeline(
  pkg: MutablePackage,
  book: string,
  control: WorkbookTimelinePart,
  touched: Set<string>,
) {
  const part = await pkg.readText(control.partPath)
  const leftover = part.replace(VIEW_TAG, (entry) =>
    value(entry, 'name') === control.name ? '' : entry,
  )
  await removeControlFrame(pkg, control.worksheetPath, control.name, touched, 'timeline')
  if ([...leftover.matchAll(VIEW_TAG)].length) pkg.write(control.partPath, leftover)
  else {
    await removeWorksheetRef(
      pkg,
      control.worksheetPath,
      control.partPath,
      VIEW_REL,
      WORKSHEET,
      touched,
    )
    await removePartWithSatellites(pkg, control.partPath, touched)
  }
  for (const path of await pkg.paths()) {
    if (!/^xl\/timelines\/[^/]+\.xml$/.test(path)) continue
    const xml = await pkg.readText(path)
    if ([...xml.matchAll(VIEW_TAG)].some((tag) => value(tag[0], 'cache') === control.cacheName))
      return book
  }
  const cache = await pkg.readText(control.cachePath)
  const id = Number(value(STATE_TAG.exec(cache)?.[0] ?? '', 'pivotCacheId'))
  const rels = await pkg.readText(WB_RELS)
  const rel = findRelationshipTo(rels, CACHE_REL, WB, control.cachePath)
  if (rel) {
    pkg.write(WB_RELS, removeRelationshipById(rels, rel.id))
    book = removeExtRef(book, WORKBOOK, rel.id)
  }
  await removePartWithSatellites(pkg, control.cachePath, touched)
  book = await removeTimelinePivotCache(pkg, book, id, touched)
  await removePivotCacheSlicerExt(pkg, book, id, touched)
  return removeSlicerDefinedName(book, control.cacheName)
}

export async function applyTimelineState(
  pkg: MutablePackage,
  state: TimelineStateWrite,
  book: string,
): Promise<string> {
  const touched = new Set<string>()
  const known = await readTimelineParts(pkg)
  for (const removal of state.removals) {
    const original = known.find(
      (entry) => entry.partPath === removal.partPath && entry.name === removal.name,
    )
    if (!original) throw new Error('The timeline to remove could not be resolved.')
    book = await removeTimeline(pkg, book, original, touched)
  }
  const cacheNames = new Set(
    [...book.matchAll(/<definedName\b[^>]*>/g)].map((tag) => value(tag[0], 'name').toLowerCase()),
  )
  const names = new Set<string>()
  for (const path of await pkg.paths()) {
    if (/^xl\/timelines\/[^/]+\.xml$/.test(path)) {
      for (const tag of (await pkg.readText(path)).matchAll(VIEW_TAG))
        names.add(value(tag[0], 'name').toLowerCase())
    } else if (/^xl\/timelineCaches\/[^/]+\.xml$/.test(path))
      cacheNames.add(value(await pkg.readText(path), 'name').toLowerCase())
  }
  for (const control of state.timelines) {
    const { range, sourceName, caption, worksheetPath, pivotPath } = control
    const limits = timelineCalendarRange(control.dateBounds ?? { start: control.minMonth, end: control.maxMonth })
    const bounds = dateAttributes(limits)
    const dates = range && timelineCalendarRange(range)
    if (dates && (dates.start < limits.start || dates.end > limits.end))
      throw new Error('Timeline selection is outside its date bounds.')
    const selection = dates && dateAttributes(dates)
    const filter = selection ? 'dateBetween' : 'unknown'
    if (control.partPath || control.cachePath || control.name || control.cacheName) {
      const original = known.find(
        (entry) =>
          entry.partPath === control.partPath &&
          entry.name === control.name &&
          entry.cachePath === control.cachePath &&
          entry.cacheName === control.cacheName &&
          entry.sourceName === sourceName &&
          entry.worksheetPath === worksheetPath,
      )
      if (!original) throw new Error('The timeline to update could not be resolved.')
      if (!control.pivotPaths && original.pivotPath !== pivotPath)
        throw new Error('Changing the timeline owner requires report connections.')
      const level = control.level ?? original.level, selectionLevel = control.selectionLevel ?? original.selectionLevel
      if (level !== original.level || selectionLevel !== original.selectionLevel) {
        const views = await pkg.readText(original.partPath)
        pkg.write(original.partPath, views.replace(VIEW_TAG, view => {
          if (value(view, 'name') !== original.name || value(view, 'cache') !== original.cacheName) return view
          return view.replace(/(\slevel\s*=\s*["'])\d+/, (_, prefix) => prefix + TIMELINE_LEVELS.indexOf(level!))
            .replace(/(\sselectionLevel\s*=\s*["'])\d+/, (_, prefix) => prefix + TIMELINE_LEVELS.indexOf(selectionLevel!))
        }))
      }
      const prior = original.range && timelineCalendarRange(original.range)
      const sameRange = prior?.start === dates?.start && prior?.end === dates?.end
      const connected = control.pivotPaths
      const sameReports = !connected || (connected.length === original.pivotPaths?.length &&
        connected.every((path, index) => path === original.pivotPaths?.[index]))
      if (sameRange && sameReports) continue
      let xml = await pkg.readText(original.cachePath)
      if (!sameReports) {
        await validateTimelineSources(pkg, book, original.pivotPath, connected!)
        const block = await nativeReportConnections(pkg, book, control, xml)
        xml = xml.replace(REPORT_CONNECTIONS, () => block)
      }
      if (sameRange) {
        pkg.write(original.cachePath, xml)
        continue
      }
      pkg.write(
        original.cachePath,
        xml.replace(STATE_TAG, (whole, tag: string, body: string) => {
          const open = whole
            .slice(0, whole.indexOf('>') + 1)
            .replace(/\bfilterType="[^"]*"/, `filterType="${filter}"`)
          const prefix = tag.slice(0, tag.lastIndexOf(':') + 1)
          return (
            open +
            (selection ? `<${prefix}selection ${selection}/>` : '') +
            body.replace(RANGE_TAG, '') +
            `</${tag}>`
          )
        }),
      )
      continue
    }
    if (control.pivotPaths) await validateTimelineSources(pkg, book, pivotPath, control.pivotPaths)
    const reports = await nativeReportConnections(pkg, book, control, null)
    const dedicated = await createTimelinePivotCache(pkg, book, control, touched)
    const id = dedicated.id
    book = dedicated.book
    const ownerLinks = await linkedParts(pkg, new Set(await pkg.paths()), worksheetPath)
    const partPath =
      ownerLinks.find((link) => link.type === VIEW_REL)?.path ??
      (await allocatePartPath(pkg, 'xl/timelines/timeline', '.xml'))
    const cachePath = await allocatePartPath(pkg, 'xl/timelineCaches/timelineCache', '.xml')
    const name = availableName(sanitizeNameBase(caption || sourceName), names)
    const cacheName = availableName('Timeline_' + sanitizeNameBase(sourceName), cacheNames)
    const existing = (await pkg.has(partPath))
      ? await pkg.readText(partPath)
      : `<timelines xmlns="${NS}"></timelines>`
    const root = /<((?:[\w.-]+:)?timelines)\b[^>]*>/.exec(existing)
    if (!root || !existing.includes(NS)) throw new Error('Unrecognized timeline view part.')
    const rootName = root[1]!
    const prefix = rootName.slice(0, rootName.lastIndexOf(':') + 1)
    const view = `<${prefix}timeline name="${escapeAttribute(name)}" cache="${escapeAttribute(cacheName)}"${caption ? ` caption="${escapeAttribute(caption)}"` : ''} level="${TIMELINE_LEVELS.indexOf(control.level ?? 'month')}" selectionLevel="${TIMELINE_LEVELS.indexOf(control.selectionLevel ?? control.level ?? 'month')}"/>`
    const expanded = root[0].endsWith('/>')
      ? existing.replace(root[0], root[0].slice(0, -2) + `></${rootName}>`)
      : existing
    const close = `</${rootName}>`
    if (!expanded.includes(close)) throw new Error('Malformed timeline view part.')
    pkg.add(
      partPath,
      expanded.replace(close, () => view + close),
    )
    pkg.add(
      cachePath,
      `<timelineCacheDefinition xmlns="${NS}" name="${escapeAttribute(cacheName)}" sourceName="${escapeAttribute(sourceName)}">` +
        reports +
        `<state minimalRefreshVersion="3" lastRefreshVersion="3" pivotCacheId="${id}" filterType="${filter}">` +
        (selection ? `<selection ${selection}/>` : '') +
        `<bounds ${bounds}/></state></timelineCacheDefinition>`,
    )
    await registerContentTypeOverride(
      pkg,
      partPath,
      'application/vnd.ms-excel.timeline+xml',
      touched,
    )
    await registerContentTypeOverride(
      pkg,
      cachePath,
      'application/vnd.ms-excel.timelineCache+xml',
      touched,
    )
    await ensureWorksheetRef(pkg, worksheetPath, partPath, VIEW_REL, WORKSHEET, touched)
    const cacheId = await appendOrReuseRelationship(pkg, WB_RELS, CACHE_REL, WB, cachePath, touched)
    book = addSlicerDefinedName(addExtRef(book, WORKBOOK, cacheId, '</workbook>'), cacheName)
    await ensureControlFrame(pkg, worksheetPath, name, touched, 'timeline')
  }
  return book
}
