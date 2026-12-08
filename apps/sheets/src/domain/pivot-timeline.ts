/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
/// Pure-function model for pivot timelines: a calendar date-range
/// filter over one pivot dimension field. The range maps to a member set and
/// rides the same hidden-items mechanism as slicers (applyPivotSlicer).
import { parseDateParts } from './pivot-grouping'

/// Months count monotonically from year 0 (`year * 12 + month - 1`), so ranges
/// compare and iterate as plain integers across year boundaries.
export type MonthKey = number

export const TIMELINE_LEVELS = ['year', 'quarter', 'month', 'day'] as const
export type TimelineLevel = (typeof TIMELINE_LEVELS)[number]
export type CalendarRange = { readonly start: string; readonly end: string }
export type TimelineRange = { readonly start: MonthKey; readonly end: MonthKey } | CalendarRange

/** Use the calendar parts directly, including years 1–99 and leap days. */
function calendarDay(year: number, month: number, day: number): string {
  const date = new Date(0)
  date.setUTCFullYear(year, month - 1, day)
  return date.toISOString().slice(0, 10)
}

export function validTimelineDate(value: string): boolean {
  const parts = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value)
  return !!parts && Number(parts[1]) >= 1 && calendarDay(Number(parts[1]), Number(parts[2]), Number(parts[3])) === value
}

/** Legacy month keys select complete calendar months. Native day ranges preserve exact endpoints. */
export function timelineCalendarRange(range: TimelineRange): CalendarRange {
  if (typeof range.start === 'string' && typeof range.end === 'string' && validTimelineDate(range.start) &&
      validTimelineDate(range.end) && range.start <= range.end) return { start: range.start, end: range.end }
  if (typeof range.start !== 'number' || typeof range.end !== 'number' || range.end < range.start ||
      ![range.start, range.end].every(k => Number.isInteger(k) && k >= 12 && k < 120000)) {
    throw new Error('Invalid timeline date range.')
  }
  const first = monthKeyParts(range.start), last = monthKeyParts(range.end)
  return { start: calendarDay(first.year, first.month, 1), end: calendarDay(last.year, last.month + 1, 0) }
}

/** Periods use consecutive integers so both keyboard paging and Shift selection work across years. */
export function timelinePeriodKey(level: TimelineLevel, date: string): number {
  const year = Number(date.slice(0, 4)), month = Number(date.slice(5, 7)) - 1
  if (level === 'year') return year
  if (level === 'quarter') return year * 4 + Math.floor(month / 3)
  if (level === 'month') return year * 12 + month
  return Date.parse(date + 'T00:00:00Z') / 86_400_000
}

export function timelinePeriodDates(level: TimelineLevel, key: number): CalendarRange {
  if (level === 'day') {
    const day = new Date(key * 86_400_000).toISOString().slice(0, 10)
    return { start: day, end: day }
  }
  const months = level === 'year' ? 12 : level === 'quarter' ? 3 : 1
  return timelineCalendarRange({ start: key * months, end: (key + 1) * months - 1 })
}

export function readTimelinePeriod(level: TimelineLevel, label: string): CalendarRange | null {
  if (level === 'day') return validTimelineDate(label) ? { start: label, end: label } : null
  const match = (level === 'year' ? /^(\d{4})$/ : level === 'quarter' ? /^(\d{4})-Q([1-4])$/ : /^(\d{4})-(0[1-9]|1[0-2])$/).exec(label)
  if (!match || Number(match[1]) === 0) return null
  const count = level === 'year' ? 1 : level === 'quarter' ? 4 : 12
  return timelinePeriodDates(level, Number(match[1]) * count + Number(match[2] ?? 1) - 1)
}

export interface TimelineMember {
  /// fieldItems index (the member's entry position in the pivot cache).
  readonly member: number
  readonly monthKey: MonthKey
  readonly date: string
}

export interface TimelineDomain {
  readonly members: readonly TimelineMember[]
  readonly minMonth: MonthKey
  readonly maxMonth: MonthKey
}

export function monthKeyOf(value: string | number, date1904 = false): MonthKey | null {
  const parts = parseDateParts(value, date1904)
  return parts === null ? null : parts.year * 12 + parts.month - 1
}

export function monthKeyParts(key: MonthKey): { year: number; month: number } {
  return { year: Math.floor(key / 12), month: (key % 12) + 1 }
}

/// Builds the timeline domain for one cache field. Returns null when the field
/// does not qualify as a date field: every non-blank shared item must parse as
/// a date (blank members stay out of the domain — a range hides them, clearing
/// the timeline shows them, matching Excel).
export function timelineDomainOf(
  sharedItems: readonly (string | number | boolean | null)[],
  fieldItems: readonly { readonly x: number | null; readonly hidden: boolean }[],
  date1904 = false,
): TimelineDomain | null {
  const members: TimelineMember[] = []
  let min = Number.POSITIVE_INFINITY
  let max = Number.NEGATIVE_INFINITY
  for (const [member, item] of fieldItems.entries()) {
    if (item.x === null) continue
    const shared = sharedItems[item.x]
    if (shared === null || shared === undefined || shared === '') continue
    if (typeof shared === 'boolean') return null
    const parts = parseDateParts(shared, date1904)
    if (!parts) return null
    const date = calendarDay(parts.year, parts.month, parts.day)
    if (Number(date.slice(8, 10)) !== parts.day || parts.year < 1) return null
    const key = parts.year * 12 + parts.month - 1
    members.push({ member, monthKey: key, date })
    min = Math.min(min, key)
    max = Math.max(max, key)
  }
  if (members.length === 0) return null
  return { members, minMonth: min, maxMonth: max }
}

/// Member indices selected by an inclusive month range; null range = no filter.
export function timelineSelection(
  domain: TimelineDomain,
  range: TimelineRange | null,
): readonly number[] | null {
  if (range === null) return null
  const dates = timelineCalendarRange(range)
  return domain.members
    .filter((entry) => entry.date >= dates.start && entry.date <= dates.end)
    .map((entry) => entry.member)
}
