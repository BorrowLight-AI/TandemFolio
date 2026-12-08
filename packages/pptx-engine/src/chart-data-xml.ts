/** Native chart data slots, independent of linked titles, labels and axis formatting. */
const seriesPattern = /<c:ser\b[^>]*>[\s\S]*?<\/c:ser>/g
const dataPattern = /<c:(tx|cat|val|xVal|yVal)>[\s\S]*?<\/c:\1>/g
const pointPattern = /<c:pt\b[^>]*\bidx\s*=\s*(["'])(\d+)\1[^>]*>[\s\S]*?<\/c:pt>/g
const valuePattern = /<c:v>([\s\S]*?)<\/c:v>/

function seriesData(xml: string): Map<string, string> {
  const slots = new Map<string, string>()
  let series = 0
  for (const [fragment] of xml.matchAll(seriesPattern)) {
    for (const [data, role] of fragment.matchAll(dataPattern)) {
      slots.set(series + '/' + role, data)
    }
    series++
  }
  return slots
}

export function chartFormulaSlots(xml: string): Map<string, string> {
  const formulas = new Map<string, string>()
  for (const [slot, data] of seriesData(xml)) {
    const formula = /<c:f>([^<]*)<\/c:f>/.exec(data)?.[1]
    if (formula !== undefined) formulas.set(slot, formula)
  }
  return formulas
}

export function chartLiteralSlots(xml: string): Set<string> {
  return new Set(
    [...seriesData(xml)]
      .filter(([, data]) => /<c:(?:numLit|strLit)\b|^<c:tx>\s*<c:v>/.test(data))
      .map(([slot]) => slot),
  )
}

export function copyChartSeriesData(target: string, source: string): string {
  const data = seriesData(source)
  let seriesIndex = 0
  return target.replace(seriesPattern, (series) => {
    const index = seriesIndex++
    return series.replace(
      dataPattern,
      (fragment, role: string) => data.get(index + '/' + role) ?? fragment,
    )
  })
}

export function setChartFormulaSlots(xml: string, slots: Map<string, string>): string {
  let seriesIndex = 0
  return xml.replace(seriesPattern, (series) => {
    const index = seriesIndex++
    return series.replace(dataPattern, (data, role: string) => {
      const formula = slots.get(index + '/' + role)
      return formula === undefined
        ? data
        : data.replace(/<c:f>[^<]*<\/c:f>/, () => '<c:f>' + formula + '</c:f>')
    })
  })
}

function pointValues(data: string): Map<number, string> {
  const points = new Map<number, string>()
  for (const [point, , index] of data.matchAll(pointPattern)) {
    points.set(Number(index), valuePattern.exec(point)?.[1] ?? '')
  }
  return points
}

/** Change only the cache entries edited in the grid. A second scatter series,
 * for example, can have a different untouched X cache from the first series. */
export function patchChartCaches(
  source: string,
  before: string,
  after: string,
): string | undefined {
  const previous = seriesData(before)
  const next = seriesData(after)
  if (previous.size !== next.size || [...previous.keys()].some((key) => !next.has(key))) return
  const pending = new Set([...next.keys()].filter((key) => previous.get(key) !== next.get(key)))
  let seriesIndex = 0
  const result = source.replace(seriesPattern, (series) => {
    const index = seriesIndex++
    return series.replace(dataPattern, (data, role: string) => {
      const slot = index + '/' + role
      if (!pending.has(slot)) return data
      const oldData = previous.get(slot)!
      const newData = next.get(slot)!
      const oldPoints = pointValues(oldData)
      const newPoints = pointValues(newData)
      if (role === 'tx' && /^<c:tx>\s*<c:v>/.test(data)) {
        pending.delete(slot)
        return data.replace(valuePattern, () => '<c:v>' + (newPoints.get(0) ?? '') + '</c:v>')
      }
      const changed = new Set(
        [...oldPoints.keys(), ...newPoints.keys()].filter(
          (i) => oldPoints.get(i) !== newPoints.get(i),
        ),
      )
      return data.replace(
        /(<c:(numCache|strCache|numLit|strLit)\b[^>]*>)([\s\S]*?)(<\/c:\2>)/,
        (_, open: string, _type: string, content: string, end: string) => {
          pending.delete(slot)
          let patched = content.replace(pointPattern, (point, _quote: string, raw: string) => {
            const i = Number(raw)
            if (!changed.delete(i)) return point
            const value = newPoints.get(i)
            return value === undefined
              ? ''
              : point.replace(valuePattern, () => '<c:v>' + value + '</c:v>')
          })
          const count = /<c:ptCount\b[^>]*\/>/
          const newCount = count.exec(newData)?.[0]
          if (newCount && newCount !== count.exec(oldData)?.[0]) {
            patched = count.test(patched)
              ? patched.replace(count, newCount)
              : patched.replace(/<c:pt\b|<c:extLst\b|$/, (match) => newCount + match)
          }
          const inserted = [...changed]
            .filter((i) => newPoints.has(i))
            .sort((a, b) => a - b)
            .map((i) => '<c:pt idx="' + i + '"><c:v>' + newPoints.get(i) + '</c:v></c:pt>')
            .join('')
          const extension = patched.indexOf('<c:extLst')
          const body =
            extension < 0
              ? patched + inserted
              : patched.slice(0, extension) + inserted + patched.slice(extension)
          return open + body + end
        },
      )
    })
  })
  return pending.size ? undefined : result
}
