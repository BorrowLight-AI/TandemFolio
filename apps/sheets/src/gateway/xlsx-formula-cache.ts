// Modified by TandemFolio contributors to share native formula cache writes with the browser editor.
import { escapeXmlText } from './xlsx-rich-text'
import { childElements } from './xlsx-style-entries'

type CachedValue = string | number | boolean | null

/** Refresh computed values in one worksheet pass. Keep original formula markup and neighboring cells. */
export function patchFormulaCachedValues(
  xml: string,
  values: ReadonlyMap<string, CachedValue>,
): string {
  if (!values.size) return xml
  const cells =
    /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<c(?=[\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(?:\/>|>([\s\S]*?)<\/c>)/g
  return xml.replace(cells, (cell, attributes: string | undefined, body: string | undefined) => {
    if (!attributes || !body) return cell
    const address = /\sr\s*=\s*(["'])([^"']+)\1/
      .exec(attributes)?.[2]
      ?.replaceAll('$', '')
      .toUpperCase()
    if (!address) return cell
    const value = values.get(address)
    if (value === undefined) return cell
    const parts = childElements(body)
    const formula = parts.find((part) => part.name === 'f')
    if (!formula) return cell
    const previous = parts.find((part) => part.name === 'v')
    const type = typeof value === 'boolean' ? ' t="b"' : typeof value === 'string' ? ' t="str"' : ''
    const scalar = typeof value === 'boolean' ? String(Number(value)) : value
    const cache = scalar === null ? '' : '<v>' + escapeXmlText(String(scalar)) + '</v>'
    // The cached value precedes extLst and follows the existing formula.
    const next = previous
      ? body.replace(previous.xml, () => cache)
      : body.replace(formula.xml, () => formula.xml + cache)
    return (
      '<c' + attributes.replace(/\st\s*=\s*(?:"[^"]*"|'[^']*')/, '') + type + '>' + next + '</c>'
    )
  })
}

export function ensureFullCalcOnLoad(workbookXml: string): string {
  if (/<calcPr\b/.test(workbookXml)) {
    return workbookXml.replace(
      /<calcPr\b([^>]*?)(\/?>)/,
      (_full, attributes: string, close: string) => {
        const flag = /(\sfullCalcOnLoad\s*=\s*)(["'])(.*?)\2/
        const next = flag.test(attributes)
          ? attributes.replace(flag, (_, prefix, quote) => prefix + quote + '1' + quote)
          : attributes + ' fullCalcOnLoad="1"'
        return '<calcPr' + next + close
      },
    )
  }
  // In schema order these optional elements occur between sheets and calcPr.
  const anchor = ['definedNames', 'externalReferences', 'sheets']
    .map((tag) => new RegExp('</' + tag + '>|<' + tag + '\\b[^>]*?/>'))
    .find((tag) => tag.test(workbookXml))
  return anchor
    ? workbookXml.replace(anchor, (match) => match + '<calcPr fullCalcOnLoad="1"/>')
    : workbookXml
}
