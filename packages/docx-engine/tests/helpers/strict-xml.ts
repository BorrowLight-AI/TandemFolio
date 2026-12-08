// Modified by TandemFolio contributors for native DOCX editing and round-trip fidelity.
import { XMLValidator } from 'fast-xml-parser'
import JSZip from 'jszip'

/** Report malformed XML in the OOXML package written by the editor. */
export async function packageXmlProblems(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes)
  const problems: string[] = []
  for (const part of Object.values(zip.files)) {
    if (part.dir || !/\.(xml|rels)$/.test(part.name)) continue
    const result = XMLValidator.validate(await part.async('string'))
    if (result !== true) problems.push(part.name + ': ' + result.err.msg)
  }
  return problems
}
