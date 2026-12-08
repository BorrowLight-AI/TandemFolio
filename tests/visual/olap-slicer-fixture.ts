import type JSZip from 'jszip'

/** Replace one native worksheet control with a saved external cube view on its second level. */
export async function installCachedOlapView(zip: JSZip, name: string, cacheName: string, cachePath: string) {
  const viewsPath = 'xl/slicers/slicer1.xml'
  const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
  const view = `<x14:slicer cache="${cacheName}" name="${name}" caption="Cube regions" level="1" rowHeight="180000"><x14:extLst><x14:ext uri="display"><display:layout/></x14:ext></x14:extLst></x14:slicer>`
  const hierarchy = [
    `<x14:slicerCacheDefinition xmlns:x14="${ns}" name="${cacheName}" sourceName="[Geo].[Area]">`,
    '<x14:data><x14:olap pivotCacheId="701"><x14:levels count="2">',
    '<x14:level uniqueName="[Geo].[Country]" sourceCaption="Country" count="1"><x14:ranges>',
    '<x14:range startItem="0"><x14:i n="[Geo].[CA]" c="Canada"/></x14:range></x14:ranges></x14:level>',
    '<x14:level uniqueName="[Geo].[City]" sourceCaption="City" count="1002"><x14:ranges><x14:range startItem="1000">',
    '<x14:i n="[Geo].&amp;[MTL]" c="Montréal"><x14:p n="[Geo].[CA]"/></x14:i>',
    '<x14:i n="[Geo].&amp;[TO]" c="Toronto" nd="1"><x14:p n="[Geo].[CA]"/></x14:i>',
    '</x14:range></x14:ranges></x14:level></x14:levels>',
    '<x14:selections count="1"><x14:selection n="[Geo].&amp;[MTL]"><x14:p n="[Geo].[CA]"/></x14:selection></x14:selections>',
    '</x14:olap></x14:data></x14:slicerCacheDefinition>',
  ].join('')
  const original = await zip.file(viewsPath)!.async('string')
  const replacement = original.replace(/<slicer\b[^>]*\/>/g, tag => tag.includes(` name="${name}"`) ? view : tag)
  if (replacement === original) throw new Error('Missing native slicer in the test workbook: ' + name)
  zip.file(viewsPath, replacement.replace('<slicers ', `<x14:slicers xmlns:x14="${ns}" xmlns:display="urn:display" `)
    .replace('</slicers>', '</x14:slicers>'))
  zip.file(cachePath, hierarchy)
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const connectionPath = 'xl/connections.xml'
  const connection = `<connections xmlns="${main}"><connection id="70" name="Region cube" type="5" refreshedVersion="5"><dbPr connection="Provider=MSOLAP;Data Source=regions.example.invalid;Initial Catalog=Regions" command="Regions" commandType="1"/><olapPr/></connection></connections>`
  zip.file(connectionPath, connection)
  const definitionPath = 'xl/pivotCache/pivotCacheDefinition701.xml'
  zip.file(definitionPath, `<pivotCacheDefinition xmlns="${main}"><cacheSource type="external" connectionId="70"/><cacheFields count="1"><cacheField name="[Geo].[Area]" hierarchy="0"/></cacheFields><extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="${ns}"><x14:pivotCacheDefinition pivotCacheId="701" slicerData="1"/></ext></extLst></pivotCacheDefinition>`)
  const book = 'xl/workbook.xml', rels = 'xl/_rels/workbook.xml.rels', types = '[Content_Types].xml'
  zip.file(book, (await zip.file(book)!.async('string')).replace('</pivotCaches>', '<pivotCache cacheId="701" r:id="cubeDef"/></pivotCaches>'))
  zip.file(rels, (await zip.file(rels)!.async('string')).replace('</Relationships>',
    `<Relationship Id="cubeDef" Type="${rel}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition701.xml"/><Relationship Id="cubeSource" Type="${rel}/connections" Target="connections.xml"/></Relationships>`))
  zip.file(types, (await zip.file(types)!.async('string')).replace('</Types>',
    `<Override PartName="/${connectionPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/><Override PartName="/${definitionPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>`))
  return { view, hierarchy, viewsPath, cachePath, connection, connectionPath }
}
