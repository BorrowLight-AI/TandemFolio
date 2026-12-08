// Modified by TandemFolio contributors. A small Office-style native diagram for round-trip tests.
import JSZip from 'jszip'
import { createBlankPptx } from '../../src/blank'

export async function nativeDiagramFixture() {
  const zip = await JSZip.loadAsync(await createBlankPptx())
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const d = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const title = 'urn:microsoft.com/office/officeart/2005/8/layout/process1'
  const frame =
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="99" name="Process"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="2743200"/></p:xfrm><a:graphic><a:graphicData uri="' +
    d +
    '"><dgm:relIds xmlns:dgm="' +
    d +
    '" xmlns:r="' +
    r +
    '" r:dm="rIdDm" r:lo="rIdLo" r:cs="rIdCs" r:qs="rIdQs"/></a:graphicData></a:graphic></p:graphicFrame>'
  const slide = 'ppt/slides/slide1.xml',
    rels = 'ppt/slides/_rels/slide1.xml.rels'
  zip.file(
    slide,
    (await zip.file(slide)!.async('string')).replace('</p:spTree>', frame + '</p:spTree>'),
  )
  const data =
    '<dgm:dataModel xmlns:dgm="' +
    d +
    '" xmlns:a="' +
    a +
    '" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"><dgm:ptLst>' +
    '<dgm:pt modelId="root" type="doc"><dgm:prSet loTypeId="' +
    title +
    '"/></dgm:pt>' +
    ['Plan', 'Ship']
      .map(
        (v, i) =>
          '<dgm:pt modelId="item' +
          i +
          '"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>' +
          v +
          '</a:t></a:r></a:p></dgm:t></dgm:pt>',
      )
      .join('') +
    '</dgm:ptLst><dgm:cxnLst>' +
    [0, 1]
      .map(
        (i) =>
          '<dgm:cxn modelId="cxn' +
          i +
          '" srcId="root" destId="item' +
          i +
          '" srcOrd="' +
          i +
          '" destOrd="0"/>',
      )
      .join('') +
    '</dgm:cxnLst><dgm:extLst><a:ext uri="{C8F10D2D-08D3-4e94-A12A-3B13BE95A9CB}"><dsp:dataModelExt relId="rIdDraw"/></a:ext></dgm:extLst></dgm:dataModel>'
  const diagramFiles = [
    [
      'Dm',
      'data',
      'diagramData',
      data.replace(
        /\b(?:root|item[01]|cxn[01])\b/g,
        (id) =>
          '{71BD999B-09E6-4F7F-AB0B-00000000000' +
          ['root', 'item0', 'item1', 'cxn0', 'cxn1'].indexOf(id) +
          '}',
      ),
    ],
    [
      'Lo',
      'layout',
      'diagramLayout',
      '<dgm:layoutDef xmlns:dgm="' +
        d +
        '" uniqueId="' +
        title +
        '"><dgm:title val="Basic Process"/><dgm:layoutNode name="diagram"/></dgm:layoutDef>',
    ],
    [
      'Cs',
      'colors',
      'diagramColors',
      '<dgm:colorsDef xmlns:dgm="' +
        d +
        '" xmlns:a="' +
        a +
        '" uniqueId="urn:example:accent"><dgm:styleLbl name="node1"><dgm:fillClrLst><a:schemeClr val="accent1"/></dgm:fillClrLst></dgm:styleLbl></dgm:colorsDef>',
    ],
    [
      'Qs',
      'quickStyle',
      'diagramQuickStyle',
      '<dgm:styleDef xmlns:dgm="' + d + '" uniqueId="urn:example:style"/>',
    ],
    [
      'Draw',
      'drawing',
      'diagramDrawing',
      '<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="' +
        a +
        '"><dsp:spTree/></dsp:drawing>',
    ],
  ] as const
  let relationships = await zip.file(rels)!.async('text'),
    types = await zip.file('[Content_Types].xml')!.async('text')
  for (const [id, name, type, xml] of diagramFiles) {
    const part = 'ppt/diagrams/' + name + '1.xml'
    zip.file(part, xml)
    relationships = relationships.replace(
      '</Relationships>',
      '<Relationship Id="rId' +
        id +
        '" Type="' +
        (name === 'drawing' ? 'http://schemas.microsoft.com/office/2007/relationships' : r) +
        '/' +
        type +
        '" Target="../diagrams/' +
        name +
        '1.xml"/></Relationships>',
    )
    const mime =
      name === 'drawing'
        ? 'vnd.ms-office.drawingml.diagramDrawing+xml'
        : 'vnd.openxmlformats-officedocument.drawingml.diagram' +
          ({ data: 'Data', layout: 'Layout', colors: 'Colors', quickStyle: 'Style' } as const)[
            name
          ] +
          '+xml'
    types = types.replace(
      '</Types>',
      '<Override PartName="/' + part + '" ContentType="application/' + mime + '"/></Types>',
    )
  }
  zip.file(rels, relationships)
  zip.file('[Content_Types].xml', types)
  return zip.generateAsync({ type: 'nodebuffer' })
}
