// Modified by TandemFolio contributors for native 3D model package coverage.
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  addModel3d,
  createBlankPptx,
  duplicateSlide,
  openPptx,
  savePptx,
  setModel3dView,
  solidPng,
} from '../src/index'
import { wedgeGlb } from './fixtures/model3d-data'

const offset = { x: 1000000, y: 500000, cx: 3000000, cy: 2000000 }

describe('native PowerPoint 3D models', () => {
  it('turns an imported model with an expanded rotation tag and retains its authored camera', async () => {
    const source = await openPptx(await createBlankPptx())
    addModel3d(source, 0, { bytes: wedgeGlb(), ext: 'glb', offset })
    const zip = await JSZip.loadAsync(await savePptx(source))
    const path = 'ppt/slides/slide1.xml'
    const original = await zip.file(path)!.async('string')
    zip.file(
      path,
      original
        .replace(/<a:blip r:embed="([^"]+)"/g, "<a:blip r:embed='$1'")
        .replace('<am3d:rot ax="0" ay="0" az="0"/>', "<am3d:rot ay='120000'></am3d:rot>")
        .replace('<am3d:perspective fov="2700000"/>', '<am3d:perspective fov="1800000"/>'),
    )
    const opened = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const slide = opened.deck.slides[0]!
    const picture = slide.elements.at(-1)!
    expect(picture).toMatchObject({ model3d: { rot: { ax: 0, ay: 120000, az: 0 } } })
    const rot = { ax: 1200000, ay: 0, az: -600000 }
    const poster = solidPng(12, 9, [75, 60, 120])
    expect(
      setModel3dView(opened, slide, picture.id, { rot, poster: { bytes: poster, ext: 'png' } }),
    ).toBe(true)
    const saved = await savePptx(opened)
    const xml = await (await JSZip.loadAsync(saved)).file(path)!.async('string')
    expect(xml.match(/<am3d:rot\b/g)).toHaveLength(1)
    expect(xml).toContain('<am3d:perspective fov="1800000"/>')
    const reopened = await openPptx(saved)
    const restored = reopened.deck.slides[0]!.elements.at(-1)!
    expect(restored).toMatchObject({ model3d: { rot } })
    expect(
      restored.type === 'picture' && Buffer.from(reopened.archive.readBytes(restored.mediaRef)!),
    ).toEqual(poster)
  })

  it('keeps an unsupported binary version as the original poster and payload', async () => {
    const opened = await openPptx(await createBlankPptx())
    const bytes = wedgeGlb()
    bytes.writeUInt32LE(1, 4)
    addModel3d(opened, 0, { bytes, ext: 'glb', offset })
    const saved = await savePptx(opened)
    const reopened = await openPptx(saved)
    const picture = reopened.deck.slides[0]!.elements.at(-1)!
    if (picture.type !== 'picture') throw new Error('Expected the stored poster')
    expect(picture.model3d).toBeUndefined()
    const path = picture.descr?.slice('aislides-3d:'.length)
    expect(path && Buffer.from(reopened.archive.readBytes(path)!)).toEqual(bytes)
  })

  it('upgrades a legacy GLB poster on its first turn, leaving an untouched copy intact', async () => {
    const legacy = await openPptx(await createBlankPptx())
    addModel3d(legacy, 0, {
      bytes: new Uint8Array([0x67, 0x6c, 0x54, 0x46]),
      ext: 'glb',
      offset,
      name: 'Old model',
    })
    duplicateSlide(legacy, 0)
    const old = await JSZip.loadAsync(await savePptx(legacy))
    const part = Object.keys(old.files).find((name) => name.endsWith('.glb'))!
    old.file(part, wedgeGlb())
    const opened = await openPptx(await old.generateAsync({ type: 'uint8array' }))
    const untouched = await JSZip.loadAsync(await savePptx(opened))
    expect(await untouched.file('ppt/slides/slide1.xml')!.async('string')).toBe(
      await old.file('ppt/slides/slide1.xml')!.async('string'),
    )
    const slide = opened.deck.slides[0]!
    const model = slide.elements.at(-1)!
    const rot = { ax: 0, ay: 5400000, az: 0 }
    expect(
      setModel3dView(opened, slide, model.id, {
        rot,
        poster: { bytes: solidPng(9, 6, [90, 40, 210]), ext: 'png' },
      }),
    ).toBe(true)
    const zip = await JSZip.loadAsync(await savePptx(opened))
    expect(await zip.file(slide.path)!.async('string')).toContain(
      '<am3d:rot ax="0" ay="5400000" az="0"/>',
    )
    expect(await zip.file('ppt/slides/slide2.xml')!.async('string')).toBe(
      await old.file('ppt/slides/slide2.xml')!.async('string'),
    )
    expect(Object.keys(zip.files).filter((name) => name.endsWith('.glb'))).toEqual([part])
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      `<Override PartName="/${part}" ContentType="model/gltf.binary"/>`,
    )
    expect(await zip.file(part)!.async('nodebuffer')).toEqual(wedgeGlb())
  })

  it('saves a resized model frame and the picture fallback in the same position', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { slide } = addModel3d(opened, 0, { bytes: wedgeGlb(), ext: 'glb', offset })!
    const model = slide.elements.at(-1)!
    const moved = { x: 220000, y: 345000, cx: 2400000, cy: 3200000 }
    model.transform = { ...model.transform, offset: moved }
    model.dirtyTransform = true
    const saved = await savePptx(opened)
    const xml = await (await JSZip.loadAsync(saved)).file(slide.path)!.async('string')
    expect(xml).toContain(
      '<p:xfrm><a:off x="220000" y="345000"/><a:ext cx="2400000" cy="3200000"/></p:xfrm>',
    )
    expect(xml).toContain(
      '<am3d:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2400000" cy="3200000"/></a:xfrm>',
    )
    expect(xml).toContain('<am3d:objViewport viewportSz="3200000"/>')
    expect((await openPptx(saved)).deck.slides[0]!.elements.at(-1)?.transform.offset).toEqual(moved)
  })

  it('turns only the selected model and preserves the shared model bytes and other slide poster', async () => {
    const opened = await openPptx(await createBlankPptx())
    const bytes = wedgeGlb()
    const original = solidPng(20, 12, [200, 40, 20])
    const poster = solidPng(20, 12, [25, 60, 170])
    addModel3d(opened, 0, { bytes, ext: 'glb', offset, poster: { bytes: original, ext: 'png' } })
    duplicateSlide(opened, 0)
    const slide = opened.deck.slides[0]!
    const model = slide.elements.at(-1)!
    const rot = { ax: 900000, ay: -2700000, az: 0 }
    expect(
      setModel3dView(opened, slide, model.id, { rot, poster: { bytes: poster, ext: 'png' } }),
    ).toBe(true)
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const reopened = await openPptx(saved)
    for (const [index, pictureBytes] of [poster, original].entries()) {
      const s = reopened.deck.slides[index]!
      const pic = s.elements.at(-1)!
      if (pic.type !== 'picture') throw new Error('Expected a native model')
      expect(pic.model3d?.rot).toEqual(index === 0 ? rot : { ax: 0, ay: 0, az: 0 })
      expect(Buffer.from(reopened.archive.readBytes(pic.model3d!.target!)!)).toEqual(bytes)
      expect(Buffer.from(reopened.archive.readBytes(pic.mediaRef)!)).toEqual(pictureBytes)
      const xml = await zip.file(s.path)!.async('string')
      expect(/<am3d:blip r:embed="([^"]+)"/.exec(xml)?.[1]).toBe(
        /<mc:Fallback>[\s\S]*?<a:blip r:embed="([^"]+)"/.exec(xml)?.[1],
      )
    }
  })

  it('stores the GLB and its poster as related parts and reopens the native model', async () => {
    const opened = await openPptx(await createBlankPptx())
    const bytes = wedgeGlb()
    expect(addModel3d(opened, 0, { bytes, ext: 'glb', offset, name: 'Two faces' })).toBeTruthy()
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    expect(xml).toContain('http://schemas.microsoft.com/office/drawing/2017/model3d')
    const modelId = /<am3d:model3d r:embed="([^"]+)"/.exec(xml)![1]!
    const rasterId = /<am3d:blip r:embed="([^"]+)"/.exec(xml)![1]!
    expect(/<mc:Fallback>[\s\S]*?<a:blip r:embed="([^"]+)"/.exec(xml)?.[1]).toBe(rasterId)
    expect(
      rels.match(/<Relationship\s[^>]+/g)?.find((tag) => tag.includes(`Id="${modelId}"`)),
    ).toContain('http://schemas.microsoft.com/office/2017/06/relationships/model3d')
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('model/gltf.binary')
    const reopened = await openPptx(saved)
    const model = reopened.deck.slides[0]!.elements.at(-1)!
    expect(model).toMatchObject({
      type: 'picture',
      name: 'Two faces',
      model3d: { rot: { ax: 0, ay: 0, az: 0 } },
    })
    if (model.type !== 'picture') throw new Error('Expected a native model with a picture fallback')
    expect(Buffer.from(reopened.archive.readBytes(model.model3d!.target!)!)).toEqual(bytes)
    expect(reopened.archive.readBytes(model.mediaRef)).toBeTruthy()
  })
})
