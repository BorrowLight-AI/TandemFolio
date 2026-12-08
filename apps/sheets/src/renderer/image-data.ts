/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { t } from './i18n/locale'

export function stagedImageMediaType(
  name: string,
  data: ArrayBuffer,
): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  const bytes = new Uint8Array(data)
  if (
    name.toLowerCase().endsWith('.png') &&
    bytes.length >= 8 &&
    [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a].every((value, index) => bytes[index] === value)
  ) {
    return 'image/png'
  }
  if (
    /\.jpe?g$/i.test(name) &&
    bytes.length >= 3 &&
    bytes[0] === 0xff &&
    bytes[1] === 0xd8 &&
    bytes[2] === 0xff
  ) {
    return 'image/jpeg'
  }
  if (
    name.toLowerCase().endsWith('.gif') &&
    bytes.length >= 6 &&
    /^GIF8[79]a$/.test(String.fromCharCode(...bytes.subarray(0, 6)))
  ) {
    return 'image/gif'
  }
  return null
}

export async function stagedImagePayload(
  data: ArrayBuffer,
  mediaType: 'image/png' | 'image/jpeg' | 'image/gif',
  requireDecode = false,
): Promise<{ dataUrl: string; width: number; height: number }> {
  const blob = new Blob([data], { type: mediaType })
  const dataUrl = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader()
    reader.onerror = () => reject(new Error('The staged image could not be decoded.'))
    reader.onload = () =>
      typeof reader.result === 'string'
        ? resolve(reader.result)
        : reject(new Error('The staged image could not be decoded.'))
    reader.readAsDataURL(blob)
  })
  const dimensions = await new Promise<{ width: number; height: number }>((resolve, reject) => {
    const image = new Image()
    image.onload = () => resolve({ width: image.naturalWidth, height: image.naturalHeight })
    image.onerror = () =>
      requireDecode
        ? reject(new Error('The picture could not be decoded.'))
        : resolve({ width: 480, height: 320 })
    image.src = dataUrl
  })
  return { dataUrl, ...dimensions }
}

export function decodeImageBase64(base64: string): ArrayBuffer {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index)
  return bytes.buffer
}

export async function readPictureFile(name: string, data: ArrayBuffer) {
  const mediaType = stagedImageMediaType(name, data)
  if (!mediaType || data.byteLength > 20_971_520) throw new Error(t('appPictureBadType'))
  const { dataUrl, width, height } = await stagedImagePayload(data, mediaType, true)
  return {
    kind: 'inline' as const,
    mediaType,
    name,
    base64: dataUrl.slice(dataUrl.indexOf(',') + 1),
    widthPx: width,
    heightPx: height,
  }
}
