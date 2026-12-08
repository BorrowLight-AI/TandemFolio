import { Buffer } from 'node:buffer'

/** Two differently colored faces with a non-square front view. */
export const wedgePositions = Buffer.from(
  new Float32Array([
    -1, -0.5, 0, 1, -0.5, 0, -0.5, 0.75, 0, -1, -0.5, 0, -0.5, 0.75, 0, -1, -0.5, -0.8,
  ]).buffer,
)

export const wedgeScene = {
  asset: { version: '2.0' },
  scene: 0,
  scenes: [{ nodes: [0] }],
  nodes: [{ mesh: 0 }],
  meshes: [
    {
      primitives: [
        { attributes: { POSITION: 0 }, material: 0 },
        { attributes: { POSITION: 1 }, material: 1 },
      ],
    },
  ],
  accessors: [
    {
      bufferView: 0,
      componentType: 5126,
      count: 3,
      type: 'VEC3',
      min: [-1, -0.5, 0],
      max: [1, 0.75, 0],
    },
    {
      bufferView: 1,
      componentType: 5126,
      count: 3,
      type: 'VEC3',
      min: [-1, -0.5, -0.8],
      max: [-0.5, 0.75, 0],
    },
  ],
  materials: [
    [1, 0.05, 0.02, 1],
    [0.02, 0.15, 1, 1],
  ].map((baseColorFactor) => ({
    doubleSided: true,
    pbrMetallicRoughness: { baseColorFactor, metallicFactor: 0, roughnessFactor: 0.8 },
  })),
  bufferViews: [0, 36].map((byteOffset) => ({
    buffer: 0,
    byteOffset,
    byteLength: 36,
    target: 34962,
  })),
  buffers: [{ byteLength: wedgePositions.length }],
}

export function wedgeGlb(): Buffer {
  const json = Buffer.from(JSON.stringify(wedgeScene))
  const padded = Buffer.alloc(Math.ceil(json.length / 4) * 4, 0x20)
  json.copy(padded)
  const header = Buffer.alloc(20)
  header.write('glTF')
  header.writeUInt32LE(2, 4)
  header.writeUInt32LE(28 + padded.length + wedgePositions.length, 8)
  header.writeUInt32LE(padded.length, 12)
  header.write('JSON', 16)
  const binaryChunk = Buffer.alloc(8)
  binaryChunk.writeUInt32LE(wedgePositions.length)
  binaryChunk.write('BIN', 4)
  return Buffer.concat([header, padded, binaryChunk, wedgePositions])
}
