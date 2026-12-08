import { Buffer } from 'node:buffer'

/** A short, independently decodable 8 kHz mono PCM tone. */
export function narrationWav(milliseconds: number, frequency = 440): Buffer {
  const samples = milliseconds * 8
  const data = Buffer.alloc(44 + samples * 2)
  data.write('RIFF', 0)
  data.writeUInt32LE(data.length - 8, 4)
  data.write('WAVEfmt ', 8)
  data.writeUInt32LE(16, 16)
  data.writeUInt16LE(1, 20)
  data.writeUInt16LE(1, 22)
  data.writeUInt32LE(8000, 24)
  data.writeUInt32LE(16000, 28)
  data.writeUInt16LE(2, 32)
  data.writeUInt16LE(16, 34)
  data.write('data', 36)
  data.writeUInt32LE(samples * 2, 40)
  for (let i = 0; i < samples; i++) {
    data.writeInt16LE(
      Math.round(16000 * Math.sin((2 * Math.PI * frequency * i) / 8000)),
      44 + 2 * i,
    )
  }
  return data
}
