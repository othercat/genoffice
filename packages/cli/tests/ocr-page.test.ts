import { it, expect } from 'vitest'
import { officeArtImages, workbookDrawings } from '../src/formats/ocr-page'

function record(kind: number, part: Buffer) {
  const h = Buffer.alloc(8)
  h.writeUInt16LE(kind, 2)
  h.writeUInt32LE(part.length, 4)
  return Buffer.concat([h, part])
}
function biff(kind: number, part: Buffer) {
  const h = Buffer.alloc(4)
  h.writeUInt16LE(kind)
  h.writeUInt16LE(part.length, 2)
  return Buffer.concat([h, part])
}
it('reads only OfficeArt raster payloads and joins BIFF continuations', () => {
  const payload = Buffer.from('synthetic')
  const blip = record(0xf01e, Buffer.concat([Buffer.alloc(17), payload]))
  const drawing = record(
    0xf000,
    record(0xf001, record(0xf007, Buffer.concat([Buffer.alloc(36), blip]))),
  )
  const parts = [
    biff(0xeb, drawing.subarray(0, 12)),
    biff(0x3c, drawing.subarray(12)),
    biff(0xa, Buffer.alloc(0)),
  ]
  expect(officeArtImages(blip)).toEqual([payload])
  expect(workbookDrawings(Buffer.concat(parts))).toEqual([payload])
  expect(() => workbookDrawings(Buffer.concat([biff(0x2f, Buffer.alloc(2)), ...parts]))).toThrow()
  expect(() => officeArtImages(blip.subarray(0, -1))).toThrow()
  expect(officeArtImages(record(0xf01a, blip))).toEqual([])
})
