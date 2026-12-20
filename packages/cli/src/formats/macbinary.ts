import { hasOle2Signature } from '@genoffice/doc2docx'

/** MacBinary III has a 128-byte header, then data and resource forks, each
 * padded to a multiple of 128 bytes. No file names are used as paths. */
export function macBinaryDataLength(head: Uint8Array, size: number): number | undefined {
  if (
    head.length < 136 ||
    head[0] !== 0 ||
    !head[1] ||
    head[1] > 63 ||
    head[74] !== 0 ||
    head[82] !== 0 ||
    head.subarray(2, 2 + head[1]).includes(0)
  )
    return
  const header = new DataView(head.buffer, head.byteOffset, head.byteLength)
  const data = header.getUint32(83),
    resource = header.getUint32(87)
  const padded = (n: number) => Math.ceil(n / 128) * 128
  if (header.getUint32(102) !== 0x6d42494e || header.getUint16(120) !== 0) return // mBIN, no secondary header
  if (data < 8 || 128 + padded(data) + padded(resource) !== size) return
  return data
}

export function legacyDataFork(input: Uint8Array): Uint8Array {
  if (input.length > 256 * 1024 * 1024) return input
  const length = macBinaryDataLength(input, input.length)
  if (length === undefined) return input
  const data = input.subarray(128, 128 + length)
  return hasOle2Signature(data) ? data : input
}
