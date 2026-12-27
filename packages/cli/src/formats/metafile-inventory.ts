import { PNG } from 'pngjs'
import { inflateSync } from 'node:zlib'
import { check } from './recovery-zip'

// Inspect record headers and raw DIB pixels only. Never play back GDI commands or interpret escapes.
export function metafileInventory() {
  const bitmaps: Buffer[] = []
  const stats = {
    commentBytes: 0,
    emfPlus: 0,
    lastBoundsSize: [0, 0],
    crossedDiagonals: 0,
    emfRecords: {} as Record<number, number>,
    verified: 0,
    unsupported: 0,
    textRecords: 0,
    bitmapRecords: 0,
  }
  let budget = 32 * 1024 * 1024
  function inspect(kind: number, instance: number, body: Buffer) {
    try {
      const emf = kind === 0xf01a
      const uid =
        instance === (emf ? 0x3d4 : 0x216) ? 16 : instance === (emf ? 0x3d5 : 0x217) ? 32 : 0
      check(uid && body.length >= uid + 34)
      const length = body.readUInt32LE(uid),
        packed = body.readUInt32LE(uid + 28)
      const compression = body[uid + 32]
      check(
        length &&
          length <= budget &&
          length <= packed * 200 &&
          packed === body.length - uid - 34 &&
          body[uid + 33] === 254,
      )
      budget -= length
      let data: Buffer = body.subarray(uid + 34)
      if (compression === 0) {
        const result = inflateSync(data, { info: true, maxOutputLength: length }) as unknown as {
          buffer: Buffer
          engine: { bytesWritten: number }
        }
        check(result.engine.bytesWritten === packed)
        data = result.buffer
      } else check(compression === 254)
      check(data.length === length)
      const pending: Buffer[] = []
      const hist: Record<number, number> = {}
      const points: number[][] = []
      let commentBytes = 0,
        emfPlus = 0
      let i = 0,
        records = 0,
        text = 0,
        bitmap = 0,
        eof = false
      if (emf)
        check(
          data.readUInt32LE(0) === 1 &&
            data.readUInt32LE(40) === 0x464d4520 &&
            data.readUInt32LE(48) === length,
        )
      else {
        i = data.readUInt32LE(0) === 0x9ac6cdd7 ? 22 : 0
        check(
          [1, 2].includes(data.readUInt16LE(i)) &&
            data.readUInt16LE(i + 2) === 9 &&
            data.readUInt32LE(i + 6) * 2 === length - i,
        )
        i += 18
      }
      while (i < length) {
        check(!eof && ++records <= 200000)
        const t = emf ? data.readUInt32LE(i) : data.readUInt16LE(i + 4)
        const n = emf ? data.readUInt32LE(i + 4) : data.readUInt32LE(i) * 2
        check(n >= (emf ? 8 : 6) && (!emf || n % 4 === 0) && i + n <= length)
        if (emf) {
          const key = t <= 122 ? t : 0
          hist[key] = (hist[key] ?? 0) + 1
          if (t === 1) check(i === 0 && n >= 88)
          if (t === 70) {
            check(n >= 12)
            const size = data.readUInt32LE(i + 8)
            check(size <= n - 12)
            commentBytes += size
            if (size >= 4 && data.readUInt32LE(i + 12) === 0x2b464d45) emfPlus++
          }
          if ((t === 27 || t === 54) && points.length < 5) {
            check(n === 16)
            points.push([t, data.readInt32LE(i + 8), data.readInt32LE(i + 12)])
          }
        }
        if ((emf ? [83, 84, 96, 97, 108] : [0x521, 0xa32]).includes(t)) text++
        if (
          (emf
            ? [76, 77, 78, 79, 80, 81, 114, 116]
            : [0x922, 0xb23, 0xd33, 0xf43, 0x940, 0xb41]
          ).includes(t)
        )
          bitmap++
        // META_DIBSTRETCHBLT with SRCCOPY and a plain 24-bit BITMAPINFOHEADER.
        if (!emf && t === 0xb41 && n >= 66 && data.readUInt32LE(i + 6) === 0xcc0020) {
          const dib = data.subarray(i + 26, i + n)
          const w = dib.readInt32LE(4),
            h = dib.readInt32LE(8)
          if (
            dib.readUInt32LE(0) === 40 &&
            w > 0 &&
            h > 0 &&
            w * h <= 4000000 &&
            dib.readUInt16LE(12) === 1 &&
            dib.readUInt16LE(14) === 24 &&
            dib.readUInt32LE(16) === 0 &&
            dib.readUInt32LE(32) === 0 &&
            dib.length === 40 + Math.ceil((w * 3) / 4) * 4 * h &&
            [0, dib.length - 40].includes(dib.readUInt32LE(20))
          )
            pending.push(dib)
        }
        eof = t === (emf ? 14 : 0)
        i += n
      }
      check(eof && (!emf || records === data.readUInt32LE(52)))
      check(bitmaps.length + pending.length <= 1000)
      bitmaps.push(...pending)
      stats.verified++
      if (emf) {
        stats.commentBytes += commentBytes
        stats.emfPlus += emfPlus
        stats.lastBoundsSize = [
          data.readInt32LE(16) - data.readInt32LE(8) + 1,
          data.readInt32LE(20) - data.readInt32LE(12) + 1,
        ]
        // Compare raw endpoints only. No transforms, playback, escapes or comment decoding.
        const [a, b, c, d] = points
        if (
          points.length === 4 &&
          a &&
          b &&
          c &&
          d &&
          a[0] === 27 &&
          b[0] === 54 &&
          c[0] === 27 &&
          d[0] === 54 &&
          a[1] !== b[1] &&
          a[2] !== b[2] &&
          ((a[1] === c[1] && b[1] === d[1] && a[2] === d[2] && b[2] === c[2]) ||
            (a[1] === d[1] && b[1] === c[1] && a[2] === c[2] && b[2] === d[2]))
        )
          stats.crossedDiagonals++
      }
      for (const [k, v] of Object.entries(hist))
        stats.emfRecords[+k] = (stats.emfRecords[+k] ?? 0) + v
      stats.textRecords += text
      stats.bitmapRecords += bitmap
    } catch {
      stats.unsupported++
    }
  }
  return { stats, inspect, bitmaps }
}

// Only called on a validated bottom-up RGB bitmap from metafileInventory.
export function dibPng(dib: Buffer) {
  const width = dib.readInt32LE(4),
    height = dib.readInt32LE(8)
  const png = new PNG({ width, height })
  const stride = Math.ceil((width * 3) / 4) * 4
  for (let y = 0; y < height; y++) {
    let src = 40 + (height - 1 - y) * stride
    for (let x = 0; x < width; x++, src += 3) {
      const dst = 4 * (y * width + x)
      png.data[dst] = dib[src + 2]!
      png.data[dst + 1] = dib[src + 1]!
      png.data[dst + 2] = dib[src]!
      png.data[dst + 3] = 255
    }
  }
  return PNG.sync.write(png)
}
