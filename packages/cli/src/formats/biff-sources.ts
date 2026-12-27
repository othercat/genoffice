import { openOle2Container } from '@genoffice/doc2docx'
import { check } from './recovery-zip'

export type Entry = {
  kind: string
  value: string
  ref?: string
  type?: string
  objectId?: number
  offset?: number
  paragraph?: number
  objectType?: number
}
export type SourceSheet = {
  sheet: string
  sheetIndex: number
  status: string
  formulas: number
  numericCaches?: number
  entries: Entry[]
  skipped: number
}
export function address(row: number, col: number) {
  check(row >= 0 && row < 1048576 && col >= 0 && col < 16384)
  let name = ''
  for (let n = col + 1; n; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  return name + (row + 1)
}
function decode(data: Buffer, wide: number) {
  const value = data.toString(wide ? 'utf16le' : 'latin1')
  check(!/[\ud800-\udfff]/u.test(value))
  return value
}
// BIFF8 SST continuation has a fresh encoding flag only inside character data.
function shared(blocks: Buffer[]) {
  let i = 0,
    p = 8
  const count = blocks[0]!.readUInt32LE(4)
  check(count <= 300000)
  function current() {
    if (p === blocks[i]!.length) {
      i++
      p = 0
    }
    const b = blocks[i]
    check(b)
    return b
  }
  function take(n: number) {
    const b = current()
    check(p + n <= b.length)
    p += n
    return b.subarray(p - n, p)
  }
  const strings: string[] = []
  while (strings.length < count) {
    let left = take(2).readUInt16LE()
    const flags = take(1)[0]!
    check(!(flags & ~13))
    const runs = flags & 8 ? take(2).readUInt16LE() : 0,
      ext = flags & 4 ? take(4).readUInt32LE() : 0
    let value = '',
      wide = flags & 1
    while (left) {
      if (p === blocks[i]!.length) {
        wide = take(1)[0]!
        check(wide <= 1)
      }
      const n = Math.min(left, Math.floor((current().length - p) / (1 + wide)))
      check(n > 0)
      value += decode(take(n * (1 + wide)), wide)
      left -= n
    }
    for (let skip = runs * 4 + ext; skip;) {
      const n = Math.min(skip, current().length - p)
      check(n)
      take(n)
      skip -= n
    }
    strings.push(value)
  }
  check(i === blocks.length - 1 && p === blocks[i]!.length)
  return strings
}
function rk(x: number) {
  const bytes = Buffer.alloc(8)
  bytes.writeInt32LE(x & ~3, 4)
  return (x & 2 ? x >> 2 : bytes.readDoubleLE()) / (x & 1 ? 100 : 1)
}
export function binarySources(bytes: Buffer, cells: boolean) {
  const opened = openOle2Container(bytes)
  check(opened.ok)
  const c = opened.container
  check(!c.streams().some((s) => /(^|\/)(encryptedpackage|encryptioninfo)$/i.test(s)))
  const stream = c.stream('Workbook') ?? c.stream('Book')
  check(stream)
  return biffSheets(Buffer.from(stream), cells)
}
export function biffSheets(book: Buffer, cells: boolean) {
  const sheets = new Map<number, SourceSheet>(),
    names = new Set<string>()
  const sst: Buffer[] = []
  let collecting = false,
    depth = 0,
    globals = true,
    ws: SourceSheet | undefined,
    strings: string[] = [],
    last = 0
  let obj: { objectId: number; objectType: number } | undefined,
    pending: { offset: number; length: number } | undefined
  const seen = new Set<string>(),
    ids = new Set<number>()
  for (let i = 0; i < book.length;) {
    const offset = i,
      tag = book.readUInt16LE(i),
      n = book.readUInt16LE(i + 2)
    i += 4
    check(i + n <= book.length && tag !== 0x2f)
    if (!tag && !n) {
      check(!depth && book.subarray(i).every((x) => !x))
      break
    }
    const b = book.subarray(i, i + n)
    i += n
    if (tag === 0x809) {
      check(b.readUInt16LE() === 0x600 && ++depth <= 32)
      if (depth === 1) {
        if (globals) check(!offset && b.readUInt16LE(2) === 5)
        else {
          ws = sheets.get(offset)
          seen.clear()
          ids.clear()
          obj = undefined
          if (ws) {
            check(b.readUInt16LE(2) === 0x10)
            ws.status = 'ok'
          }
        }
      }
    } else if (tag === 10) {
      check(depth > 0 && !pending)
      if (!--depth) {
        if (globals && cells && sst.length) strings = shared(sst)
        globals = false
        ws = undefined
      }
    } else if (globals && depth === 1) {
      if (tag === 0x85) {
        const start = b.readUInt32LE(),
          len = b[6]!,
          wide = b[7]!
        check(
          len &&
            wide <= 1 &&
            n === 8 + len * (wide + 1) &&
            !sheets.has(start) &&
            sheets.size < 1024,
        )
        const sheet = decode(b.subarray(8), wide)
        check(!names.has(sheet.toLowerCase()))
        names.add(sheet.toLowerCase())
        check(b[5] === 0)
        sheets.set(start, {
          sheet,
          sheetIndex: sheets.size + 1,
          status: 'missing',
          entries: [],
          formulas: 0,
          skipped: 0,
        })
      }
      if (tag === 0xfc) {
        check(!sst.length)
        collecting = true
      } else if (tag !== 60) collecting = false
      if (collecting) sst.push(b)
    } else if (ws && depth === 1) {
      const w = ws
      if (cells) {
        function put(col: number, value: string | number, type: string) {
          const ref = address(b.readUInt16LE(), col)
          check(
            col < 256 && !seen.has(ref) && (typeof value === 'string' || Number.isFinite(value)),
          )
          seen.add(ref)
          if (String(value).trim())
            w.entries.push({ kind: 'cell', ref, type, value: String(value), offset })
        }
        if (tag === 0xfd) {
          check(n === 10)
          const v = strings[b.readUInt32LE(6)]
          check(v !== undefined)
          put(b.readUInt16LE(2), v, 's')
        } else if (tag === 0x203) {
          check(n === 14)
          put(b.readUInt16LE(2), b.readDoubleLE(6), 'n')
        } else if (tag === 0x27e) {
          check(n === 10)
          put(b.readUInt16LE(2), rk(b.readInt32LE(6)), 'n')
        } else if (tag === 0xbd) {
          const start = b.readUInt16LE(2),
            end = b.readUInt16LE(n - 2)
          check(end >= start && n === 6 + 6 * (end - start + 1))
          for (let j = start; j <= end; j++) put(j, rk(b.readInt32LE(6 + 6 * (j - start))), 'n')
        } else if (tag === 6) {
          check(n >= 22)
          w.formulas++
          const ref = address(b.readUInt16LE(), b.readUInt16LE(2))
          check(!seen.has(ref))
          seen.add(ref)
          if (b.readUInt16LE(12) !== 65535 && Number.isFinite(b.readDoubleLE(6)))
            w.numericCaches = (w.numericCaches ?? 0) + 1
        } else if (tag === 0x205 && !b[7]) {
          check(n === 8 && b[6]! <= 1)
          put(b.readUInt16LE(2), b[6]!, 'b')
        } else if ([0x204, 0x205, 0xd6].includes(tag)) w.skipped++
      } else {
        if (pending) {
          if (tag === 60 && b[0]! <= 1 && n === 1 + pending.length * (1 + b[0]!)) {
            const value = decode(b.subarray(1), b[0]!)
            if (value.trim())
              w.entries.push({ kind: 'textObject', value, offset: pending.offset, ...obj })
          } else w.skipped++
          pending = undefined
          obj = undefined
        }
        if (tag === 93) {
          check(n >= 22 && b.readUInt16LE() === 21 && b.readUInt16LE(2) === 18)
          const objectId = b.readUInt16LE(6)
          check(!ids.has(objectId))
          ids.add(objectId)
          obj = { objectId, objectType: b.readUInt16LE(4) }
        } else if (tag === 0x1b6) {
          if (last !== 0xec) obj = undefined
          const length = b.readUInt16LE(10)
          if (length) pending = { offset, length }
        } else if (tag !== 0xec || last !== 93) obj = undefined
      }
    }
    last = tag
  }
  check(!globals && !depth && sheets.size && [...sheets.values()].every((w) => w.status === 'ok'))
  return [...sheets.values()]
}
