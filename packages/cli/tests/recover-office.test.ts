import { readFileSync, writeFileSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { afterAll, expect, it } from 'vitest'
import JSZip from 'jszip'
import { PNG } from 'pngjs'
import { recoverOffice } from '../src/formats/recover-office'
import { metafileInventory, dibPng } from '../src/formats/metafile-inventory'
import { tempDir } from './helpers'

const dir = tempDir()
afterAll(() => rmSync(dir, { recursive: true, force: true }))
const base = 'http://schemas.openxmlformats.org/'
const x = base + 'spreadsheetml/2006/main',
  r = base + 'officeDocument/2006/relationships'
const a = base + 'drawingml/2006/main',
  p = base + 'presentationml/2006/main'
function rels(kind: string, target: string) {
  return (
    '<Relationships xmlns="' +
    base +
    'package/2006/relationships"><Relationship Id="r1" Type="' +
    r +
    '/' +
    kind +
    '" Target="' +
    target +
    '"/></Relationships>'
  )
}
function book() {
  const z = new JSZip()
  z.file('_rels/.rels', rels('officeDocument', 'xl/workbook.xml'))
  z.file(
    '[Content_Types].xml',
    '<Types xmlns="' +
      base +
      'package/2006/content-types">' +
      ['workbook', 'worksheets/sheet1']
        .map(
          (n, i) =>
            '<Override PartName="/xl/' +
            n +
            '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
            (i ? 'worksheet' : 'sheet.main') +
            '+xml"/>',
        )
        .join('') +
      '</Types>',
  )
  z.file(
    'xl/workbook.xml',
    '<workbook xmlns="' +
      x +
      '" xmlns:r="' +
      r +
      '"><sheets><sheet r:id="r1"/></sheets></workbook>',
  )
  z.file('xl/_rels/workbook.xml.rels', rels('worksheet', 'worksheets/sheet1.xml'))
  z.file(
    'xl/worksheets/sheet1.xml',
    '<worksheet xmlns="' +
      x +
      '"><sheetData><row><c t="inlineStr"><is><t>字😀Z</t></is></c><c><f>1</f><v>1</v></c></row></sheetData></worksheet>',
  )
  return z
}
async function local(z: JSZip) {
  const bytes = await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  return bytes.subarray(0, bytes.readUInt32LE(bytes.length - 6))
}
function read(b: Buffer, ext = 'xlsx', flags: Record<string, string> = {}) {
  const path = join(dir, 'sample.' + ext)
  writeFileSync(path, b)
  try {
    return recoverOffice(path, { recover: 'zip', ...flags }).detail
  } finally {
    expect(readFileSync(path).equals(b)).toBe(true)
  }
}
it('uses verified local records and linked sheets, paginates by code point and skips formulas', async () => {
  const b = await local(book())
  expect(read(b, 'xlsx', { 'text-limit': '2' })).toMatchObject({
    incomplete: true,
    text: '字😀',
    nextOffset: 2,
  })
  expect(read(b, 'xlsx', { 'text-offset': '2' })).toMatchObject({ text: 'Z', nextOffset: null })
})
it('rejects CRC, flags, inflated lengths, duplicates, traversal, and ambiguous boundaries', async () => {
  const b = await local(book())
  for (const at of [6, 14, 18, 22]) {
    const bad = Buffer.from(b)
    bad[at] = bad[at]! ^ 1
    expect(() => read(bad)).toThrow()
  }
  for (const bad of [
    Buffer.concat([b, b]),
    await local(book().file('../unsafe', 'a', { createFolders: false })),
    b.subarray(0, -2),
    Buffer.concat([b, Buffer.from('extra')]),
  ])
    expect(() => read(bad)).toThrow()
})
it('rejects untrusted XML, external targets and missing membership', async () => {
  for (const z of [
    book().file('xl/workbook.xml', '<!DOCTYPE workbook><workbook/>'),
    book().file(
      'xl/_rels/workbook.xml.rels',
      rels('worksheet', 'https://invalid.invalid').replace(
        '<Relationship Id',
        '<Relationship TargetMode="External" Id',
      ),
    ),
    book().remove('_rels/.rels'),
    book().file('xl/workbook.xml', '<x>'),
  ]) {
    const b = await local(z)
    expect(() => read(b)).toThrow()
  }
})
it('keeps isolated slide candidates separate when the final part is truncated', async () => {
  const z = new JSZip()
    .file(
      'ppt/slides/slide1.xml',
      '<p:sld xmlns:p="' +
        p +
        '" xmlns:a="' +
        a +
        '"><p:cSld><p:spTree><a:p><a:r><a:t>Demo</a:t></a:r></a:p></p:spTree></p:cSld></p:sld>',
    )
    .file('ppt/media/last.png', 'incomplete')
  expect(read((await local(z)).subarray(0, -2), 'pptx')).toMatchObject({
    text: '',
    candidateText: 'Demo',
    truncated: true,
  })
})
it('extracts comment text only through worksheet relationships, leaves binaries opaque', async () => {
  const z = book()
    .file('xl/worksheets/_rels/sheet1.xml.rels', rels('comments', '../comments1.xml'))
    .file(
      'xl/comments1.xml',
      '<comments xmlns="' +
        x +
        '"><commentList><comment><text><r><t>note</t></r></text></comment></commentList></comments>',
    )
    .file('xl/vbaProject.bin', 'opaque')
    .file('xl/media/a.png', 'opaque')
  expect(
    read(await z.generateAsync({ type: 'nodebuffer' }), 'xlsm', { recover: 'objects' }),
  ).toMatchObject({ text: 'note', counts: { comments: 1, media: 1, macros: 1 } })
})
it('accepts bounded raw WMF pixels only after EOF and record checks', () => {
  const b = Buffer.alloc(50 + 18 + 70 + 6)
  b.writeUInt32LE(94, 16)
  b.writeUInt32LE(94, 44)
  b[48] = 254
  b[49] = 254
  b[50] = 1
  b[52] = 9
  b[56] = 47
  b[68] = 35
  b.writeUInt16LE(0xb41, 72)
  b.writeUInt32LE(0xcc0020, 74)
  b[94] = 40
  b[98] = 1
  b[102] = 1
  b[106] = 1
  b[108] = 24
  b[136] = 255
  b[138] = 3
  const m = metafileInventory()
  m.inspect(0xf01b, 0x216, b)
  expect(PNG.sync.read(dibPng(m.bitmaps[0]!)).data).toEqual(Buffer.from([255, 0, 0, 255]))
  b[138] = 0
  m.inspect(0xf01b, 0x216, b)
  expect(m.stats.unsupported).toBe(1)
  expect(m.bitmaps).toHaveLength(1)
})

it('accepts only referenced legacy Numbers strings and rejects broken offsets and links', async () => {
  function uint(n: number): number[] {
    return n < 128 ? [n] : [128 + (n % 128), ...uint(Math.floor(n / 128))]
  }
  function field(k: number, v: number | Buffer): Buffer {
    return typeof v === 'number'
      ? Buffer.from([8 * k, ...uint(v)])
      : Buffer.concat([Buffer.from([8 * k + 2, ...uint(v.length)]), v])
  }
  const ref = (k: number, id: number) => field(k, field(1, id))
  function message(id: number, t: number, data: Buffer) {
    const h = Buffer.concat([
      field(1, id),
      field(2, Buffer.concat([field(1, t), field(3, data.length)])),
    ])
    return Buffer.concat([Buffer.from(uint(h.length)), h, data])
  }
  const offsets = Buffer.alloc(510, 255),
    cell = Buffer.alloc(28)
  offsets.writeUInt16LE(0)
  cell[0] = 3
  cell[2] = 3
  cell[4] = 0x96
  cell.writeUInt32LE(7, 24)
  const entry = (id: number, s: string) =>
    field(3, Buffer.concat([field(1, id), field(3, Buffer.from(s))]))
  async function read() {
    const row = Buffer.concat([field(1, 0), field(2, 1), field(3, cell), field(4, offsets)])
    const store = Buffer.concat([field(3, field(1, ref(2, 5))), ref(4, 6)])
    const payload = Buffer.concat([
      message(1, 1, ref(1, 2)),
      message(2, 2, ref(2, 3)),
      message(3, 6000, ref(2, 4)),
      message(4, 6001, Buffer.concat([field(4, store), field(6, 1), field(7, 1)])),
      message(5, 6002, field(5, row)),
      message(6, 6005, Buffer.concat([field(1, 1), entry(7, '正文'), entry(8, 'unused')])),
    ])
    const prefix = Buffer.from([0, 0, 0, 0, ...uint(payload.length), 244, 0, 0])
    prefix.writeUInt16LE(payload.length - 1, prefix.length - 2)
    prefix.writeUIntLE(payload.length + prefix.length - 4, 1, 3)
    const z = new JSZip()
    for (const k of ['Metadata/Properties.plist', 'Metadata/DocumentIdentifier']) z.file(k, 'x')
    z.file('Index/Metadata.iwa', Buffer.from([0, 12, 0, 0, 10, 36, 8, 8, 7, 18, 4, 8, 9, 24, 1, 0]))
    z.file('Index/Document.iwa', Buffer.concat([prefix, payload]))
    const file = join(dir, 'legacy.xlsx')
    writeFileSync(file, await z.generateAsync({ type: 'nodebuffer' }))
    return recoverOffice(file, { recover: 'objects' }).detail
  }
  expect((await read()).text).toBe('正文')
  offsets.writeUInt16LE(1)
  expect((await read()).text).toBe('')
  offsets.writeUInt16LE(0)
  cell.writeUInt32LE(9, 24)
  expect((await read()).text).toBe('')
})

it('isolates bad references and accepts only count-verified shared string boundaries', async () => {
  const z = book()
  z.file(
    'xl/workbook.xml',
    '<workbook xmlns="' +
      x +
      '" xmlns:r="' +
      r +
      '"><sheets><sheet name="A" r:id="r1"/><sheet name="B" r:id="r2"/></sheets></workbook>',
  )
  for (const [file, closing, extra] of [
    [
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      '<Relationship Id="ss" Type="' +
        r +
        '/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="r2" Type="' +
        r +
        '/worksheet" Target="worksheets/sheet2.xml"/>',
    ],
    [
      '[Content_Types].xml',
      '</Types>',
      ['sharedStrings', 'worksheets/sheet2']
        .map(
          (name, i) =>
            '<Override PartName="/xl/' +
            name +
            '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
            (i ? 'worksheet' : 'sharedStrings') +
            '+xml"/>',
        )
        .join(''),
    ],
  ] as const)
    z.file(file, (await z.file(file)!.async('string')).replace(closing, extra + closing))
  const sst = '<sst xmlns="' + x + '" uniqueCount="2"><si><t>a</t><si><t>b</t></si></sst>'
  z.file('xl/sharedStrings.xml', sst)
  z.file(
    'xl/worksheets/sheet2.xml',
    '<worksheet xmlns="' +
      x +
      '"><sheetData><row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2" t="s"><v>1</v></c><c r="C2"><f>1</f><v>1</v></c></row></sheetData></worksheet>',
  )
  const bytes = await z.generateAsync({ type: 'nodebuffer' })
  expect(read(bytes, 'xlsx', { recover: 'cells', 'text-limit': '1' })).toMatchObject({
    text: '',
    repaired: 1,
    nextOffset: 1,
    records: [{ ref: 'A2', value: 'a', sheet: 'B' }],
    sheets: [
      { status: 'cell', count: 0 },
      { status: 'ok', count: 2, formulas: 1 },
    ],
  })
  expect(read(bytes, 'xlsx', { recover: 'cells', 'text-offset': '1' })).toMatchObject({
    nextOffset: null,
    records: [{ ref: 'B2', value: 'b' }],
  })
  z.file('xl/sharedStrings.xml', sst.replace('Count="2"', 'Count="3"'))
  const bad = await z.generateAsync({ type: 'nodebuffer' })
  expect(() => read(bad, 'xlsx', { recover: 'cells' })).toThrow()
})
it('ties BIFF values to BoundSheet offsets and refuses FILEPASS', async () => {
  const { biffSheets } = await import('../src/formats/biff-sources')
  function rec(tag: number, ...data: number[]) {
    return Buffer.from([tag & 255, tag >> 8, data.length, 0, ...data])
  }
  const eof = rec(10),
    start = rec(0x809, 0, 6, 5, 0),
    ws = rec(0x809, 0, 6, 16, 0)
  const bound = rec(0x85, 0, 0, 0, 0, 0, 0, 1, 0, 65)
  const sst = rec(252, 1, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0, 65),
    cont = rec(60, 1, 66, 0)
  const stream = Buffer.concat([
    start,
    bound,
    sst,
    cont,
    eof,
    ws,
    rec(253, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0),
    rec(0x27e, 1, 0, 0, 0, 0, 0, 30, 0, 0, 0),
    eof,
  ])
  stream.writeUInt32LE(stream.length - ws.length - 14 - 14 - eof.length, start.length + 4)
  expect(biffSheets(stream, true)).toMatchObject([
    {
      sheet: 'A',
      entries: [
        { ref: 'B1', value: 'AB' },
        { ref: 'A2', value: '7' },
      ],
    },
  ])
  expect(() => biffSheets(Buffer.concat([start, rec(47), eof]), true)).toThrow()
  stream[start.length + 4] = 1
  expect(() => biffSheets(stream, true)).toThrow()
})
it('merges repeated OCR at overlapping positions only', async () => {
  const { reviewLines } = await import('../src/formats/ocr-page')
  const line = { text: 'a b', bounds: [0, 0, 0.3, 0.3], tile: 1, rotation: 0, confidence: 0.7 }
  expect(
    reviewLines([
      line,
      { ...line, text: 'ab', rotation: 180, confidence: 0.9 },
      { ...line, bounds: [0.6, 0.6, 0.9, 0.9] },
    ]),
  ).toMatchObject([{ hits: 2, rotation: 180 }, { hits: 1 }])
})
