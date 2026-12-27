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
