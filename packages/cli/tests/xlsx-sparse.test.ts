import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { xlsxSidecarPath } from '../src/resources'
import { run, tempDir } from './helpers'
import { book, part } from './xlsx-helpers'

async function fixture() {
  const path = await book(tempDir(), [['seed']])
  const zip = await JSZip.loadAsync(readFileSync(path))
  zip.file('xl/sharedStrings.xml', '<sst><si/><si><t>一\u2028二\u2029三</t></si></sst>')
  zip.file(
    'xl/worksheets/sheet1.xml',
    '<worksheet><dimension ref="A1:XFD1048576"/><sheetData>' +
      '<row><c t="s"><v>1</v></c><c t="b"><v>0</v></c><c s="1"/></row>' +
      '<row r="2"><c r="A2"><f>1-1</f><v>0</v></c><c r="C2"><f t="shared" si="8"/></c></row>' +
      '<row r="1048576"><c r="XFD1048576" t="inlineStr"><is><t>end</t></is></c></row>' +
      '</sheetData></worksheet>',
  )
  writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
  return path
}
const sparse = async (path: string, ...opts: string[]) => {
  const r = await run(['sheet', 'read', path, '--sparse', ...opts, '--json'])
  expect(r.code, r.stdout).toBe(0)
  return r.json().detail
}

describe('sparse reads', () => {
  it('distinguishes cached empty text from missing formula values in sparse pages and counts', async () => {
    const path = await fixture()
    const zip = await JSZip.loadAsync(readFileSync(path))
    zip.file('xl/sharedStrings.xml', '<sst><si/></sst>')
    zip.file(
      'xl/worksheets/sheet1.xml',
      '<worksheet><sheetData><row r="1">' +
        '<c r="A1" t="str"><f>""</f><v></v></c>' +
        '<c r="B1" t="str"><f>""</f><v/></c>' +
        '<c r="C1"><f>1+1</f><v/></c>' +
        '<c r="D1" t="str"><f>A1</f></c>' +
        '<c r="E1" t="s"><f>A1</f><v>0</v></c>' +
        '<c r="F1"><f>1-1</f><v>0</v></c>' +
        '<c r="G1" t="str"><v/></c></row></sheetData></worksheet>',
    )
    writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
    const first = await sparse(path, '--page-size', '2')
    const last = await sparse(path, '--cursor', first.nextCursor)
    expect([...first.cells, ...last.cells].map((cell) => cell.value)).toEqual([
      '',
      '',
      null,
      null,
      '',
      '0',
    ])
    expect((await sparse(path, '--stats')).stats).toEqual({
      count: 6,
      nonEmpty: 1,
      formulas: 6,
      withoutValue: 2,
      usedRange: 'A1:F1',
    })
  })

  it.runIf(xlsxSidecarPath())('round-trips a formula that evaluates to empty text', async () => {
    const path = await book(tempDir(), [[1, '=IF(A1=1,"","other")']])
    const xml = await part(path, 'xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<c r="B1"[^>]* t="str"[^>]*><f>[^<]+<\/f><v><\/v><\/c>/)
    const result = await sparse(path, '--range', 'B1')
    expect(result.cells).toEqual([{ ref: 'B1', formula: 'IF(A1=1,"","other")', value: '' }])
  })

  it('keeps an empty formula cache distinct from shared string zero', async () => {
    const path = await fixture()
    const zip = await JSZip.loadAsync(readFileSync(path))
    zip.file('xl/sharedStrings.xml', '<sst><si><t>zero</t></si></sst>')
    zip.file(
      'xl/worksheets/sheet1.xml',
      '<worksheet><sheetData><row r="1"><c r="A1" t="s"><f>B1</f><v></v></c>' +
        '<c r="B1" t="s"><v>0</v></c></row></sheetData></worksheet>',
    )
    writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
    expect((await sparse(path)).cells).toEqual([
      { ref: 'A1', value: null, formula: 'B1' },
      { ref: 'B1', value: 'zero' },
    ])
  })

  it('counts and pages stored cells across an Excel-sized area without evaluating formulas', async () => {
    const path = await fixture()
    const before = readFileSync(path)
    const first = await sparse(path, '--page-size', '2')
    expect(first.truncated).toBe(true)
    expect(first.cells).toEqual([
      { ref: 'A1', value: '一\u2028二\u2029三' },
      { ref: 'B1', value: 'FALSE' },
    ])
    const last = await sparse(path, '--page-size', '3', '--cursor', first.nextCursor)
    expect(last.cells).toEqual([
      { ref: 'A2', value: '0', formula: '1-1' },
      { ref: 'C2', value: null, formula: '', sharedIndex: '8' },
      { ref: 'XFD1048576', value: 'end' },
    ])
    expect(last.nextCursor).toBeNull()
    expect(last.truncated).toBe(false)
    expect((await sparse(path, '--stats')).stats).toEqual({
      count: 5,
      nonEmpty: 4,
      formulas: 2,
      withoutValue: 1,
      usedRange: 'A1:XFD1048576',
    })
    expect((await sparse(path, '--range', 'D3:F6')).cells).toEqual([])
    expect(readFileSync(path)).toEqual(before)
  })

  it('refuses stale or invalid cursors, oversized pages and ambiguous modes', async () => {
    const path = await fixture()
    const { nextCursor } = await sparse(path, '--page-size', '1')
    const bad = async (...args: string[]) => {
      const r = await run(['sheet', 'read', path, ...args, '--json'])
      expect(r.code).toBe(1)
    }
    await bad('--sparse', '--cursor', nextCursor, '--range', 'A1:C2')
    await bad('--sparse', '--cursor', 'bad')
    await bad('--sparse', '--page-size', '50001')
    await bad('--sparse', '--where', 'numbers')
    await bad('--page-size', '3')
    const zip = await JSZip.loadAsync(readFileSync(path))
    zip.file('extra.xml', '<test/>')
    writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
    await bad('--sparse', '--cursor', nextCursor)
  })

  it.runIf(xlsxSidecarPath())('bounds dense allocations beyond the used area', async () => {
    const path = await book(tempDir(), [[1]])
    const r = await run(['sheet', 'read', path, '--range', 'A1:XFD1048576', '--json'])
    expect(r.code).toBe(1)
    expect(r.stdout).toContain('resource_limit')
  })
})

it('converts a validated MacBinary III data fork and refuses a mismatched wrapper', async () => {
  const dir = tempDir()
  const path = join(dir, 'wrapped.doc')
  const out = join(dir, 'result.docx')
  const legacy = readFileSync(join(__dirname, 'fixtures/legacy.doc'))
  const data = Buffer.alloc(128 + Math.ceil(legacy.length / 128) * 128 + 128)
  data[1] = 1
  data[2] = 65
  data.write('mBIN', 102)
  data.writeUInt32BE(legacy.length, 83)
  data.writeUInt32BE(7, 87)
  legacy.copy(data, 128)
  writeFileSync(path, data)
  const info = await run(['info', path, '--diagnose', '--json'])
  expect(info.json().detail).toMatchObject({ container: 'macbinary_ole2', format: 'doc' })
  expect((await run(['convert', path, '--to', 'docx', '--out', out])).code).toBe(0)
  expect((await run(['docs', 'read', out, '--full'])).code).toBe(0)
  expect(readFileSync(path)).toEqual(data)
  data.writeUInt32BE(legacy.length + 128, 83)
  writeFileSync(path, data)
  expect((await run(['info', path, '--diagnose', '--json'])).json().detail.reason).toBe(
    'prefixed_ole2',
  )
  expect(
    (await run(['convert', path, '--to', 'docx', '--out', join(dir, 'invalid.docx')])).code,
  ).not.toBe(0)
})

it('identifies Office containers without echoing file data, stream names or paths', async () => {
  const path = await fixture()
  const diagnose = async (p: string) => {
    const r = await run(['info', p, '--diagnose', '--json'])
    expect(r.code).toBe(0)
    expect(r.stdout).not.toContain(p)
    return r.json().detail
  }
  expect(await diagnose(path)).toMatchObject({
    container: 'zip',
    format: 'xlsx',
    reason: 'main_part',
  })
  expect(await diagnose(join(__dirname, 'fixtures/legacy.doc'))).toMatchObject({
    container: 'ole2',
    format: 'doc',
  })
  writeFileSync(path, 'PK\u0003\u0004')
  expect((await diagnose(path)).reason).toBe('invalid_directory')
  writeFileSync(path, Buffer.from('d0cf11e0a1b11ae1', 'hex'))
  expect((await diagnose(path)).reason).toBe('truncated')
  writeFileSync(path, Buffer.from('0000d0cf11e0a1b11ae1', 'hex'))
  expect((await diagnose(path)).reason).toBe('prefixed_ole2')
  writeFileSync(path, 'opaque')
  expect((await diagnose(path)).reason).toBe('unrecognized_header')
})
