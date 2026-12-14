// Synthetic, single-page files for reviewing the native editors. Never overwrite a project.
import { mkdirSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { Document, HeadingLevel, Packer, Paragraph } from 'docx'
import PptxGenJS from 'pptxgenjs'
import JSZip from 'jszip'

if (!process.argv[2]) throw new Error('Pass a new directory outside the checkout')
const dir = resolve(process.argv[2])
mkdirSync(dir)
function write(name, bytes) {
  writeFileSync(join(dir, name), bytes, { flag: 'wx' })
}
const report = new Document({
  creator: 'GenOffice',
  sections: [
    {
      children: [
        new Paragraph({ text: 'Harbor review', heading: HeadingLevel.TITLE }),
        new Paragraph('Draft forecast'),
        new Paragraph('Reference: North pier 42'),
      ],
    },
  ],
})
write('Brief.docx', await Packer.toBuffer(report))
const deck = new PptxGenJS()
deck.author = 'GenOffice'
const slide = deck.addSlide()
slide.addText('Harbor plan', {
  x: 1,
  y: 1.5,
  w: 8,
  h: 1,
  fontSize: 36,
  bold: true,
  color: '154F66',
})
slide.addText('North pier 42', { x: 1, y: 3, w: 8, h: 0.5, fontSize: 20 })
write('Review.pptx', await deck.write({ outputType: 'nodebuffer' }))
const book = new JSZip()
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const ss = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const kind = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
function relationship(target, type) {
  return (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="' +
    target +
    '" Type="' +
    rel +
    '/' +
    type +
    '"/></Relationships>'
  )
}
book.file(
  '[Content_Types].xml',
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' +
    kind +
    'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' +
    kind +
    'worksheet+xml"/></Types>',
)
book.file('_rels/.rels', relationship('xl/workbook.xml', 'officeDocument'))
book.file(
  'xl/workbook.xml',
  '<workbook xmlns="' +
    ss +
    '" xmlns:r="' +
    rel +
    '"><sheets><sheet name="Budget" sheetId="1" r:id="rId1"/></sheets></workbook>',
)
book.file('xl/_rels/workbook.xml.rels', relationship('worksheets/sheet1.xml', 'worksheet'))
book.file(
  'xl/worksheets/sheet1.xml',
  '<worksheet xmlns="' +
    ss +
    '"><dimension ref="A1:B2"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Dock</t></is></c><c r="B1" t="inlineStr"><is><t>Units</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2"><v>42</v></c></row></sheetData></worksheet>',
)
write('Budget.xlsx', await book.generateAsync({ type: 'nodebuffer' }))
write('Notes.md', '# Harbor review\n\nConfirm the updated forecast with the port team.\n')
console.log(dir)
