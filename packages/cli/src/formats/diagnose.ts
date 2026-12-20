import { closeSync, openSync, readFileSync, readSync, statSync } from 'node:fs'
import { hasOle2Signature, OLE2_MAGIC, openOle2Container } from '@genoffice/doc2docx'
import { readZipDirectory } from '../limits'
import { legacyDataFork, macBinaryDataLength } from './macbinary'

/** Evidence about the container only. Do not echo paths, stream names or bytes. */
export function diagnoseContainer(path: string) {
  const size = statSync(path).size
  const result = (container: string, reason: string, format?: string) => ({
    container,
    reason,
    size_bytes: size,
    ...(format ? { format } : {}),
  })
  if (!size) return result('unknown', 'empty')
  const head = Buffer.alloc(Math.min(size, 65536))
  const fd = openSync(path, 'r')
  try {
    readSync(fd, head, 0, head.length, 0)
  } finally {
    closeSync(fd)
  }
  const wrapped =
    macBinaryDataLength(head, size) !== undefined && hasOle2Signature(head.subarray(128))
  if (hasOle2Signature(head) || wrapped) {
    const container = wrapped ? 'macbinary_ole2' : 'ole2'
    if (size > 256 * 1024 * 1024) return result(container, 'limits_exceeded')
    const opened = openOle2Container(legacyDataFork(readFileSync(path)))
    if (!opened.ok) return result(container, opened.code)
    const names = new Set(opened.container.streams().map((s) => s.toLowerCase()))
    const leaf = new Set([...names].map((s) => s.split('/').pop()))
    if (leaf.has('encryptedpackage') || leaf.has('encryptioninfo'))
      return result(container, 'encryption_markers')
    if (names.has('worddocument')) return result(container, 'main_stream', 'doc')
    if (names.has('workbook') || names.has('book')) return result(container, 'main_stream', 'xls')
    if (names.has('powerpoint document')) return result(container, 'main_stream', 'ppt')
    if (names.has('package')) return result(container, 'embedded_package')
    if (['worddocument', 'workbook', 'book', 'powerpoint document'].some((s) => leaf.has(s)))
      return result(container, 'nested_office_stream')
    if (names.has('current user')) return result(container, 'missing_presentation_stream')
    return result(container, 'no_office_main_stream')
  }
  if (head[0] === 0x50 && head[1] === 0x4b) {
    const dir = readZipDirectory(path, 100000)
    if (!dir) return result('zip', 'invalid_directory')
    if (dir.count > 100000) return result('zip', 'limits_exceeded')
    // count includes directory entries, entries contains files only.
    if (dir.count && !dir.entries.length) return result('zip', 'invalid_directory')
    const names = new Set(dir.entries.map((e) => e.name))
    for (const [part, format] of Object.entries({
      'word/document.xml': 'docx',
      'xl/workbook.xml': 'xlsx',
      'xl/workbook.bin': 'xlsb',
      'ppt/presentation.xml': 'pptx',
    })) {
      if (names.has(part)) return result('zip', 'main_part', format)
    }
    return result('zip', 'no_office_main_part')
  }
  const text = head.toString('utf8').trimStart()
  if (text.startsWith('%PDF-')) return result('pdf', 'signature', 'pdf')
  if (text.startsWith('{\\rtf')) return result('rtf', 'signature', 'rtf')
  if (/^<(?:!doctype\s+html|html|table)\b/i.test(text)) return result('html', 'signature', 'html')
  if (/^<\?xml\b/i.test(text)) return result('xml', 'signature', 'xml')
  if (/^(?:MIME-Version|Content-Type):/i.test(text)) return result('mime', 'message_header')
  if (/^(?:UEsDB|0M8R4KGxGuE)/.test(text)) return result('text', 'base64_signature')
  // A prefixed signature alone cannot establish which file is primary.
  // Report the marker without carving out a possibly embedded document.
  const offset = head.indexOf(Buffer.from(OLE2_MAGIC), 1)
  if (offset >= 0) return result('unknown', 'prefixed_ole2')
  if (head.indexOf('PK\x03\x04', 1) >= 0 || readZipDirectory(path, 100000))
    return result('unknown', 'zip_marker_without_header')
  if (head.every((x) => x === 0)) return result('unknown', 'zero_header')
  return result('unknown', 'unrecognized_header')
}
