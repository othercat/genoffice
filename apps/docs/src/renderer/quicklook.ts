import {
  parseDocx,
  readSections,
  type Block,
  type NoteInfo,
  type NoteRun,
  type ParsedDoc,
  type Run,
} from '@genoffice/docx-engine'
import { rubyReadingOf } from './editor/ruby-reading'
import { runHiddenIn, type RevisionDisplayMode } from './editor/revision-view'

const main = document.querySelector('main')!
const selector = document.querySelector('select')!
const element = <T extends keyof HTMLElementTagNameMap>(tag: T, text = '') => {
  const el = document.createElement(tag)
  el.textContent = text
  return el
}
const pt = (twips = 0) => twips / 20 + 'pt'

function picture(src: string, width?: number) {
  const img = element('img')
  if (/^data:image\/(png|jpe?g|gif|webp|bmp);base64,/i.test(src)) img.src = src
  if (width) img.width = width
  return img
}

// All OOXML is treated as data. Neither markup, field instructions nor external
// relationships from the file are executed or turned into navigation.
function show(doc: ParsedDoc, mode: RevisionDisplayMode) {
  main.replaceChildren()
  const section = readSections(doc)[0]?.settings
  const width = Math.min(1800, Math.max(360, (section?.pageWidth || 11906) / 15))
  const height = Math.min(2400, Math.max(480, (section?.pageHeight || 16838) / 15))
  main.style.setProperty('--w', width + 'px')
  main.style.setProperty('--h', height + 'px')
  const margins = section
    ? [section.marginTop, section.marginRight, section.marginBottom, section.marginLeft]
    : [1080, 1080, 1080, 1080]
  main.style.setProperty(
    '--margins',
    margins.map((n) => pt(Math.min(1800, Math.max(0, n)))).join(' '),
  )
  const notes = new Map(doc.footnotes.map((n) => [n.id, n]))
  const placed = new Set<string>()
  let anchors = new Set<string>()
  let changed = false
  function runNode(run: Run | NoteRun) {
    if (run.ins || run.del) changed = true
    if (runHiddenIn(mode, run) || ('vanish' in run && run.vanish)) return ''
    const tag = mode === 'all' && run.del ? 'del' : mode === 'all' && run.ins ? 'ins' : 'span'
    const span = element(tag)
    if (run.sizeHalfPoints) span.style.fontSize = run.sizeHalfPoints / 2 + 'pt'
    if (run.bold) span.style.fontWeight = 'bold'
    if (run.italic) span.style.fontStyle = 'italic'
    if (tag === 'span' && run.color && /^[0-9a-f]{6}$/i.test(run.color))
      span.style.color = '#' + run.color
    if ('noteRef' in run && run.noteRef) {
      const { kind, id } = run.noteRef
      if (kind === 'footnote') anchors.add(id)
      span.append(element('sup', run.text))
    } else if (run.ruby) {
      const ruby = element('ruby', run.text)
      const reading = element('rt', run.ruby.rt)
      const { font, sizePt, offsetPt } = rubyReadingOf(run.ruby.xml, run.sizeHalfPoints)
      reading.style.fontSize = sizePt + 'pt'
      if (font) reading.style.fontFamily = font
      if (offsetPt) {
        reading.style.position = 'relative'
        reading.style.bottom = offsetPt + 'pt'
      }
      ruby.append(reading)
      span.append(ruby)
    } else if ('image' in run && run.image)
      span.append(picture(run.image.dataUrl, run.image.widthPx))
    else span.textContent = run.text
    return span
  }
  function note(n: NoteInfo, kind: 'footnote' | 'endnote') {
    const container = element('div')
    const number = String(doc.noteNumbers?.[kind + ':' + n.id] ?? '')
    const mark = () => element('sup', number + ' ')
    const paras: NoteRun[][] = n.richParas?.length ? n.richParas : [[{ text: n.text }]]
    const inline = paras.some((p) => p.some((r) => r.refMark))
    paras.forEach((para, i) => {
      const p = element('p')
      if (!i && !n.noRefMark && !inline) p.append(mark())
      for (const r of para) p.append(r.refMark ? mark() : runNode(r))
      container.append(p)
    })
    return container
  }
  function content(b: Block) {
    if (b.table) {
      const table = element('table')
      for (const cells of b.table.rows) {
        const row = table.insertRow()
        for (const cell of cells) {
          const td = row.insertCell()
          if (cell.richParas)
            for (const para of cell.richParas) {
              const p = element('p')
              for (const r of para.runs ?? []) p.append(runNode(r))
              td.append(p)
            }
          else td.textContent = cell.paras.join('\n')
        }
      }
      return table
    }
    const p = element('p')
    const f = b.format
    if (f?.align) p.style.textAlign = f.align === 'distribute' ? 'justify' : f.align
    if (f?.lineSpacing) p.style.lineHeight = String(1.28 * f.lineSpacing)
    else if (f?.lineRawTwips) p.style.lineHeight = pt(f.lineRawTwips)
    p.style.textIndent = pt(f?.indentFirstLine)
    p.style.margin = [f?.spaceBefore, f?.indentRight, f?.spaceAfter, f?.indentLeft]
      .map((n) => pt(n))
      .join(' ')
    if (b.imageDataUrl) p.append(picture(b.imageDataUrl, b.imageWidthPx))
    if (b.runs?.length) for (const r of b.runs) p.append(runNode(r))
    else if (b.previewText) p.append(b.previewText)
    if (!p.hasChildNodes()) p.append(element('br'))
    return p
  }
  function page() {
    const sheet = element('article')
    const body = element('div'),
      footer = element('footer')
    sheet.append(body, footer)
    main.append(sheet)
    return { sheet, body, footer }
  }
  let current = page()
  for (const b of doc.blocks) {
    anchors = new Set()
    const block = content(b)
    const references: HTMLElement[] = []
    for (const id of anchors) {
      const n = notes.get(id)
      if (n && !placed.has(id)) {
        references.push(note(n, 'footnote'))
        placed.add(id)
      }
    }
    current.body.append(block)
    current.footer.append(...references)
    if (
      current.body.childElementCount > 1 &&
      (b.format?.pageBreakBefore || current.sheet.offsetHeight > height + 1)
    ) {
      current = page()
      current.body.append(block)
      current.footer.append(...references)
    }
  }
  for (const n of doc.endnotes) {
    const entry = note(n, 'endnote')
    current.footer.append(entry)
    if (current.sheet.offsetHeight > height + 1 && current.body.childElementCount) {
      current = page()
      current.footer.append(entry)
    }
  }
  selector.hidden = !changed
}

async function previewDocx(encoded: string) {
  const bytes = Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0))
  const doc = await parseDocx(bytes)
  const zh = navigator.language.startsWith('zh')
  for (const [mode, label] of [
    ['none', zh ? '无标记' : 'Final'],
    ['all', zh ? '所有标记' : 'All markup'],
    ['original', zh ? '原始版本' : 'Original'],
  ]) {
    selector.add(new Option(label, mode))
  }
  selector.onchange = () => {
    show(doc, selector.value as RevisionDisplayMode)
    window.scrollTo(0, 0)
  }
  show(doc, 'none')
}
Object.assign(window, { previewDocx })
