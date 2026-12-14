import { StudioError } from '@genoffice/project-store/studio'
import { textLines, type PageBrief, type PresentationPlan } from '../shared/presentation'

const palettes = {
  ocean: ['#132B4C', '#1263A0', '#75D9E9', '#EDF5FC', '#365677'],
  forest: ['#0D3932', '#10745B', '#B3EB92', '#EFF6EB', '#315A50'],
  clay: ['#502521', '#AD422D', '#FFC588', '#FFF4E9', '#6E4338'],
}
function esc(s: string) {
  return s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
}

// All positions are in the 1280 by 720 PPT Master coordinate space. The
// converter emits independent PowerPoint text boxes, including the footer.
export function designSvg(plan: PresentationPlan, page: PageBrief, index: number): string {
  const [ink, accent, light, paper, body] = palettes[plan.theme]
  const heading = textLines(page.title, 21)
  const lines = textLines(page.body, 34)
  if (heading.length > 2 || lines.length > 7) throw new StudioError('guideOverflow')
  const label = textLines(page.chapter === page.title ? plan.title : page.chapter, 62)[0]
  const counter = String(index + 1).padStart(2, '0')
  const text = (x: number, y: number, size: number, fill: string, value: string, strong = false) =>
    '<text x="' +
    x +
    '" y="' +
    y +
    '" font-size="' +
    size +
    '" fill="' +
    fill +
    '" font-family="Aptos, PingFang SC, Microsoft YaHei, sans-serif" font-weight="' +
    (strong ? '700' : '400') +
    '">' +
    esc(value) +
    '</text>'
  const rect = (x: number, y: number, w: number, h: number, fill: string) =>
    '<rect x="' + x + '" y="' + y + '" width="' + w + '" height="' + h + '" fill="' + fill + '"/>'
  const items: string[] = []
  if (!lines.length) {
    items.push(rect(0, 0, 1280, 720, ink), rect(0, 0, 14, 720, light))
    items.push(text(86, 96, 21, light, textLines(plan.title, 62)[0], true))
    items.push(rect(87, 226, 98, 7, light))
    heading.forEach((s, i) => items.push(text(82, 333 + i * 78, 52, '#FFFFFF', s, true)))
    items.push(
      text(86, 641, 26, light, counter + '   /   ' + String(plan.pages.length).padStart(2, '0')),
    )
    items.push('<circle cx="1100" cy="555" r="124" fill="' + accent + '"/>')
  } else {
    items.push(rect(0, 0, 1280, 720, paper), rect(0, 0, 16, 720, accent))
    items.push(text(80, 62, 19, accent, label, true))
    items.push(rect(80, 89, 1116, 2, accent))
    heading.forEach((s, i) => items.push(text(78, 160 + i * 56, 44, ink, s, true)))
    const start = heading.length === 1 ? 245 : 281
    const spacing = Math.min(73, Math.floor((621 - start) / Math.max(1, lines.length - 1)))
    lines.forEach((s, i) => {
      const y = start + spacing * i
      items.push(rect(82, y - 14, 12, 12, accent), text(122, y, 28, body, s))
    })
    items.push(text(80, 684, 17, body, textLines(plan.title, 58)[0]))
    items.push(
      text(
        1094,
        684,
        17,
        accent,
        counter + '   /   ' + String(plan.pages.length).padStart(2, '0'),
        true,
      ),
    )
  }
  return (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720" width="1280" height="720">\n' +
    items.join('\n') +
    '\n</svg>'
  )
}
