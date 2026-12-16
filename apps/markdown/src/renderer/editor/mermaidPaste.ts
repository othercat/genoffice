import { t } from '../i18n/locale'

// ChatGPT's rendered SVG sometimes reaches the clipboard as a single text
// node. Only strip its known stylesheet, never arbitrary CSS or trailing text.
export function recoverMermaidText(text: string): string {
  if (!text.includes('#chatgpt-mermaid-')) return text
  return text.replace(
    /^#chatgpt-mermaid-[\w\\-]+\{font-family:[^\r\n]*?\s:root\{--mermaid-font-family:[^{}\r\n]*\}/gm,
    () => t('mermaidMissingSource') + ' ',
  )
}

function label(element: Element): string {
  const rows = element.querySelectorAll('p, tspan.text-outer-tspan')
  return (
    rows.length ? Array.from(rows, (row) => row.textContent).join(' ') : (element.textContent ?? '')
  )
    .replace(/\s+/g, ' ')
    .trim()
}

// Use fresh identifiers and quoted labels. Never paste SVG markup or styles
// into the editor. Ambiguous endpoint IDs must not create invented links.
function flowchart(svg: Element): string | null {
  const ids = new Map<string, string>()
  const lines = ['flowchart TD']
  const quote = (s: string) => s.replace(/[#"|<>\x60]/g, (c) => '#' + c.charCodeAt(0) + ';')
  for (const node of svg.querySelectorAll('g.node')) {
    const id = node.getAttribute('data-id') || node.id.match(/(?:^|-)flowchart-(.+)-\d+$/)?.[1]
    if (!id || ids.has(id) || ids.size >= 500) return null
    const name = 'n' + ids.size
    ids.set(id, name)
    lines.push(
      '  ' +
        name +
        '("' +
        quote(label(node.querySelector('.nodeLabel, .label') ?? node) || id) +
        '")',
    )
  }
  const paths = svg.querySelectorAll('.edgePaths path, path.flowchart-link')
  if (!ids.size || !paths.length || paths.length > 500 || svg.querySelector('.cluster')) return null
  const labels = new Map<string, string>()
  for (const el of svg.querySelectorAll('.edgeLabel [data-id]')) {
    labels.set(el.getAttribute('data-id')!, label(el))
  }
  for (const path of paths) {
    const key = path.getAttribute('data-id') || path.id
    const match = key.match(/(?:^|-)L([_-])(.+)\1\d+$/)
    if (!match) return null
    const [, sep, pair] = match
    const pairs = [...ids.keys()].filter(
      (a) => pair.startsWith(a + sep) && ids.has(pair.slice(a.length + 1)),
    )
    if (pairs.length !== 1) return null
    const a = pairs[0],
      b = pair.slice(a.length + 1)
    const start = !!path.getAttribute('marker-start'),
      end = !!path.getAttribute('marker-end')
    const arrow = start && end ? '<-->' : start || end ? '-->' : '---'
    const edge = labels.get(key)
    const [from, to] = start && !end ? [b, a] : [a, b]
    lines.push(
      '  ' +
        ids.get(from) +
        ' ' +
        arrow +
        (edge ? '|"' + quote(edge) + '"|' : '') +
        ' ' +
        ids.get(to),
    )
  }
  lines.push('  classDef default fill:#e5f3ff,stroke:#d5dfe7,color:#0054a6')
  return lines.join('\n')
}

export function mermaidBlock(source: string): HTMLPreElement {
  const pre = document.createElement('pre')
  const code = pre.appendChild(document.createElement('code'))
  code.className = 'language-mermaid'
  code.textContent = source
  return pre
}

export function normalizeMermaidHtml(html: string): string {
  if (!html.includes('chatgpt-mermaid-')) return html
  const root = document.createElement('template')
  root.innerHTML = html
  for (const svg of root.content.querySelectorAll('svg')) {
    if (
      !svg.id.startsWith('chatgpt-mermaid-') &&
      !svg.querySelector('style')?.textContent?.includes('#chatgpt-mermaid-')
    )
      continue
    if (svg.closest('pre, code')) continue
    const source =
      svg.closest('[data-mermaid-source]')?.getAttribute('data-mermaid-source')?.trim() ||
      flowchart(svg)
    if (source) {
      svg.replaceWith(mermaidBlock(source))
    } else {
      const labels = Array.from(svg.querySelectorAll('g.node, g.edgeLabel'), label).filter(Boolean)
      svg.querySelectorAll('style, script').forEach((el) => el.remove())
      svg.replaceWith(t('mermaidMissingSource') + ' ' + (labels.join(' · ') || label(svg)))
    }
  }
  const walker = document.createTreeWalker(root.content, NodeFilter.SHOW_TEXT)
  while (walker.nextNode()) {
    const node = walker.currentNode as Text
    if (!node.parentElement?.closest('pre, code, style, script'))
      node.data = recoverMermaidText(node.data)
  }
  return root.innerHTML
}
