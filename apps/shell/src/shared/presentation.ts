// A chapter can have several pages. Its heading stays visible in the editor's guide.
export const themes = ['ocean', 'forest', 'clay'] as const
export type PresentationTheme = (typeof themes)[number]
export interface PageBrief {
  chapter: string
  title: string
  body: string
  notes: string
  svgId?: string
}
export interface PresentationPlan {
  title: string
  theme: PresentationTheme
  pages: PageBrief[]
  materialId?: string
}
export interface GuidedDeck {
  documentId: string
  plan: PresentationPlan
  pages: { index?: number; modified: boolean; locked: boolean }[]
  version: string
}
export type PresentationCommand =
  | { kind: 'source'; id: string }
  | { kind: 'start'; plan: PresentationPlan }
  | { kind: 'inspect'; id: string }
  | { kind: 'lock'; id: string; page: number; locked: boolean; chapter?: boolean }
  | { kind: 'show'; id: string; page: number }
  | { kind: 'append' | 'replace'; id: string; page: number; brief: PageBrief }
export type PresentationRequest = {
  projectId: string
  revision: number
  command: PresentationCommand
}
export interface PresentationReply {
  revision?: number
  deck?: GuidedDeck
  source?: string
  error?: string
  documentId?: string
}

export function textLines(input: string, width: number): string[] {
  const lines: string[] = []
  for (const raw of input.split(/\r?\n/)) {
    let line = '',
      used = 0
    for (const char of raw.trim()) {
      const size = char.charCodeAt(0) < 128 ? 0.59 : 1
      if (used + size > width) {
        const lastSpace = line.lastIndexOf(' ')
        if (lastSpace > line.length / 2 && /[a-z0-9]/i.test(char)) {
          lines.push(line.slice(0, lastSpace))
          line = line.slice(lastSpace + 1)
          used = Array.from(line).reduce((n, c) => n + (c.charCodeAt(0) < 128 ? 0.59 : 1), 0)
        } else {
          lines.push(line)
          line = ''
          used = 0
        }
      }
      line += char
      used += size
    }
    if (line.trim()) lines.push(line.trim())
  }
  return lines
}

// Markdown headings and a plain-text fallback. Only explicit blockquotes become notes.
export function outlinePages(input: string, fallback: string): PageBrief[] {
  const pages: PageBrief[] = []
  let chapter = '',
    title = '',
    body: string[] = [],
    notes: string[] = []
  const flush = () => {
    if (!title && !body.length && !notes.length) return
    const lines = textLines(body.join('\n'), 34)
    const heading = title || chapter || fallback
    const count = Math.max(1, Math.ceil(lines.length / 7))
    for (let i = 0; i < count; i++)
      pages.push({
        chapter: chapter || heading,
        title: heading + (count > 1 ? ' · ' + (i + 1) + '/' + count : ''),
        body: lines.slice(i * 7, i * 7 + 7).join('\n'),
        notes: i === 0 ? notes.join('\n') : '',
      })
    body = []
    notes = []
    title = ''
  }
  for (const raw of input.split(/\r?\n/)) {
    const line = raw.trim()
    if (!line) continue
    const m = /^(#{1,6})\s+(.+)$/.exec(line)
    if (m) {
      flush()
      title = m[2].trim()
      if (m[1].length === 1 || !chapter) chapter = title
    } else if (/^---+$/.test(line)) flush()
    else if (line.startsWith('>')) notes.push(line.slice(1).trim())
    else body.push(line.replace(/^[-*+]\s+/, ''))
  }
  flush()
  return pages
}
