// Only decode literal body text. Destinations never cause a resource lookup.
const skipped = new Set(
  (
    'fonttbl colortbl stylesheet info generator pict object objdata result filetbl datastore ' +
    'header headerl headerr headerf footer footerl footerr footerf footnote annotation atnauthor ' +
    'atnid fldinst listtable listoverridetable listtext pntext xmlnstbl themedata colorschememapping ' +
    'shp shppict nonshppict datafield docvar private latentstyles rsidtbl revtbl protusertbl ' +
    'mmathPr background xe tc template nextfile author title subject comment keywords operator ' +
    'password passwordhash mailmerge htmltag'
  ).split(' '),
)
const symbols = new Map(
  Object.entries({
    par: '\n',
    line: '\n',
    tab: '\t',
    cell: '\t',
    row: '\n',
    page: '\n',
    sect: '\n',
    emdash: '—',
    endash: '–',
    bullet: '•',
    lquote: '‘',
    rquote: '’',
    ldblquote: '“',
    rdblquote: '”',
    '~': '\u00a0',
    _: '‑',
    '{': '{',
    '}': '}',
    '\\': '\\',
  }),
)
const pages = new Map([
  [936, 'gbk'],
  [950, 'big5'],
  [932, 'shift_jis'],
  [949, 'euc-kr'],
  [65001, 'utf-8'],
])

export function rtfBody(input: Buffer) {
  const s = input
    .toString('latin1')
    .replace(/^\xef\xbb\xbf/, '')
    .trimStart()
  const invalid = (): never => {
    throw new Error('invalid or unsupported RTF')
  }
  if (!/^\{\\rtf1(?=[^0-9])/.test(s)) invalid()
  let state = { skip: false, hidden: false, deleted: false, uc: 1, page: 1252 }
  const stack: (typeof state)[] = []
  let fallback = 0,
    out = '',
    pictures = 0
  const bytes: number[] = []
  const visible = () => !state.skip && !state.hidden && !state.deleted
  function flush() {
    if (!bytes.length) return
    const encoding =
      pages.get(state.page) ??
      (state.page >= 1250 && state.page <= 1258 ? 'windows-' + state.page : invalid())
    out += new TextDecoder(encoding, { fatal: true }).decode(Uint8Array.from(bytes))
    bytes.length = 0
  }
  function literal(b: number) {
    if (fallback) fallback--
    else if (visible()) bytes.push(b)
  }
  const word = /([a-zA-Z]+)(-?\d+)? ?/y
  for (let i = 0; i < s.length;) {
    const c = s[i++]!
    if (c === '\n' || c === '\r') continue
    if (c === '{' || c === '}') {
      flush()
      fallback = 0
      if (c === '{') {
        if (stack.length >= 256) invalid()
        stack.push(state)
        state = { ...state }
      } else {
        state = stack.pop() ?? invalid()
        if (!stack.length && s.slice(i).replaceAll('\0', '').trim()) invalid()
        if (!stack.length) break
      }
      continue
    }
    if (!stack.length) invalid()
    if (c !== '\\') {
      if (c.charCodeAt(0) < 32 && c !== '\t') invalid()
      literal(c.charCodeAt(0))
      continue
    }
    if (s[i] === "'") {
      const hex = s.slice(i + 1, i + 3)
      if (!/^[a-fA-F0-9]{2}$/.test(hex)) invalid()
      literal(parseInt(hex, 16))
      i += 3
      continue
    }
    flush()
    word.lastIndex = i
    const match = word.exec(s)
    const key = match ? match[1]! : (s[i] ?? invalid())
    i = match ? word.lastIndex : i + 1
    const value = match?.[2] === undefined ? undefined : Number(match[2])
    if (key === 'bin') {
      const n = value ?? invalid()
      if (n < 0 || n > s.length - i || !state.skip) invalid()
      i += n
    } else if (key === '*' || skipped.has(key)) {
      if (key === 'pict' && visible()) pictures++
      state.skip = true
    } else if (state.skip) continue
    else if (key === 'ansicpg') state.page = value ?? invalid()
    else if (['mac', 'pc', 'pca'].includes(key)) invalid()
    else if (key === 'uc') {
      state.uc = value ?? invalid()
      if (state.uc < 0 || state.uc > 32) invalid()
    } else if (key === 'u') {
      // Some writers emit a redundant bare Unicode marker before a paragraph reset.
      if (value === undefined && /^\\uc0\\pard\b/.test(s.slice(i, i + 10))) continue
      const n = value ?? invalid()
      if (n < -32768 || n > 65535) invalid()
      if (visible()) out += String.fromCharCode(n & 65535)
      fallback = state.uc
    } else if (key === 'v') state.hidden = value !== 0
    else if (key === 'deleted') state.deleted = value !== 0
    else if (key === 'plain') state.hidden = false
    else if (symbols.has(key)) {
      if (fallback) fallback--
      else if (visible()) out += symbols.get(key)
    }
  }
  if (stack.length || /[\ud800-\udfff]/u.test(out)) invalid()
  return { text: out, pictures }
}
