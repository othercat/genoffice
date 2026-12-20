import { expect, it, vi } from 'vitest'
import { generateRubyXml } from '@genoffice/docx-engine'
import type { ParsedDoc } from '@genoffice/docx-engine'

const parsed = vi.hoisted(() => vi.fn())
vi.mock('@genoffice/docx-engine', async (importOriginal) => ({
  ...(await importOriginal<typeof import('@genoffice/docx-engine')>()),
  parseDocx: parsed,
  readSections: () => [],
}))

it('previews both readings, not executable markup, and keeps the notes on the sheet', async () => {
  document.body.innerHTML = '<select hidden></select><main></main>'
  const guide = (rt: string) => ({ text: 'base', ruby: { rt, xml: generateRubyXml('base', rt) } })
  const runs = [
    { ...guide('new'), ins: { author: 'Reviewer', id: '1' } },
    { ...guide('old'), del: { author: 'Reviewer', id: '2' } },
  ]
  const makeNote = (id: string) => ({ id, richParas: [runs] })
  parsed.mockResolvedValue({
    blocks: [
      {
        runs: [
          ...runs,
          { noteRef: { kind: 'footnote', id: '1' }, text: '1' },
          guide('<img src=x>'),
        ],
      },
    ],
    footnotes: [makeNote('1')],
    endnotes: [makeNote('2')],
    noteNumbers: { 'footnote:1': 1, 'endnote:2': 2 },
  } as unknown as ParsedDoc)
  await import('../src/renderer/quicklook')
  await (window as unknown as { previewDocx: (value: string) => Promise<void> }).previewDocx('')
  const readings = (selector: string) =>
    Array.from(document.querySelectorAll(selector + ' rt'), (r) => r.textContent)
  expect(readings('article > div')).toEqual(['new', '<img src=x>'])
  expect(readings('footer')).toEqual(['new', 'new'])
  expect(document.querySelector('img')).toBeNull()
  const select = document.querySelector('select')!
  expect(select.hidden).toBe(false)
  vi.spyOn(window, 'scrollTo').mockImplementation(() => {})
  select.value = 'all'
  select.dispatchEvent(new Event('change'))
  expect(readings('ins')).toEqual(['new', 'new', 'new'])
  expect(readings('del')).toEqual(['old', 'old', 'old'])
  select.value = 'original'
  select.dispatchEvent(new Event('change'))
  expect(readings('footer')).toEqual(['old', 'old'])
  expect(document.querySelectorAll('article')).toHaveLength(1)
  vi.restoreAllMocks()
})
