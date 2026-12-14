import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import JSZip from 'jszip'
import { StudioStore, byId } from '@genoffice/project-store/studio'
import { getSlideNotes, openPptx, patchSlideXml, savePptx } from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { outlinePages } from '../src/shared/presentation'
import { designSvg } from '../src/main/presentation-design'
import {
  convertPage,
  describePages,
  firstPage,
  masterRuntime,
  pageStamp,
  parsePlan,
  planForEdit,
  readPlan,
} from '../src/main/presentation-engine'

const plan = parsePlan({
  title: 'Studio pilot',
  theme: 'ocean',
  pages: outlinePages(
    '# 起点 & 目标\n> First notes\n## Results\n- 12 teams\n- 3 locations\n> Data as of today\n# Delivery\n- Send the pack',
    'Studio pilot',
  ),
})

describe('presentation guide', () => {
  it.runIf(!!process.env.GENOFFICE_PPT_MASTER_ROOT)(
    'discovers the packaged skill without a checkout or shell variable',
    () => {
      const resources = process.env.GENOFFICE_PPT_MASTER_ROOT!
      vi.stubEnv('GENOFFICE_PPT_MASTER_ROOT', undefined)
      try {
        const runtime = masterRuntime(resources)
        expect(runtime.skill).toBe(join(resources, 'skills', 'ppt-master'))
        expect(runtime.version).toMatch(/^7\./)
      } finally {
        vi.unstubAllEnvs()
      }
    },
  )
  it('keeps chapter boundaries, paginates without dropping text and separates speaker notes', () => {
    expect(plan.pages.map((p) => p.chapter)).toEqual(['起点 & 目标', '起点 & 目标', 'Delivery'])
    expect(plan.pages[1].notes).toBe('Data as of today')
    expect(plan.pages[1].body).toBe('12 teams\n3 locations')
    const body = '中'.repeat(700)
    const pages = outlinePages('# Report\n' + body, 'Report')
    expect(pages.length).toBe(3)
    expect(pages.map((p) => p.body.replaceAll('\n', '')).join('')).toBe(body)
    expect(designSvg(plan, plan.pages[0], 0)).toContain('起点 &amp; 目标')
    expect(() => parsePlan({ ...plan, pages: [] })).toThrow('guideInvalid')
    expect(() => designSvg(plan, { ...plan.pages[0], body }, 0)).toThrow('guideOverflow')
  })
  it.runIf(!!process.env.GENOFFICE_PPT_MASTER_ROOT)(
    'converts with PPT Master, edits live, replaces a different slide and reopens the result',
    async () => {
      const root = mkdtempSync(join(tmpdir(), 'studio-deck-'))
      try {
        const store = new StudioStore(root)
        const project = store.initialize()
        const page = await convertPage(store, plan, 0)
        const first = await firstPage(page.source)
        const id = await store.startPresentation(project.revision, {
          title: 'Pilot.pptx',
          plan: Buffer.from(JSON.stringify(plan)),
          materials: [],
          ...first,
          version: page.version,
          workflowHash: page.workflowHash,
        })
        const doc = byId(store.read().documents, id)
        expect(readPlan(store, doc)).toEqual(plan)
        const path = store.path(doc.workingPath)
        const opened = await openPptx(readFileSync(path))
        const info = doc.presentation!
        expect(describePages(opened, plan, info)[0]).toEqual({
          index: 0,
          modified: false,
          locked: false,
        })
        const heading = opened.deck.slides[0].elements.find((e) =>
          e.anchor.originalXml.includes('起点'),
        )!
        const edit = runTxn(opened, {
          ops: [
            {
              op: 'setText',
              target: { slide: 0, el: heading.id },
              paragraphs: [{ runs: [{ text: 'Edited heading' }] }],
            },
            { op: 'setNotes', target: { slide: 0 }, text: 'Manual notes' },
          ],
        })
        expect(edit.applied).toBe(true)
        const edited = patchSlideXml(opened.deck.slides[0])
        expect(() => planForEdit(plan, info, opened, 0, 'replace', plan.pages[0])).toThrow(
          'guideProtected',
        )
        const last = await convertPage(store, plan, 2)
        const skip = planForEdit(plan, info, opened, 2, 'append', plan.pages[2])
        expect(
          runTxn(opened, { ops: [{ op: 'insertSlidePptx', source: last.source, at: skip.at }] })
            .applied,
        ).toBe(true)
        info.stamps[2] = pageStamp(opened, skip.at)
        const append = planForEdit(plan, info, opened, 1, 'append', plan.pages[1])
        expect(append.at).toBe(1)
        const second = await convertPage(store, append.plan, 1)
        expect(
          runTxn(opened, { ops: [{ op: 'insertSlidePptx', source: second.source, at: append.at }] })
            .applied,
        ).toBe(true)
        info.stamps[1] = pageStamp(opened, 1)
        info.locked = [1]
        expect(() => planForEdit(plan, info, opened, 1, 'replace', plan.pages[1])).toThrow(
          'guideProtected',
        )
        info.locked = []
        const replace = planForEdit(plan, info, opened, 1, 'replace', {
          ...plan.pages[1],
          title: 'New numbers',
        })
        const changed = await convertPage(store, replace.plan, 1)
        expect(
          runTxn(opened, {
            ops: [{ op: 'insertSlidePptx', source: changed.source, at: replace.at, replace: true }],
          }).applied,
        ).toBe(true)
        const reopened = await openPptx(await savePptx(opened))
        expect(reopened.deck.slides).toHaveLength(3)
        expect(patchSlideXml(reopened.deck.slides[2])).toContain('Send the pack')
        expect(describePages(reopened, plan, info)[2]).toEqual({
          index: 2,
          modified: false,
          locked: false,
        })
        expect(patchSlideXml(reopened.deck.slides[0])).toBe(edited)
        expect(getSlideNotes(reopened.archive, reopened.deck.slides[0].path)).toBe('Manual notes')
        expect(patchSlideXml(reopened.deck.slides[1])).toContain('New numbers')
        expect(getSlideNotes(reopened.archive, reopened.deck.slides[1].path)).toBe(
          'Data as of today',
        )
        const bad = join(root, 'unsafe.svg')
        writeFileSync(bad, '<svg viewBox="0 0 1280 720"><image href="file:///private.png"/></svg>')
        const p = await store.importFiles(store.read().revision, [bad])
        const svgId = p.artifacts.find((a) => a.title === 'unsafe.svg')!.id
        await expect(
          convertPage(store, { ...plan, pages: [{ ...plan.pages[0], svgId }] }, 0),
        ).rejects.toThrow('guideSvg')
      } finally {
        rmSync(root, { recursive: true, force: true })
      }
    },
    20000,
  )
  it.runIf(!!process.env.GENOFFICE_PPT_MASTER_ROOT)(
    'keeps embedded SVG media and native editable text after a PPTX round trip',
    async () => {
      const root = mkdtempSync(join(tmpdir(), 'studio-artwork-'))
      try {
        const store = new StudioStore(root)
        const project = store.initialize()
        const svg = join(root, '01-intro.svg')
        const png =
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
        writeFileSync(
          svg,
          '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720"><!-- cover --><text data-pptx-bounds="45 65 100 48" x="45" y="105" font-size="38">Pilot</text><image x="80" y="240" width="80" height="80" href="data:image/png;base64,' +
            png +
            '"/></svg>',
        )
        const p = await store.importFiles(project.revision, [svg])
        const svgId = p.artifacts.find((a) => a.title === '01-intro.svg')!.id
        const result = await convertPage(
          store,
          { ...plan, pages: [{ ...plan.pages[0], svgId }] },
          0,
        )
        const first = await firstPage(result.source)
        const archive = await JSZip.loadAsync(first.bytes, { checkCRC32: true })
        const [pic] = archive.file(/^ppt\/media\/.+\.png$/)
        expect(await pic.async('base64')).toEqual(png)
        const opened = await openPptx(first.bytes)
        const slide = opened.deck.slides[0]
        expect(patchSlideXml(slide)).toContain('<a:t>Pilot</a:t>')
        expect(slide.elements.some((el) => el.anchor.originalXml.includes('r:embed='))).toBe(true)
        expect(getSlideNotes(opened.archive, slide.path)).toBe('First notes')
        expect(pageStamp(opened, 0)).toBe(first.stamp)
        opened.archive.entries.set(pic.name, Buffer.from('changed image'))
        expect(pageStamp(opened, 0)).not.toBe(first.stamp)
      } finally {
        rmSync(root, { recursive: true, force: true })
      }
    },
    15000,
  )
})
