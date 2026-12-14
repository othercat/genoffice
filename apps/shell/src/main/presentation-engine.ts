import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join, isAbsolute } from 'node:path'
import { z } from 'zod'
import {
  createBlankPptx,
  extractMergeSlideSource,
  getSlideNotes,
  openPptx,
  patchSlideXml,
  resolveTarget,
  savePptx,
  type MergeSlideSource,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import {
  byId,
  studioHash,
  StudioError,
  type StudioStore,
  type StudioDocument,
} from '@genoffice/project-store/studio'
import {
  themes,
  type GuidedDeck,
  type PageBrief,
  type PresentationPlan,
} from '../shared/presentation'
import { designSvg } from './presentation-design'
import converter from './presentation-convert.py?raw'

const plain = z
  .string()
  .trim()
  .max(12000)
  .refine((s) => !/[^\P{Cc}\n\t\r]/u.test(s))
const label = z
  .string()
  .trim()
  .min(1)
  .max(140)
  .refine((s) => !/\p{Cc}/u.test(s))
const briefSchema = z.object({
  chapter: label,
  title: label,
  body: plain,
  notes: plain,
  svgId: z.string().uuid().optional(),
})
const planSchema = z.object({
  title: label,
  theme: z.enum(themes),
  pages: z.array(briefSchema).min(1).max(100),
  materialId: z.string().uuid().optional(),
})

export function parsePlan(value: unknown): PresentationPlan {
  const parsed = planSchema.safeParse(value)
  if (!parsed.success) throw new StudioError('guideInvalid')
  return parsed.data
}
export function readPlan(store: StudioStore, doc: StudioDocument) {
  if (!doc.presentation || doc.format !== 'pptx') throw new StudioError('guideInvalid')
  const material = byId(store.read().artifacts, doc.presentation.planId)
  return parsePlan(JSON.parse(store.bytes(material).toString('utf8')))
}

export function masterRuntime(resources = process.resourcesPath) {
  // Only the operator's installation is executable. A project cannot supply a
  // Python binary, module, environment override, or path in an IPC payload.
  const home = homedir()
  const bundled = resources && join(resources, 'skills', 'ppt-master', 'SKILL.md')
  const root =
    process.env.GENOFFICE_PPT_MASTER_ROOT ||
    (bundled && existsSync(bundled)
      ? resources
      : join(home, 'Workspace', 'KnowledgeRoots', 'hogohe3', 'ppt-master'))
  const skill = join(root, 'skills', 'ppt-master')
  const python =
    process.env.GENOFFICE_PPT_MASTER_PYTHON || join(home, 'CodexTools', 'python', 'bin', 'python')
  if (
    !isAbsolute(skill) ||
    !isAbsolute(python) ||
    !existsSync(python) ||
    !existsSync(join(skill, 'SKILL.md'))
  )
    throw new StudioError('guideMissing')
  const skillFile = readFileSync(join(skill, 'SKILL.md'))
  const version = /^\s*version:\s*["']?([\d.]+)/m.exec(skillFile.toString('utf8'))?.[1]
  if (!version?.startsWith('7.')) throw new StudioError('guideVersion')
  return { skill, python, version, workflowHash: studioHash(skillFile) }
}
const execute = promisify(execFile)
export async function convertPage(store: StudioStore, plan: PresentationPlan, i: number) {
  const runtime = masterRuntime()
  const page = plan.pages[i]
  if (!page) throw new StudioError('guideInvalid')
  let svg: Buffer
  if (page.svgId) {
    const a = byId(store.read().artifacts, page.svgId)
    if (a.role !== 'material' || !/\.svg$/i.test(a.title) || a.sizeBytes > 8 * 1024 * 1024)
      throw new StudioError('guideSvg')
    svg = store.bytes(a)
  } else svg = Buffer.from(designSvg(plan, page, i))
  const sha = studioHash(svg)
  const file = store.path('runs/' + sha + '.svg')
  if (!existsSync(file)) writeFileSync(file, svg, { flag: 'wx', mode: 0o600 })
  if (studioHash(readFileSync(file)) !== sha) throw new StudioError('changed')
  const { stdout } = await execute(
    runtime.python,
    ['-IB', '-c', converter, runtime.skill, file, String(i + 1), String(plan.pages.length)],
    {
      cwd: runtime.skill,
      timeout: 30000,
      maxBuffer: 20 * 1024 * 1024,
      encoding: 'utf8',
      windowsHide: true,
    },
  ).catch((err: { code?: number | string }) => {
    throw new StudioError(
      err.code === 42 ? 'guideSvg' : err.code === 'ENOENT' ? 'guideMissing' : 'guideConversion',
    )
  })
  if (studioHash(readFileSync(store.path('runs/' + sha + '.svg'))) !== sha)
    throw new StudioError('changed')
  const output = JSON.parse(stdout) as {
    xml: string
    rels: MergeSlideSource['rels']
    media: Record<string, string>
  }
  if (!output.xml.includes('<p:cSld>') || output.xml.includes('<!DOCTYPE'))
    throw new StudioError('guideConversion')
  const base = await extractMergeSlideSource(await createBlankPptx())
  if (!base) throw new StudioError('guideConversion')
  // A persistent page key survives reorder, save, and reopening. Duplicated
  // keys are ambiguous, so never choose a replacement by slide index alone.
  const source: MergeSlideSource = {
    ...base,
    slideXml: output.xml.replace('<p:cSld>', '<p:cSld name="GenOffice-page-' + i + '">'),
    rels: [...base.rels.filter((r) => r.type.endsWith('/slideLayout')), ...output.rels],
    media: Object.entries(output.media).map(([name, b64]) => ({
      path: 'ppt/media/' + name,
      bytes: Buffer.from(b64, 'base64'),
    })),
    notes: page.notes,
  }
  return { source, version: runtime.version, workflowHash: runtime.workflowHash, sha }
}

export function pageStamp(opened: OpenedPptx, index: number) {
  const s = opened.deck.slides[index]
  if (!s) throw new StudioError('guideInvalid')
  // An image can change without changing the relationship or slide XML.
  const rels = [...opened.archive.readRels(s.path).values()].map((rel) => {
    if (!rel.type.endsWith('/image') || rel.targetMode === 'External') return rel
    const bytes = opened.archive.readBytes(resolveTarget(s.path, rel.target))
    return { ...rel, digest: bytes ? studioHash(bytes) : null }
  })
  return studioHash(
    Buffer.from(JSON.stringify([patchSlideXml(s), getSlideNotes(opened.archive, s.path), rels])),
  )
}
function pageKeys(opened: OpenedPptx) {
  return opened.deck.slides.map(
    (s) => /<p:cSld\b[^>]*\bname="GenOffice-page-(\d+)"/.exec(s.bodyPrefix)?.[1],
  )
}
function pageStatus(
  opened: OpenedPptx,
  keys: (string | undefined)[],
  state: NonNullable<StudioDocument['presentation']>,
  i: number,
) {
  const key = String(i)
  const index = keys.indexOf(key)
  return {
    ...(index < 0 ? {} : { index }),
    locked: state.locked.includes(i),
    modified:
      index >= 0 &&
      (keys.lastIndexOf(key) !== index || pageStamp(opened, index) !== state.stamps[key]),
  }
}
export function describePages(
  opened: OpenedPptx,
  plan: PresentationPlan,
  state: NonNullable<StudioDocument['presentation']>,
): GuidedDeck['pages'] {
  const keys = pageKeys(opened)
  return plan.pages.map((_, i) => pageStatus(opened, keys, state, i))
}
export function planForEdit(
  plan: PresentationPlan,
  state: NonNullable<StudioDocument['presentation']>,
  opened: OpenedPptx,
  i: number,
  mode: 'append' | 'replace',
  brief: PageBrief,
) {
  const keys = pageKeys(opened)
  const page = pageStatus(opened, keys, state, i)
  if (
    !plan.pages[i] ||
    page.locked ||
    page.modified ||
    (page.index === undefined) !== (mode === 'append')
  )
    throw new StudioError('guideProtected')
  if (brief?.svgId !== plan.pages[i].svgId) throw new StudioError('guideInvalid')
  const next = parsePlan({ ...plan, pages: plan.pages.map((item, n) => (i === n ? brief : item)) })
  // A skipped page belongs before the next generated page in the plan.
  // Keep the author's ordering of existing slides intact.
  if (page.index !== undefined) return { plan: next, at: page.index }
  for (let n = i + 1; n < plan.pages.length; n++) {
    const at = keys.indexOf(String(n))
    if (at >= 0) return { plan: next, at }
  }
  return { plan: next, at: opened.deck.slides.length }
}
export async function firstPage(source: MergeSlideSource) {
  const opened = await openPptx(await createBlankPptx())
  const result = runTxn(opened, { ops: [{ op: 'insertSlidePptx', source, at: 0, replace: true }] })
  if (!result.applied) throw new StudioError('guideConversion')
  const bytes = Buffer.from(await savePptx(opened))
  const reopened = await openPptx(bytes)
  if (
    reopened.deck.slides.length !== 1 ||
    !reopened.deck.slides[0].elements.length ||
    getSlideNotes(reopened.archive, reopened.deck.slides[0].path) !== (source.notes ?? '')
  )
    throw new StudioError('guideConversion')
  return { bytes, stamp: pageStamp(reopened, 0) }
}
