import { createHash, randomUUID } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  linkSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  realpathSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { hostname } from 'node:os'
import { basename, dirname, extname, join, resolve } from 'node:path'
import JSZip from 'jszip'

export type OfficeFormat = 'docx' | 'xlsx' | 'pptx'
export interface InputRef {
  artifactId: string
  sha256: string
}
export interface Adoption {
  operationId: string
  documentId: string
  previous: InputRef
  next: InputRef
}
export interface StudioDocument {
  id: string
  title: string
  format: OfficeFormat
  workingPath: string
  currentArtifactId: string
  presentation?: {
    planId: string
    version: string
    locked: number[]
    stamps: Record<string, string>
  }
  pending?: Adoption
  reload?: Adoption
}
export interface StudioArtifact {
  id: string
  title: string
  path: string
  sizeBytes: number
  sha256: string
  role: 'source' | 'material' | 'checkpoint' | 'candidate' | 'export'
  producer: 'import' | 'manual' | 'external' | 'exporter' | 'ppt-master'
  documentId?: string
  reviewStatus: 'accepted' | 'unreviewed' | 'rejected'
  basedOn?: InputRef
  derivedFrom?: InputRef
  exportInfo?: {
    renderer: string
    version: string
    scope: string
    options: Record<string, unknown>
  }
  parentArtifactIds: string[]
  createdAt: string
  runId?: string
  stageId?: string
}
export interface StudioRun {
  id: string
  workflowId?: string
  workflowHash?: string
  status: 'completed' | 'failed' | 'interrupted'
  executor: { kind: string; version?: string }
  inputs: InputRef[]
  outputArtifactIds: string[]
  summary: string
  checks: string[]
  finishedAt: string
}
export interface StudioProject {
  schemaVersion: 1
  id: string
  title: string
  revision: number
  createdAt: string
  updatedAt: string
  documents: StudioDocument[]
  artifacts: StudioArtifact[]
  runs: StudioRun[]
  stages: { id: string; title: string }[]
  workflows: { id: string; path: string; sha256: string }[]
}
export type FileHealth = 'ok' | 'missing' | 'changed'
export type EditorState =
  'clean' | 'dirty' | 'saving' | 'failed' | 'loading' | 'reloadFailed' | 'busy'
export interface WorkingState {
  health: FileHealth | 'conflict' | 'recovering'
  sha256?: string
  savedInput?: InputRef
  editor?: EditorState
}
export interface StudioSnapshot {
  root: string
  project: StudioProject
  files: Record<string, FileHealth>
  working: Record<string, WorkingState>
}

export class StudioError extends Error {
  code: string
  retryable: boolean
  constructor(code: string, retryable = false) {
    super(code)
    this.code = code
    this.retryable = retryable
  }
}
function requireState(value: unknown, code = 'invalidProject'): asserts value {
  if (!value) throw new StudioError(code)
}
const officeParts = {
  docx: 'word/document.xml',
  xlsx: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml',
}
function formatOf(file: string) {
  const ext = extname(file).slice(1).toLowerCase()
  return Object.hasOwn(officeParts, ext) ? (ext as OfficeFormat) : undefined
}
export function studioHash(bytes: Uint8Array) {
  return createHash('sha256').update(bytes).digest('hex')
}
export function inputOf(a: StudioArtifact): InputRef {
  return { artifactId: a.id, sha256: a.sha256 }
}
function matches(ref: InputRef | undefined, a: StudioArtifact) {
  return ref?.artifactId === a.id && ref.sha256 === a.sha256
}
export function byId<T extends { id: string }>(list: T[], id: string): T {
  const item = list.find((i) => i.id === id)
  requireState(item, 'unknownId')
  return item
}
export function pdfState(s: StudioSnapshot, a: StudioArtifact) {
  if (s.files[a.id] !== 'ok') return 'missing'
  if (!a.derivedFrom) return 'unlinked'
  const source = s.project.artifacts.find((i) => i.id === a.derivedFrom?.artifactId)
  const doc = s.project.documents.find((i) => i.id === a.documentId)
  if (
    !doc ||
    !source ||
    source.documentId !== doc.id ||
    !matches(a.derivedFrom, source) ||
    s.files[source.id] !== 'ok'
  )
    return 'missing'
  const w = s.working[doc.id]
  if (!w || w.health === 'missing' || s.files[doc.currentArtifactId] !== 'ok') return 'missing'
  if (
    w.health !== 'ok' ||
    !w.savedInput ||
    w.editor === 'saving' ||
    w.editor === 'loading' ||
    w.editor === 'busy' ||
    w.editor === 'reloadFailed'
  )
    return 'pending'
  if (source.id !== doc.currentArtifactId) return 'stale'
  return w.editor === 'dirty' || w.editor === 'failed' ? 'unsaved' : 'current'
}
async function checkOffice(bytes: Buffer, format: OfficeFormat) {
  try {
    const zip = await JSZip.loadAsync(bytes)
    requireState(zip.file('[Content_Types].xml') && zip.file(officeParts[format]), 'invalidOffice')
  } catch {
    throw new StudioError('invalidOffice')
  }
}
function syncWrite(path: string, data: string | Buffer) {
  const fd = openSync(path, 'wx', 0o600)
  try {
    writeFileSync(fd, data)
    fsyncSync(fd)
  } finally {
    closeSync(fd)
  }
}
function replace(path: string, data: string | Buffer, check?: () => void) {
  const tmp = join(dirname(path), '.' + randomUUID() + '.tmp')
  syncWrite(tmp, data)
  try {
    check?.()
    renameSync(tmp, path)
    if (process.platform !== 'win32') {
      const fd = openSync(dirname(path), 'r')
      try {
        fsyncSync(fd)
      } finally {
        closeSync(fd)
      }
    }
  } finally {
    if (existsSync(tmp)) unlinkSync(tmp)
  }
}
function missing(err: unknown) {
  return (err as NodeJS.ErrnoException).code === 'ENOENT'
}
function noLink(path: string) {
  try {
    requireState(!lstatSync(path).isSymbolicLink(), 'unsafePath')
  } catch (error) {
    if (!missing(error)) throw error
  }
  return path
}
function validName(name: string) {
  return !!name && !/[\\/\0]/.test(name) && name !== '.' && name !== '..'
}
function validate(p: StudioProject) {
  requireState(p.schemaVersion === 1, 'unsupportedSchema')
  requireState(
    p.id &&
      Number.isSafeInteger(p.revision) &&
      p.revision >= 0 &&
      Array.isArray(p.documents) &&
      Array.isArray(p.artifacts) &&
      Array.isArray(p.runs) &&
      Array.isArray(p.stages) &&
      Array.isArray(p.workflows),
  )
  const ids = new Set<string>(),
    paths = new Set<string>()
  for (const item of [...p.documents, ...p.artifacts, ...p.runs]) {
    requireState(typeof item.id === 'string' && /^[a-z0-9-]+$/i.test(item.id) && !ids.has(item.id))
    ids.add(item.id)
  }
  function unique(path: string, groups: string[]) {
    const parts = path.split('/')
    requireState(
      parts.length === 2 &&
        groups.includes(parts[0]!) &&
        validName(parts[1]!) &&
        !paths.has(path.toLowerCase()),
      'unsafePath',
    )
    paths.add(path.toLowerCase())
  }
  for (const a of p.artifacts) {
    unique(a.path, ['inputs', 'artifacts', 'exports'])
    requireState(
      validName(a.title) && extname(a.title).toLowerCase() === extname(a.path).toLowerCase(),
    )
    requireState(/^[0-9a-f]{64}$/.test(a.sha256) && Array.isArray(a.parentArtifactIds))
    if (a.documentId) byId(p.documents, a.documentId)
    if (a.role === 'candidate' || a.role === 'source' || a.role === 'checkpoint') {
      requireState(a.documentId && formatOf(a.path) === byId(p.documents, a.documentId).format)
    }
    if (a.role === 'export')
      requireState(!!a.derivedFrom && !!a.exportInfo && extname(a.path) === '.pdf')
    else requireState(!a.derivedFrom)
  }
  for (const d of p.documents) {
    unique(d.workingPath, ['work'])
    requireState(formatOf(d.workingPath) === d.format && !!d.format)
    const a = byId(p.artifacts, d.currentArtifactId)
    requireState(
      a.documentId === d.id && a.reviewStatus === 'accepted' && formatOf(a.path) === d.format,
    )
    if (d.presentation) {
      const { planId, version, locked, stamps } = d.presentation
      const plan = byId(p.artifacts, planId)
      requireState(
        d.format === 'pptx' &&
          plan.role === 'material' &&
          plan.producer === 'ppt-master' &&
          extname(plan.path) === '.json' &&
          typeof version === 'string' &&
          Array.isArray(locked) &&
          locked.every((i) => Number.isSafeInteger(i) && i >= 0 && i < 100) &&
          stamps &&
          typeof stamps === 'object' &&
          !Array.isArray(stamps) &&
          Object.entries(stamps).every(
            ([i, hash]) => /^\d{1,2}$/.test(i) && /^[0-9a-f]{64}$/.test(hash),
          ),
      )
    }
    const intent = d.pending ?? d.reload
    if (intent) {
      const next = byId(p.artifacts, intent.next.artifactId)
      const prev = byId(p.artifacts, intent.previous.artifactId)
      requireState(
        !(d.pending && d.reload) &&
          intent.documentId === d.id &&
          next.documentId === d.id &&
          prev.documentId === d.id &&
          next.role === 'candidate' &&
          matches(intent.next, next) &&
          matches(intent.previous, prev) &&
          matches(next.basedOn, prev) &&
          d.currentArtifactId === (d.pending ? prev.id : next.id),
      )
    }
  }
}
function health(path: string, expected: string) {
  try {
    const sha256 = studioHash(readFileSync(path))
    return { sha256, health: sha256 === expected ? ('ok' as const) : ('changed' as const) }
  } catch (error) {
    if (!missing(error)) throw error
    return { health: 'missing' as const }
  }
}
const dirs = ['inputs', 'work', 'artifacts', 'exports', 'runs'] as const

// One project directory, one manifest. No dependency on Electron or userData.
export class StudioStore {
  readonly root: string
  readonly meta: string
  private readonly manifest: string
  constructor(root: string) {
    this.root = realpathSync(resolve(root))
    this.meta = noLink(join(this.root, '.office-studio'))
    this.manifest = noLink(join(this.meta, 'project.json'))
  }
  initialize() {
    mkdirSync(this.meta, { recursive: true })
    return this.lock(() => {
      if (existsSync(this.manifest)) return this.read()
      for (const name of dirs) mkdirSync(noLink(join(this.root, name)), { recursive: true })
      const now = new Date().toISOString()
      const project: StudioProject = {
        schemaVersion: 1,
        id: randomUUID(),
        title: basename(this.root),
        revision: 0,
        createdAt: now,
        updatedAt: now,
        documents: [],
        artifacts: [],
        runs: [],
        stages: [],
        workflows: [],
      }
      replace(this.manifest, JSON.stringify(project, null, 2))
      return project
    })
  }
  read(): StudioProject {
    noLink(this.meta)
    const p = JSON.parse(readFileSync(noLink(this.manifest), 'utf8')) as StudioProject
    validate(p)
    return p
  }
  path(relative: string) {
    const [dir, name, ...rest] = relative.split('/')
    requireState(
      dir && name && !rest.length && dirs.some((i) => i === dir) && validName(name),
      'unsafePath',
    )
    return noLink(join(noLink(join(this.root, dir)), name))
  }
  bytes(a: StudioArtifact) {
    const bytes = readFileSync(this.path(a.path))
    requireState(studioHash(bytes) === a.sha256, 'changed')
    return bytes
  }
  inspect(): StudioSnapshot {
    const project = this.read()
    const files: StudioSnapshot['files'] = {},
      working: StudioSnapshot['working'] = {}
    for (const a of project.artifacts) files[a.id] = health(this.path(a.path), a.sha256).health
    for (const d of project.documents) {
      const a = byId(project.artifacts, d.currentArtifactId)
      const state: WorkingState = health(this.path(d.workingPath), a.sha256)
      if (d.pending)
        state.health = [d.pending.previous.sha256, d.pending.next.sha256].includes(
          state.sha256 ?? '',
        )
          ? 'recovering'
          : 'conflict'
      if (!d.pending && !d.reload && state.health === 'ok' && files[a.id] === 'ok')
        state.savedInput = inputOf(a)
      working[d.id] = state
    }
    return { root: this.root, project, files, working }
  }
  // Publish a fully written owner with an exclusive link. A dead local owner
  // may be reclaimed after a crash. Never steal a live or foreign host lock.
  private lock<T>(fn: () => T): T {
    const path = noLink(join(noLink(this.meta), 'write.lock'))
    const owner = path + '.' + randomUUID()
    syncWrite(owner, JSON.stringify({ pid: process.pid, host: hostname() }))
    try {
      try {
        linkSync(owner, path)
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
        const busy = new StudioError('locked', true)
        const previous = lstatSync(path)
        const info = JSON.parse(readFileSync(path, 'utf8'))
        if (info.host !== hostname() || !Number.isSafeInteger(info.pid) || info.pid < 1) throw busy
        try {
          process.kill(info.pid, 0)
          throw busy
        } catch (e) {
          if ((e as NodeJS.ErrnoException).code !== 'ESRCH') throw busy
        }
        // Two writers can notice the same dead PID. Only one may remove
        // that inode, or a late contender could unlink a live successor.
        const claim = path + '.reap-' + previous.ino
        try {
          linkSync(owner, claim)
        } catch {
          throw busy
        }
        try {
          if (lstatSync(path).ino !== previous.ino) throw busy
          unlinkSync(path)
          linkSync(owner, path)
        } catch {
          throw busy
        } finally {
          unlinkSync(claim)
        }
      }
      try {
        // The link itself now holds the owner data even if the process exits.
        unlinkSync(owner)
        return fn()
      } finally {
        unlinkSync(path)
      }
    } finally {
      if (existsSync(owner)) unlinkSync(owner)
    }
  }
  private commit(p: StudioProject) {
    validate(p)
    p.revision++
    p.updatedAt = new Date().toISOString()
    replace(this.manifest, JSON.stringify(p, null, 2))
  }
  private change(expected: number, mutate: (p: StudioProject) => boolean) {
    return this.lock(() => {
      const p = this.read()
      if (expected !== p.revision) throw new StudioError('revision', true)
      if (mutate(p)) this.commit(p)
      return p
    })
  }
  private archive(
    p: StudioProject,
    bytes: Buffer,
    fields: Pick<StudioArtifact, 'title' | 'role' | 'producer'> & Partial<StudioArtifact>,
  ) {
    const id = randomUUID()
    const dir =
      fields.role === 'source' || fields.role === 'material'
        ? 'inputs'
        : fields.role === 'export'
          ? 'exports'
          : 'artifacts'
    const path = dir + '/' + id + extname(fields.title).toLowerCase()
    const a: StudioArtifact = {
      reviewStatus: 'unreviewed',
      parentArtifactIds: [],
      ...fields,
      id,
      path,
      createdAt: new Date().toISOString(),
      sha256: studioHash(bytes),
      sizeBytes: bytes.length,
    }
    syncWrite(this.path(path), bytes)
    this.bytes(a)
    p.artifacts.push(a)
    return a
  }
  async importFiles(expected: number, paths: string[]) {
    const entries = await Promise.all(
      paths.map(async (path) => {
        const title = basename(path),
          format = formatOf(path),
          bytes = readFileSync(path)
        if (format) await checkOffice(bytes, format)
        return { title, format, bytes }
      }),
    )
    return this.change(expected, (p) => {
      for (const { title, format, bytes } of entries) {
        const documentId = format ? randomUUID() : undefined
        const source = this.archive(p, bytes, {
          role: format ? 'source' : 'material',
          producer: 'import',
          title,
          ...(documentId ? { documentId } : {}),
          reviewStatus: 'accepted',
        })
        if (!format || !documentId) continue
        const workingPath = 'work/' + documentId.slice(0, 8) + '-' + title
        syncWrite(this.path(workingPath), bytes)
        p.documents.push({
          id: documentId,
          title,
          format,
          workingPath,
          currentArtifactId: source.id,
        })
      }
      return entries.length > 0
    })
  }
  // The guided workflow creates an independent working file. The original
  // recipe and first slide remain available after edits, saves and restarts.
  async startPresentation(
    expected: number,
    input: {
      title: string
      plan: Buffer
      bytes: Buffer
      materials: string[]
      version: string
      workflowHash: string
      stamp: string
    },
  ) {
    await checkOffice(input.bytes, 'pptx')
    const id = randomUUID()
    this.change(expected, (p) => {
      const title = input.title
      requireState(validName(title) && formatOf(title) === 'pptx', 'unsafePath')
      const sources = [...new Set(input.materials)].map((key) => {
        const a = byId(p.artifacts, key)
        this.bytes(a)
        return a
      })
      const plan = this.archive(p, input.plan, {
        role: 'material',
        title: title.slice(0, -5) + '.plan.json',
        producer: 'ppt-master',
        parentArtifactIds: sources.map((a) => a.id),
        reviewStatus: 'accepted',
      })
      const runId = randomUUID()
      const a = this.archive(p, input.bytes, {
        title,
        role: 'source',
        producer: 'ppt-master',
        documentId: id,
        reviewStatus: 'accepted',
        parentArtifactIds: [plan.id],
        runId,
      })
      const workingPath = 'work/' + id.slice(0, 8) + '-' + title
      syncWrite(this.path(workingPath), input.bytes)
      p.documents.push({
        id,
        title,
        format: 'pptx',
        workingPath,
        currentArtifactId: a.id,
        presentation: {
          planId: plan.id,
          version: input.version,
          locked: [],
          stamps: { 0: input.stamp },
        },
      })
      p.runs.push({
        id: runId,
        workflowId: 'presentation-wizard',
        workflowHash: input.workflowHash,
        executor: { kind: 'ppt-master', version: input.version },
        status: 'completed',
        inputs: [...sources, plan].map(inputOf),
        outputArtifactIds: [a.id],
        summary: 'Created the editable first slide',
        checks: ['DrawingML', 'PPTX reopen'],
        finishedAt: new Date().toISOString(),
      })
      return true
    })
    return id
  }
  updatePresentation(
    expected: number,
    id: string,
    apply: (state: NonNullable<StudioDocument['presentation']>) => void,
    plan?: Buffer,
  ) {
    return this.change(expected, (p) => {
      const doc = byId(p.documents, id)
      requireState(doc.presentation && !doc.pending && !doc.reload, 'conflict')
      const previous = byId(p.artifacts, doc.presentation.planId)
      this.bytes(previous)
      apply(doc.presentation)
      if (plan && previous.sha256 !== studioHash(plan)) {
        doc.presentation.planId = this.archive(p, plan, {
          title: previous.title,
          role: 'material',
          producer: 'ppt-master',
          parentArtifactIds: [previous.id],
          reviewStatus: 'accepted',
        }).id
      }
      return true
    })
  }
  // expectedHash binds a native save receipt (or an explicit reconciliation)
  // to the exact bytes observed before acquiring this revision.
  async reconcile(expected: number, id: string, expectedHash: string) {
    const d = byId(this.read().documents, id)
    const bytes = readFileSync(this.path(d.workingPath))
    requireState(studioHash(bytes) === expectedHash, 'changed')
    await checkOffice(bytes, d.format)
    return this.checkpoint(expected, id, expectedHash)
  }
  checkpoint(expected: number, id: string, expectedHash: string) {
    return this.change(expected, (p) => {
      const d = byId(p.documents, id),
        prev = byId(p.artifacts, d.currentArtifactId)
      requireState(!d.pending && !d.reload, 'conflict')
      const bytes = readFileSync(this.path(d.workingPath))
      requireState(studioHash(bytes) === expectedHash, 'changed')
      this.bytes(prev)
      if (expectedHash === prev.sha256) return false
      const a = this.archive(p, bytes, {
        title: d.title,
        role: 'checkpoint',
        producer: 'manual',
        documentId: id,
        reviewStatus: 'accepted',
        parentArtifactIds: [prev.id],
        basedOn: inputOf(prev),
      })
      d.currentArtifactId = a.id
      return true
    })
  }
  async registerCandidate(
    expected: number,
    id: string,
    file: string,
    base?: InputRef,
    receipt?: Pick<StudioRun, 'executor' | 'summary' | 'checks'>,
  ) {
    const bytes = readFileSync(file),
      format = formatOf(file)
    requireState(format, 'invalidOffice')
    await checkOffice(bytes, format)
    return this.change(expected, (p) => {
      const d = byId(p.documents, id)
      requireState(d.format === format, 'invalidOffice')
      if (base) {
        const prev = byId(p.artifacts, base.artifactId)
        requireState(
          prev.documentId === id &&
            prev.reviewStatus === 'accepted' &&
            matches(base, prev) &&
            prev.sha256 !== studioHash(bytes),
          'invalidBase',
        )
        this.bytes(prev)
      }
      const stage = { id: randomUUID(), title: basename(file) }
      p.stages.push(stage)
      const a = this.archive(p, bytes, {
        title: stage.title,
        role: 'candidate',
        producer: 'external',
        stageId: stage.id,
        documentId: id,
        ...(base ? { basedOn: base } : {}),
        parentArtifactIds: base ? [base.artifactId] : [],
      })
      if (receipt) this.record(p, a, base ? [base] : [], receipt)
      return true
    })
  }
  private record(
    p: StudioProject,
    a: StudioArtifact,
    inputs: InputRef[],
    receipt: Pick<StudioRun, 'executor' | 'summary' | 'checks'>,
  ) {
    a.runId = randomUUID()
    p.runs.push({
      ...receipt,
      id: a.runId,
      status: 'completed',
      inputs,
      outputArtifactIds: [a.id],
      finishedAt: a.createdAt,
    })
  }
  async exportPdf(
    expected: number,
    id: string,
    info: NonNullable<StudioArtifact['exportInfo']>,
    render: (input: Buffer, format: OfficeFormat) => Promise<Buffer>,
  ) {
    const s = this.inspect(),
      d = byId(s.project.documents, id),
      source = byId(s.project.artifacts, d.currentArtifactId)
    requireState(
      expected === s.project.revision && s.working[id]?.savedInput && !d.reload,
      'pending',
    )
    const pdf = await render(this.bytes(source), d.format)
    requireState(pdf.subarray(0, 5).toString() === '%PDF-' && pdf.includes('%%EOF'), 'invalidPdf')
    return this.change(expected, (p) => {
      this.bytes(source)
      requireState(health(this.path(d.workingPath), source.sha256).health === 'ok', 'pending')
      const ref = inputOf(source)
      const a = this.archive(p, pdf, {
        title: basename(d.title, extname(d.title)) + '.pdf',
        role: 'export',
        producer: 'exporter',
        documentId: id,
        derivedFrom: ref,
        exportInfo: info,
        parentArtifactIds: [source.id],
      })
      this.record(p, a, [ref], {
        executor: { kind: info.renderer, version: info.version },
        summary: info.scope,
        checks: ['PDF header and EOF', 'SHA-256'],
      })
      return true
    })
  }
  adopt(expected: number, id: string, candidateId: string, checkClean: () => boolean) {
    return this.change(expected, (p) => {
      const d = byId(p.documents, id),
        next = byId(p.artifacts, candidateId),
        old = byId(p.artifacts, d.currentArtifactId)
      requireState(
        !d.pending &&
          !d.reload &&
          next.role === 'candidate' &&
          next.documentId === id &&
          next.reviewStatus === 'unreviewed' &&
          matches(next.basedOn, old),
        'conflict',
      )
      const path = this.path(d.workingPath)
      const verify = () => {
        requireState(health(path, old.sha256).health === 'ok', 'changed')
        requireState(checkClean(), 'dirty')
      }
      this.bytes(old)
      const data = this.bytes(next)
      verify()
      d.pending = {
        operationId: randomUUID(),
        documentId: id,
        previous: inputOf(old),
        next: inputOf(next),
      }
      this.commit(p)
      replace(path, data, verify)
      requireState(health(path, next.sha256).health === 'ok', 'conflict')
      this.accept(d, next)
      return true
    })
  }
  private accept(d: StudioDocument, a: StudioArtifact) {
    requireState(d.pending)
    d.reload = d.pending
    delete d.pending
    a.reviewStatus = 'accepted'
    d.currentArtifactId = a.id
  }
  recover(expected: number) {
    return this.change(expected, (p) => {
      let changed = false
      for (const d of p.documents) {
        if (!d.pending) continue
        const { previous, next } = d.pending
        const disk = health(this.path(d.workingPath), previous.sha256)
        if (disk.sha256 === previous.sha256) delete d.pending
        else if (disk.sha256 === next.sha256) {
          const a = byId(p.artifacts, next.artifactId)
          if (health(this.path(a.path), a.sha256).health !== 'ok') continue
          this.accept(d, a)
        } else continue
        changed = true
      }
      return changed
    })
  }
  confirmReload(expected: number, id: string, operationId: string, hash: string) {
    return this.change(expected, (p) => {
      const d = byId(p.documents, id)
      requireState(
        d.reload?.operationId === operationId &&
          d.reload.next.sha256 === hash &&
          health(this.path(d.workingPath), hash).health === 'ok',
        'conflict',
      )
      this.bytes(byId(p.artifacts, d.currentArtifactId))
      delete d.reload
      return true
    })
  }
}
