import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  mkdtempSync,
  readFileSync,
  renameSync,
  rmSync,
  symlinkSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { hostname, tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { StudioStore, inputOf, pdfState, studioHash } from '../src/studio'

let root: string
let store: StudioStore
async function fixture(name: string, marker: string) {
  const zip = new JSZip()
  const format = name.split('.').at(-1)!
  const part = (
    { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' } as Record<
      string,
      string
    >
  )[format]
  zip.file('[Content_Types].xml', '<Types/>')
  zip.file(part, '<test>' + marker + '</test>')
  zip.file('customXml/item1.xml', Buffer.from([0, 1, 32, 90, 128, 255]))
  const bytes = await zip.generateAsync({ type: 'nodebuffer' })
  const path = join(root, name)
  writeFileSync(path, bytes)
  return { path, bytes }
}
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), 'studio-'))
  store = new StudioStore(root)
  store.initialize()
})
afterEach(() => rmSync(root, { recursive: true, force: true }))
async function pair() {
  const v1 = await fixture('one.docx', 'V1')
  const other = await fixture('two.xlsx', 'original')
  const p = await store.importFiles(0, [v1.path, other.path])
  const [d, d2] = p.documents
  const base = inputOf(p.artifacts[0])
  const v2 = await fixture('next.docx', 'proposal')
  const next = await store.registerCandidate(1, d.id, v2.path, base)
  const candidate = next.artifacts.at(-1)!
  const path = store.path(d.workingPath)
  return { d, d2, v1, v2, path, base, candidate }
}

describe('root-backed office projects', () => {
  it.each(['docx', 'xlsx', 'pptx'])(
    'archives exact %s packages, including unmodified custom parts',
    async (format) => {
      const src = await fixture('report.' + format, 'original')
      const updated = await fixture('edit.' + format, 'manual')
      const p = await store.importFiles(0, [src.path, src.path])
      const [d, other] = p.documents
      expect(d.workingPath).not.toBe(other.workingPath)
      const path = store.path(d.workingPath)
      writeFileSync(path, updated.bytes)
      expect(store.inspect().working[d.id].savedInput).toBeUndefined()
      expect(() => store.checkpoint(1, d.id, p.artifacts[0].sha256)).toThrow('changed')
      const hash = studioHash(updated.bytes)
      const saved = store.checkpoint(1, d.id, hash)
      expect(saved.artifacts[2].basedOn).toEqual(inputOf(p.artifacts[0]))
      expect(store.checkpoint(2, d.id, hash).revision).toBe(2)
      const reopened = new StudioStore(root)
      expect(reopened.bytes(saved.artifacts[2])).toEqual(updated.bytes)
      expect(reopened.bytes(saved.artifacts[0])).toEqual(src.bytes)
      expect(readFileSync(store.path(other.workingPath))).toEqual(src.bytes)
      const untouched = async (bytes: Buffer) =>
        (await JSZip.loadAsync(bytes)).file('customXml/item1.xml')!.async('nodebuffer')
      expect(await untouched(reopened.bytes(saved.artifacts[2]))).toEqual(
        await untouched(src.bytes),
      )
      expect(reopened.inspect().working[d.id].savedInput).toEqual(inputOf(saved.artifacts[2]))
    },
  )
  it('rejects stale, dirty, forged and unknown baselines without modifying working bytes', async () => {
    const { d, v1, v2, path, base, candidate } = await pair()
    expect(() => store.adopt(2, d.id, candidate.id, () => false)).toThrow('dirty')
    expect(readFileSync(path)).toEqual(v1.bytes)
    await expect(
      store.registerCandidate(2, d.id, v2.path, { ...base, sha256: '0'.repeat(64) }),
    ).rejects.toThrow('invalidBase')
    const unknown = await store.registerCandidate(2, d.id, v2.path)
    expect(unknown.runs).toHaveLength(0)
    expect(() => store.adopt(3, d.id, unknown.artifacts.at(-1)!.id, () => true)).toThrow('conflict')
    const manual = await fixture('edited.docx', 'manual')
    writeFileSync(path, manual.bytes)
    expect(() => store.adopt(3, d.id, candidate.id, () => true)).toThrow('changed')
    store.checkpoint(3, d.id, studioHash(manual.bytes))
    expect(() => store.adopt(4, d.id, candidate.id, () => true)).toThrow('conflict')
    expect(readFileSync(path)).toEqual(manual.bytes)
    expect(store.bytes(candidate)).toEqual(v2.bytes)
    expect(() => store.checkpoint(3, d.id, studioHash(manual.bytes))).toThrow('revision')
  })
  it('checks both immutable and working files on adoption and restart', async () => {
    const { d, v1, path, candidate } = await pair()
    writeFileSync(store.path(candidate.path), v1.bytes)
    expect(() => store.adopt(2, d.id, candidate.id, () => true)).toThrow('changed')
    unlinkSync(path)
    const s = store.inspect()
    expect(s.files[candidate.id]).toBe('changed')
    expect(s.working[d.id].health).toBe('missing')
    expect(s.working[d.id].savedInput).toBeUndefined()
  })
  it('does not release a pending reload for an unrelated operation or hash', async () => {
    const { d, path, v2, candidate, base } = await pair()
    const next = store.adopt(2, d.id, candidate.id, () => true)
    expect(store.inspect().working[d.id].savedInput).toBeUndefined()
    const op = next.documents[0].reload!.operationId
    expect(readFileSync(path)).toEqual(v2.bytes)
    expect(() => store.confirmReload(next.revision, d.id, 'old', candidate.sha256)).toThrow(
      'conflict',
    )
    expect(() => store.confirmReload(next.revision, d.id, op, base.sha256)).toThrow('conflict')
    expect(() => store.checkpoint(next.revision, d.id, candidate.sha256)).toThrow('conflict')
    const latest = store.confirmReload(next.revision, d.id, op, candidate.sha256)
    expect(latest.documents[0].reload).toBeUndefined()
    expect(latest.documents[0].currentArtifactId).toBe(candidate.id)
  })
  it('refuses truncated working packages and stale reconciliation receipts', async () => {
    const { d, path, v2 } = await pair()
    const truncated = v2.bytes.subarray(0, 10)
    writeFileSync(path, truncated)
    await expect(store.reconcile(2, d.id, studioHash(truncated))).rejects.toThrow('invalidOffice')
    writeFileSync(path, v2.bytes)
    await expect(store.reconcile(2, d.id, studioHash(truncated))).rejects.toThrow('changed')
    expect(store.read().revision).toBe(2)
    const p = await store.reconcile(2, d.id, studioHash(v2.bytes))
    expect(p.documents[0].currentArtifactId).toBe(p.artifacts.at(-1)?.id)
  })
  it('does not publish an export if the working bytes changed during rendering', async () => {
    const { d, path, v2 } = await pair()
    await expect(
      store.exportPdf(
        2,
        d.id,
        { renderer: 'test', version: '1', scope: 'all', options: {} },
        async () => {
          writeFileSync(path, v2.bytes)
          return Buffer.from('%PDF-1.7\n%%EOF')
        },
      ),
    ).rejects.toThrow('pending')
    expect(store.read().runs).toEqual([])
    expect(store.read().revision).toBe(2)
  })
  it.each(['old', 'new', 'third'])(
    'recovers only the affected document at the %s disk boundary',
    async (mode) => {
      const { d, d2, path, v1, v2, candidate, base } = await pair()
      let count = 0
      expect(() =>
        store.adopt(2, d.id, candidate.id, () => {
          if (++count === 2) throw new Error('interrupt before rename')
          return true
        }),
      ).toThrow('interrupt')
      expect(store.read().documents[0].pending?.previous).toEqual(base)
      const third = await fixture('other.docx', 'unexpected')
      const disk = mode === 'old' ? v1.bytes : mode === 'new' ? v2.bytes : third.bytes
      writeFileSync(path, disk)
      const edit = await fixture('other.xlsx', 'unrelated newer work')
      writeFileSync(store.path(d2.workingPath), edit.bytes)
      const p = store.checkpoint(3, d2.id, studioHash(edit.bytes))
      const reopened = new StudioStore(root)
      const recovered = reopened.recover(p.revision)
      expect(recovered.documents[1].currentArtifactId).toBe(p.documents[1].currentArtifactId)
      expect(recovered.documents[0].currentArtifactId).toBe(
        mode === 'new' ? candidate.id : base.artifactId,
      )
      expect(!!recovered.documents[0].reload).toBe(mode === 'new')
      expect(readFileSync(path)).toEqual(disk)
      expect(reopened.inspect().working[d.id].health).toBe(mode === 'third' ? 'conflict' : 'ok')
      expect(reopened.bytes(p.artifacts[0])).toEqual(v1.bytes)
      expect(reopened.bytes(candidate)).toEqual(v2.bytes)
      expect(reopened.recover(recovered.revision)).toEqual(recovered)
    },
  )
  it('withholds PDF freshness for unknown, dirty, pending, stale and missing sources', async () => {
    const { d, path, v2 } = await pair()
    const unlinked = join(root, 'manual.pdf')
    writeFileSync(unlinked, '%PDF-1.7\n%%EOF')
    const p = await store.importFiles(2, [unlinked])
    expect(pdfState(store.inspect(), p.artifacts.at(-1)!)).toBe('unlinked')
    const exported = await store.exportPdf(
      3,
      d.id,
      { renderer: 'test', version: '1', scope: 'one page', options: {} },
      async (bytes) => {
        expect(studioHash(bytes)).toBe(p.artifacts[0].sha256)
        return Buffer.from('%PDF-1.7\n%%EOF')
      },
    )
    const pdf = exported.artifacts.at(-1)!
    const s = store.inspect()
    expect(pdfState(s, pdf)).toBe('current')
    s.working[d.id].editor = 'dirty'
    expect(pdfState(s, pdf)).toBe('unsaved')
    s.working[d.id].editor = 'saving'
    expect(pdfState(s, pdf)).toBe('pending')
    writeFileSync(path, v2.bytes)
    expect(pdfState(new StudioStore(root).inspect(), pdf)).toBe('pending')
    store.checkpoint(4, d.id, studioHash(v2.bytes))
    expect(pdfState(store.inspect(), pdf)).toBe('stale')
    unlinkSync(store.path(pdf.path))
    expect(pdfState(store.inspect(), pdf)).toBe('missing')
  })
  it('honors exclusive writers, root movement, future schemas and path boundaries', async () => {
    const { d } = await pair()
    const lock = join(store.meta, 'write.lock')
    writeFileSync(lock, JSON.stringify({ pid: process.pid, host: hostname() }))
    expect(() => store.recover(2)).toThrow('locked')
    unlinkSync(lock)
    const p = store.read()
    renameSync(root, root + '-moved')
    root += '-moved'
    store = new StudioStore(root)
    expect(store.read().id).toBe(p.id)
    expect(() => store.path('work/../project.json')).toThrow('unsafePath')
    renameSync(store.path(d.workingPath), join(root, 'backup'))
    symlinkSync(join(root, 'backup'), store.path(d.workingPath))
    expect(() => store.inspect()).toThrow('unsafePath')
    const future = JSON.stringify({ ...p, schemaVersion: 2 })
    writeFileSync(join(store.meta, 'project.json'), future)
    expect(() => store.initialize()).toThrow('unsupportedSchema')
    expect(readFileSync(join(store.meta, 'project.json'), 'utf8')).toBe(future)
  })
})
