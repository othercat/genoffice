// Local development entry. Uses the exact root store the shell imports.
// Node 22.12+ with --experimental-strip-types. No Electron or UI driver.
import { execFileSync } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import {
  StudioStore,
  byId,
  inputOf,
  pdfState,
  studioHash,
} from '../packages/project-store/src/studio.ts'

const help = [
  'node --experimental-strip-types tools/office-studio.mjs COMMAND ...',
  '  inspect-project ROOT',
  '  register-candidate ROOT REVISION DOCUMENT_ID FILE [BASE_ARTIFACT_ID SHA256]',
  '  revise-docx ROOT REVISION DOCUMENT_ID FIND REPLACEMENT',
  '  export-pdf ROOT REVISION DOCUMENT_ID',
  'Omit both base arguments only for a review-only candidate. No command adopts files.',
  'revise-docx replaces a single plain text occurrence in one XML text run.',
  'export-pdf uses the built checkout and renders the last reconciled saved version.',
].join('\n')
const [command, root, revision, id, ...args] = process.argv.slice(2)
const repo = resolve(import.meta.dirname, '..')
async function main() {
  if (!root) throw new Error(help)
  const store = new StudioStore(root)
  const snapshot = store.inspect()
  const { project } = snapshot
  if (command === 'inspect-project') {
    const pdf = Object.fromEntries(
      project.artifacts
        .filter((a) => /\.pdf$/i.test(a.path))
        .map((a) => [a.id, pdfState(snapshot, a)]),
    )
    return { ...snapshot, pdf, editorState: 'unavailable' }
  }
  const rev = Number(revision)
  if (!id || rev !== project.revision)
    throw new Error('Provide the latest revision and document ID. Inspect the project again.')
  const doc = byId(project.documents, id)
  const source = byId(project.artifacts, doc.currentArtifactId)
  let result
  if (command === 'register-candidate' && (args.length === 1 || args.length === 3)) {
    const [file, artifactId, sha256] = args
    result = await store.registerCandidate(
      rev,
      id,
      resolve(file),
      args.length === 3 ? { artifactId, sha256 } : undefined,
    )
  } else if (command === 'revise-docx' && args.length === 2) {
    const [find, replacement] = args
    if (doc.format !== 'docx' || !snapshot.working[id].savedInput || doc.reload)
      throw new Error('A reconciled DOCX is required')
    if (!find || !replacement || find === replacement || /[<>&]/.test(find + replacement))
      throw new Error('Use two different plain text strings')
    const zip = await JSZip.loadAsync(store.bytes(source))
    const part = 'word/document.xml'
    const xml = await zip.file(part).async('string')
    const start = xml.indexOf(find)
    if (
      start < 0 ||
      xml.lastIndexOf(find) !== start ||
      !/<w:t(?:\s[^>]*)?>[^<]*$/.test(xml.slice(0, start))
    )
      throw new Error('Find exactly one occurrence inside a w:t run')
    zip.file(
      part,
      xml.replace(find, () => replacement),
    )
    const file = store.path('runs/' + randomUUID() + '.docx')
    const output = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    writeFileSync(file, output, { flag: 'wx' })
    const check = await JSZip.loadAsync(readFileSync(file), { checkCRC32: true })
    if ((await check.file(part).async('string')) !== xml.replace(find, () => replacement))
      throw new Error('Output verification failed')
    result = await store.registerCandidate(rev, id, file, inputOf(source), {
      executor: { kind: 'GenOffice revise-docx', version: process.version },
      summary: 'Replaced one text occurrence in word/document.xml',
      checks: [
        'Matched one w:t run',
        'Reopened ZIP with CRC32',
        'Verified document XML',
        'SHA-256',
      ],
    })
  } else if (command === 'export-pdf' && args.length === 0) {
    const version = JSON.parse(readFileSync(join(repo, 'apps/shell/package.json'), 'utf8')).version
    const scope =
      doc.format === 'xlsx'
        ? 'All visible sheets'
        : doc.format === 'pptx'
          ? 'All slides'
          : 'All pages'
    result = await store.exportPdf(
      rev,
      id,
      { renderer: 'GenOffice headless', version, scope, options: {} },
      (bytes, format) => {
        const key = randomUUID()
        const input = store.path('runs/' + key + '.' + format)
        const output = store.path('runs/' + key + '.pdf')
        writeFileSync(input, bytes, { flag: 'wx' })
        const env = { ...process.env }
        delete env.GENOFFICE_APP_BIN
        const stdout = execFileSync(
          process.execPath,
          [
            join(repo, 'packages/cli/dist/genoffice.cjs'),
            'convert',
            input,
            '--to',
            'pdf',
            '--out',
            output,
            '--json',
          ],
          { cwd: repo, env, encoding: 'utf8', timeout: 200000 },
        )
        if (JSON.parse(stdout).status !== 'ok' || studioHash(readFileSync(input)) !== source.sha256)
          throw new Error('Export or source verification failed')
        return Promise.resolve(readFileSync(output))
      },
    )
  } else throw new Error(help)
  const artifact = result.artifacts.at(-1)
  return {
    projectId: result.id,
    revision: result.revision,
    documentId: id,
    artifactId: artifact.id,
    artifact,
  }
}
if (!command || command === '--help') console.log(help)
else {
  try {
    console.log(JSON.stringify({ ok: true, ...(await main()) }, null, 2))
  } catch (error) {
    console.error(
      JSON.stringify({
        ok: false,
        code: error.code ?? 'invalidRequest',
        retryable: error.retryable ?? false,
        error: error.message,
      }),
    )
    process.exitCode = 1
  }
}
