// Verify a real, manually saved Harbor sample. This never drives an editor.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { StudioStore, byId, inputOf } from '../packages/project-store/src/studio.ts'

const [root, originals] = process.argv.slice(2)
assert(root && originals, 'Pass the project root and the original sample directory')
const store = new StudioStore(root)
const { project, files } = store.inspect()
const cases = [
  ['Brief.docx', 'word/document.xml', /Draft forecast updated/, /North pier 42/, 'word/styles.xml'],
  [
    'Budget.xlsx',
    'xl/worksheets/sheet1.xml',
    /<c r="B2"[^>]*><v>73<\/v>/,
    /<t>North<\/t>/,
    '_rels/.rels',
  ],
  [
    'Review.pptx',
    'ppt/slides/slide1.xml',
    /Harbor schedule/,
    /North pier 42/,
    'ppt/theme/theme1.xml',
  ],
]
for (const [title, part, edit, retained, untouched] of cases) {
  const saved = project.artifacts.find(
    (a) => a.title === title && a.role === 'checkpoint' && a.producer === 'manual',
  )
  assert(saved, 'Missing a manual checkpoint for ' + title)
  const source = byId(project.artifacts, saved.basedOn.artifactId)
  assert.equal(source.role, 'source')
  assert.equal(saved.documentId, source.documentId)
  assert.deepEqual(saved.basedOn, inputOf(source))
  assert.equal(files[saved.id], 'ok')
  const original = readFileSync(join(originals, title))
  assert.deepEqual(store.bytes(source), original)
  const before = await JSZip.loadAsync(original, { checkCRC32: true })
  const after = await JSZip.loadAsync(store.bytes(saved), { checkCRC32: true })
  const text = await after.file(part).async('string')
  assert.doesNotMatch(await before.file(part).async('string'), edit)
  assert.match(text, edit)
  assert.match(text, retained)
  const preserved = async (zip) => zip.file(untouched).async('nodebuffer')
  assert.deepEqual(await preserved(after), await preserved(before))
  console.log(JSON.stringify({ title, sha256: saved.sha256, edited: part, preserved: untouched }))
}
