// Verify the public assets without executing the downloaded application.
const { execFileSync } = require('node:child_process')
const { createHash } = require('node:crypto')
const { mkdtempSync, readFileSync, rmSync, statSync, accessSync, constants } = require('node:fs')
const { tmpdir } = require('node:os')
const { join, resolve } = require('node:path')
const assert = require('node:assert/strict')
const { version } = require('../apps/shell/package.json')
const dir = resolve(process.argv[2])
const revision = process.argv[3]
const run = (bin, ...args) => execFileSync(bin, args, { encoding: 'utf8' }).trim()
const name = `GenOffice-${version}-arm64.zip`
const zip = join(dir, name)
const bytes = readFileSync(zip)
const sha256 = createHash('sha256').update(bytes).digest('hex')
const sha512 = createHash('sha512').update(bytes).digest('base64')
assert.equal(readFileSync(join(dir, 'SHA256SUMS'), 'utf8'), sha256 + '  ' + name + '\n')
const feed = readFileSync(join(dir, 'latest-mac.yml'), 'utf8')
const date = /^releaseDate: '([^']+)'$/m.exec(feed)?.[1]
assert.equal(new Date(date).toISOString(), date)
assert.equal(
  feed,
  `version: ${version}
files:
  - url: ${name}
    sha512: ${sha512}
    size: ${statSync(zip).size}
path: ${name}
sha512: ${sha512}
releaseDate: '${date}'
`,
)
const temp = mkdtempSync(join(tmpdir(), 'verify-mac-'))
try {
  run('ditto', '-x', '-k', zip, temp)
  const app = join(temp, 'GenOffice.app')
  const extension = join(app, 'Contents/PlugIns/GenOfficePreview.appex')
  const plist = (dir) =>
    JSON.parse(run('plutil', '-convert', 'json', '-o', '-', join(dir, 'Contents/Info.plist')))
  const info = plist(app)
  assert.equal(info.CFBundleIdentifier, 'com.genoffice.app')
  assert.equal(info.CFBundleShortVersionString, version)
  assert.equal(info.GenOfficeBuildRevision, revision)
  assert(info.CFBundleDocumentTypes.every((t) => t.LSHandlerRank === 'Alternate'))
  assert.equal(run('lipo', '-archs', join(app, 'Contents/MacOS/GenOffice')), 'arm64')
  run('codesign', '--verify', '--deep', '--strict', app)
  assert.deepEqual(plist(extension).NSExtension.NSExtensionAttributes.QLSupportedContentTypes, [
    'org.openxmlformats.wordprocessingml.document',
  ])
  assert(
    run('codesign', '-d', '--entitlements', ':-', extension).includes(
      'com.apple.security.app-sandbox',
    ),
  )
  const res = join(app, 'Contents/Resources')
  const update = readFileSync(join(res, 'app-update.yml'), 'utf8')
  assert(update.includes('url: https://github.com/othercat/genoffice/releases/latest/download/\n'))
  for (const item of ['native/xlsx-sidecar', 'cli/genoffice', 'ocr/vision-ocr'])
    accessSync(join(res, item), constants.X_OK)
  console.log('Verified', name, revision, sha256)
} finally {
  rmSync(temp, { recursive: true, force: true })
}
