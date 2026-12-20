// Verify the public assets without executing the downloaded application.
const { execFileSync } = require('node:child_process')
const { createHash } = require('node:crypto')
const {
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  statSync,
  accessSync,
  constants,
} = require('node:fs')
const { tmpdir } = require('node:os')
const { basename, join, resolve } = require('node:path')
const { restoreDelta } = require('../apps/shell/src/main/release-delta.mjs')
const { validReleaseSignature } = require('../apps/shell/src/main/release-signature.mjs')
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
const feed = readFileSync(join(dir, 'latest-mac.yml'), 'utf8')
const from = /^ {2}from: '(\d+\.\d+\.\d+)'$/m.exec(feed)?.[1]
const assets = [name, 'SHA256SUMS', 'latest-mac.yml']
let checksums = sha256 + '  ' + name + '\n'
let delta = ''
const deltaName = name.replace(/\.zip$/, '.from-' + from + '.delta')
if (from) {
  assert.notEqual(from, version)
  assert.equal(basename(process.argv[4]), `GenOffice-${from}-arm64.zip`)
  const data = readFileSync(join(dir, deltaName))
  assert(data.length > 0 && data.length < bytes.length * 0.8)
  assets.push(deltaName)
  checksums += createHash('sha256').update(data).digest('hex') + '  ' + deltaName + '\n'
  delta = `genofficeDelta:
  from: '${from}'
  size: ${data.length}
  sha512: ${createHash('sha512').update(data).digest('base64')}
`
}
assert.deepEqual(readdirSync(dir).sort(), assets.sort())
assert.equal(readFileSync(join(dir, 'SHA256SUMS'), 'utf8'), checksums)
const date = /^releaseDate: '([^']+)'$/m.exec(feed)?.[1]
const signature = /^genofficeSignature: '([^']+)'$/m.exec(feed)?.[1]
assert(validReleaseSignature(version, bytes.length, sha512, signature), 'Invalid update signature')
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
genofficeSignature: '${signature}'
${delta}`,
)
async function verify() {
  const temp = mkdtempSync(join(tmpdir(), 'verify-mac-'))
  try {
    if (from) {
      const output = join(temp, 'reconstructed.zip')
      await restoreDelta(process.argv[4], join(dir, deltaName), output, bytes.length)
      assert(readFileSync(output).equals(bytes), 'Incremental reconstruction differs from release')
      console.log('Verified delta', from, version, statSync(join(dir, deltaName)).size)
    }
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
    const helper = join(app, 'Contents/Helpers/GenOfficeUpdater')
    accessSync(helper, constants.X_OK)
    assert.equal(run('lipo', '-archs', helper), 'arm64')
    run('codesign', '--verify', '--strict', helper)
    assert.deepEqual(
      JSON.parse(readFileSync(join(res, 'release-key.json'), 'utf8')),
      require('../apps/shell/src/main/release-key.json'),
    )
    const update = readFileSync(join(res, 'app-update.yml'), 'utf8')
    assert(
      update.includes('url: https://github.com/othercat/genoffice/releases/latest/download/\n'),
    )
    for (const item of ['native/xlsx-sidecar', 'cli/genoffice', 'ocr/vision-ocr'])
      accessSync(join(res, item), constants.X_OK)
    console.log('Verified', name, revision, sha256)
  } finally {
    rmSync(temp, { recursive: true, force: true })
  }
}
verify().catch((error) => {
  console.error(error)
  process.exitCode = 1
})
