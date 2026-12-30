// Runs in the publish job without npm dependencies, after the installer digest check.
const assert = require('node:assert/strict')
const { createHash } = require('node:crypto')
const { readFileSync, writeFileSync } = require('node:fs')
const { join } = require('node:path')
const { gunzipSync } = require('node:zlib')

function windowsFeed(version, installer, blockmap) {
  assert.match(version, /^\d+\.\d+\.\d+$/)
  const map = JSON.parse(gunzipSync(blockmap))
  assert.equal(map.version, '2')
  assert.equal(map.files.length, 1)
  const [file] = map.files
  assert.equal(file.offset, 0)
  assert.equal(file.sizes.length, file.checksums.length)
  assert.equal(
    file.sizes.reduce((sum, size) => sum + size, 0),
    installer.length,
  )
  const name = `GenOffice-${version}-win-x64.exe`
  // The provider substitutes the old version in both the tag and the file name.
  const url = `https://github.com/othercat/genoffice/releases/download/v${version}/${name}`
  const sha512 = createHash('sha512').update(installer).digest('base64')
  return `version: ${version}
files:
  - url: ${url}
    sha512: ${sha512}
    size: ${installer.length}
path: ${name}
sha512: ${sha512}
`
}

module.exports = { windowsFeed }
if (require.main === module) {
  const [, , dir, version] = process.argv
  const exe = join(dir, `GenOffice-${version}-win-x64.exe`)
  const feed = windowsFeed(version, readFileSync(exe), readFileSync(exe + '.blockmap'))
  writeFileSync(join(dir, 'latest.yml'), feed)
}
