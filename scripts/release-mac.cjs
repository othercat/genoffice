// Run after "npm run notices && npm run build:all" on an Apple silicon Mac.
// The release signing key stays outside the checkout and the packaged app.
const { execFileSync: run } = require('node:child_process')
const { createHash, sign } = require('node:crypto')
const { homedir } = require('node:os')
const {
  existsSync,
  lstatSync,
  realpathSync,
  copyFileSync,
  mkdirSync,
  readFileSync,
  writeFileSync,
  statSync,
  unlinkSync,
} = require('node:fs')
const { basename, join, resolve } = require('node:path')
const { build, Platform, Arch } = require('electron-builder')
const { signAsync } = require('@electron/osx-sign')
const buildPreview = require('../apps/shell/quicklook/build.cjs')
const { makeDelta } = require('../apps/shell/src/main/release-delta.mjs')
const {
  releaseMessage,
  validReleaseSignature,
} = require('../apps/shell/src/main/release-signature.mjs')
const { version } = require('../apps/shell/package.json')

async function main() {
  if (process.arch !== 'arm64' || process.platform !== 'darwin') throw Error('Requires macOS arm64')
  const revision = run('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim()
  const projectDir = resolve(__dirname, '../apps/shell')
  const dest = resolve(process.argv[2] || join(projectDir, 'release', version))
  const output = join(dest, 'pack')
  const assets = join(dest, 'assets')
  if (existsSync(output) || existsSync(assets)) throw Error('Use a fresh release directory')
  for (const name of Object.keys(process.env))
    if (/^(GENOFFICE_|CSC_|APPLE_)/.test(name)) delete process.env[name]
  process.env.CSC_IDENTITY_AUTO_DISCOVERY = 'false'
  const config = require('../apps/shell/electron-builder.cjs')
  config.directories.output = output
  config.extends = null
  config.afterAllArtifactBuild = join(projectDir, 'build/notarize-dmg.js')
  config.mac.identity = null
  config.mac.notarize = false
  config.mac.extendInfo.GenOfficeBuildRevision = revision
  config.fileAssociations = config.fileAssociations.map((a) => ({ ...a, rank: 'Alternate' }))
  for (const name of ['canvas', 'canvas-darwin-arm64'])
    config.extraResources.push({
      from: '../../node_modules/@napi-rs/' + name,
      to: 'node_modules/@napi-rs/' + name,
    })
  if (process.env.ELECTRON_RELEASE_ARCHIVE)
    config.electronDist = process.env.ELECTRON_RELEASE_ARCHIVE
  await build({
    projectDir,
    targets: Platform.MAC.createTarget('dir', Arch.arm64),
    config,
    publish: 'never',
  })
  const app = join(output, 'mac-arm64/GenOffice.app')
  const url = 'https://github.com/othercat/genoffice/releases/latest/download/'
  writeFileSync(
    join(app, 'Contents/Resources/app-update.yml'),
    `provider: generic\nurl: ${url}\nupdaterCacheDirName: genoffice-othercat\n`,
  )
  buildPreview(app, version, 'arm64')
  const helper = join(app, 'Contents/Helpers/GenOfficeUpdater')
  mkdirSync(join(app, 'Contents/Helpers'), { recursive: true })
  copyFileSync(
    join(projectDir, 'src/main/release-key.json'),
    join(app, 'Contents/Resources/release-key.json'),
  )
  run(
    'xcrun',
    [
      'swiftc',
      '-O',
      '-target',
      'arm64-apple-macos13.0',
      join(projectDir, 'updater/Install.swift'),
      '-o',
      helper,
    ],
    { stdio: 'inherit' },
  )
  run('codesign', ['--force', '--sign', '-', helper])
  const extension = join(app, 'Contents/PlugIns/GenOfficePreview.appex')
  const entitlements = join(projectDir, 'quicklook/entitlements.plist')
  run('codesign', ['--force', '--sign', '-', '--entitlements', entitlements, extension])
  await signAsync({
    app,
    identity: '-',
    identityValidation: false,
    preAutoEntitlements: false,
    platform: 'darwin',
    preEmbedProvisioningProfile: false,
    strictVerify: true,
    gatekeeperAssess: false,
    optionsForFile: (file) => ({
      entitlements: file.startsWith(extension)
        ? entitlements
        : join(projectDir, 'build/entitlements.mac.plist'),
      hardenedRuntime: false,
      timestamp: 'none',
    }),
  })
  run('codesign', ['--verify', '--deep', '--strict', app])
  const signed = run('codesign', ['-d', '--entitlements', ':-', extension], { encoding: 'utf8' })
  if (!signed.includes('com.apple.security.app-sandbox')) throw Error('Missing Quick Look sandbox')
  mkdirSync(assets)
  const name = `GenOffice-${version}-arm64.zip`
  const zip = join(assets, name)
  run('ditto', ['-c', '-k', '--norsrc', '--keepParent', app, zip])
  const bytes = readFileSync(zip)
  const sha256 = createHash('sha256').update(bytes).digest('hex')
  const sha512 = createHash('sha512').update(bytes).digest('base64')
  const size = statSync(zip).size
  const keyFile = join(homedir(), '.config/genoffice/release/mac-arm64-ed25519.pem')
  const keyStat = lstatSync(keyFile)
  if (
    !keyStat.isFile() ||
    realpathSync(keyFile) !== keyFile ||
    keyStat.uid !== process.getuid() ||
    keyStat.mode & 0o077
  )
    throw Error('Expected a private release key owned by the current user')
  const signature = sign(
    null,
    releaseMessage(version, size, sha512),
    readFileSync(keyFile),
  ).toString('base64')
  if (!validReleaseSignature(version, size, sha512, signature)) throw Error('Wrong release key')
  let checksums = sha256 + '  ' + name + '\n'
  let delta = ''
  if (process.argv[3]) {
    const base = resolve(process.argv[3])
    const from = /^GenOffice-(\d+\.\d+\.\d+)-arm64\.zip$/.exec(basename(base))?.[1]
    if (!from || from === version) throw Error('Expected the previous stable arm64 release ZIP')
    const deltaName = name.replace(/\.zip$/, '.from-' + from + '.delta')
    const patch = join(assets, deltaName)
    await makeDelta(base, zip, patch)
    const length = statSync(patch).size
    if (length < size * 0.8) {
      const data = readFileSync(patch)
      checksums += createHash('sha256').update(data).digest('hex') + '  ' + deltaName + '\n'
      delta = `genofficeDelta:
  from: '${from}'
  size: ${length}
  sha512: ${createHash('sha512').update(data).digest('base64')}
`
    } else unlinkSync(patch)
  }
  writeFileSync(join(assets, 'SHA256SUMS'), checksums)
  writeFileSync(
    join(assets, 'latest-mac.yml'),
    `version: ${version}
files:
  - url: ${name}
    sha512: ${sha512}
    size: ${size}
path: ${name}
sha512: ${sha512}
releaseDate: '${new Date().toISOString()}'
genofficeSignature: '${signature}'
${delta}`,
  )
  console.log('Verified', revision, name, sha256)
}
main().catch((error) => {
  console.error(error)
  process.exitCode = 1
})
