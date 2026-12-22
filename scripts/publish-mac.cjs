// Upload only the files checked locally. The Actions job independently
// verifies these assets and publishes the draft after its tests pass.
const { execFileSync } = require('node:child_process')
const { readFileSync } = require('node:fs')
const { join, resolve } = require('node:path')
const assert = require('node:assert/strict')
const { version } = require('../apps/shell/package.json')
const repo = 'othercat/genoffice'
const tag = 'v' + version
const dir = resolve(process.argv[2])
const run = (bin, ...args) => execFileSync(bin, args, { encoding: 'utf8' }).trim()
const gh = (...args) => run('gh', ...args, '--repo', repo)
assert.match(tag, /^v\d+\.\d+\.\d+$/)
assert.equal(run('git', 'status', '--porcelain'), '')
const revision = run('git', 'rev-parse', 'HEAD')
assert.equal(
  run('gh', 'repo', 'view', repo, '--json', 'description', '--jq', '.description').length > 0,
  true,
)
assert.equal(
  run('gh', 'api', 'repos/' + repo + '/git/ref/heads/main', '--jq', '.object.sha'),
  revision,
)
assert.equal(
  run('gh', 'api', 'repos/' + repo + '/git/ref/tags/' + tag, '--jq', '.object.sha'),
  revision,
)
run(
  process.execPath,
  join(__dirname, 'verify-release-mac.cjs'),
  dir,
  revision,
  ...process.argv.slice(4, 5),
)
const sums = readFileSync(join(dir, 'SHA256SUMS'), 'utf8').trim().split('\n')
const sha256 = sums[0].slice(0, 64)
gh(
  'release',
  'create',
  tag,
  '--verify-tag',
  '--draft',
  '--title',
  'GenOffice ' + tag + ' for macOS and Windows',
  '--notes-file',
  resolve(process.argv[3]),
  ...[...sums.map((line) => line.slice(66)), 'latest-mac.yml', 'SHA256SUMS'].map((name) =>
    join(dir, name),
  ),
)
console.log('Draft created. Requesting verification for', tag, sha256)
console.log(gh('workflow', 'run', 'release-mac.yml', '--ref', 'main', '-f', 'sha256=' + sha256))
