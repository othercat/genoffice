import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

// Playwright's ID includes the relative file, project and full title path. It
// distinguishes generated cases declared at the same line on different hosts.
export function coverageReport(platform, shard, tests) {
  const cases = []
  for (const test of tests) {
    // The skip reason survives a rename that accidentally drops the selection
    // tag. Ignore unrelated runtime skips, e.g. a missing spelling dictionary.
    if (
      platform === 'linux' &&
      !test.tags.includes('@mac-docs') &&
      !test.annotations.some((a) => a.type === 'skip' && a.description?.startsWith('mac-docs:'))
    )
      continue
    cases.push({
      id: test.id,
      title: test.titlePath().filter(Boolean).join(' › '),
      status: test.results.at(-1)?.status ?? 'not run',
    })
  }
  return { platform, shard, cases }
}

// Keep logs, attachments and local paths out of the cross-job artifacts.
export default class CoverageReporter {
  onBegin(config, suite) {
    this.shard = config.shard
    this.tests = suite.allTests()
  }

  onEnd() {
    const report = coverageReport(process.platform, this.shard, this.tests)
    writeFileSync(process.env.GENOFFICE_E2E_COVERAGE, JSON.stringify(report))
  }
}

function indexCases(cases, job, requiredStatus) {
  const index = new Map()
  for (const { id, title, status } of cases) {
    if (!id || !title) throw new Error(`${job}: invalid test identity`)
    if (index.has(id)) throw new Error(`${job}: duplicate test: ${title}`)
    if (status !== requiredStatus)
      throw new Error(`${job}: expected ${requiredStatus}, got ${status}: ${title}`)
    index.set(id, title)
  }
  return index
}

export function checkCoverage(mac, shards) {
  if (mac.platform !== 'darwin' || mac.shard) throw new Error('Expected unsharded mac-docs results')
  const linux = shards.flatMap(({ platform, shard, cases }, i) => {
    if (platform !== 'linux' || shard?.current !== i + 1 || shard.total !== shards.length)
      throw new Error(`Expected Linux shard ${i + 1}/${shards.length}`)
    return cases
  })
  const expected = indexCases(linux, 'Linux', 'skipped')
  const passed = indexCases(mac.cases, 'mac-docs', 'passed')
  if (!expected.size) throw new Error('No Linux cases marked for mac-docs')

  const errors = []
  for (const [id, title] of expected)
    if (!passed.has(id)) errors.push(`Missing from mac-docs (check @mac-docs tag): ${title}`)
  for (const [id, title] of passed)
    if (!expected.has(id)) errors.push(`Missing from Linux platform skips: ${title}`)
  if (errors.length) throw new Error(errors.join('\n'))
  return passed.size
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const [mac, ...shards] = process.argv
    .slice(2)
    .map((path) => JSON.parse(readFileSync(path, 'utf8')))
  console.log(`Verified ${checkCoverage(mac, shards)} Linux skips against mac-docs passes.`)
}
