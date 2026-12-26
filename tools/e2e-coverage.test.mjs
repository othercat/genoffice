import assert from 'node:assert/strict'
import test from 'node:test'
import { checkCoverage, coverageReport } from './e2e-coverage.mjs'

function example(id, status, tags = ['@mac-docs'], skipReason) {
  return {
    id,
    titlePath: () => ['', 'docs.spec.ts', id],
    tags,
    annotations: skipReason ? [{ type: 'skip', description: skipReason }] : [],
    results: status ? [{ status }] : [],
  }
}

const shard = (current, ...tests) => coverageReport('linux', { current, total: 2 }, tests)
const mac = (...tests) => coverageReport('darwin', null, tests)
const first = shard(1, example('a', 'skipped'), example('spell', 'skipped', [], 'no dictionary'))
const second = shard(2, example('b', 'skipped'))
const both = mac(example('b', 'passed'), example('a', 'passed'))

test('compares both shards by identity regardless of order and unrelated skips', () => {
  assert.equal(checkCoverage(both, [first, second]), 2)
})

test('the skip annotation catches a renamed test even when its tag was lost', () => {
  const renamed = shard(2, example('renamed', 'skipped', [], 'mac-docs: requires Mac shortcuts'))
  assert.throws(() => checkCoverage(both, [first, renamed]), /Missing from mac-docs.*renamed/)
})

test('a skipped, failed or unexecuted mac-docs test is not a pass', () => {
  for (const status of ['skipped', 'failed', undefined]) {
    const actual = mac(example('a', 'passed'), example('b', status))
    assert.throws(() => checkCoverage(actual, [first, second]), /expected passed.*docs.spec.ts › b/)
  }
})

test('rejects missing shards, duplicate results and empty selections', () => {
  assert.throws(() => checkCoverage(both, [first]), /Expected Linux shard/)
  assert.throws(() => checkCoverage(both, [first, shard(2, example('a', 'skipped'))]), /duplicate/)
  assert.throws(() => checkCoverage(mac(), [shard(1), shard(2)]), /No Linux cases/)
})

test('rejects a Mac test missing from the Linux skips and a Linux test that did not skip', () => {
  assert.throws(
    () => checkCoverage(both, [first, shard(2)]),
    /Missing from Linux.*docs.spec.ts › b/,
  )
  const ran = shard(2, example('b', 'passed'))
  assert.throws(() => checkCoverage(both, [first, ran]), /expected skipped/)
})
