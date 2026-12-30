/* global window */
import assert from 'node:assert/strict'
import { once } from 'node:events'
import { spawn } from 'node:child_process'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { createInterface } from 'node:readline'
import { _electron as electron, expect } from '@playwright/test'
import { checkProtectedWorkbook } from './smoke-protected-workbook.mjs'

const executable = resolve(process.argv[2])
const version = process.argv[3]
const config = await readFile(join(dirname(executable), 'resources', 'app-update.yml'), 'utf8')
assert.match(config, /^provider: generic\s*$/m)
assert.match(
  config,
  /^url: https:\/\/github\.com\/othercat\/genoffice\/releases\/latest\/download\/?\s*$/m,
)
assert.match(config, /^useMultipleRangeRequest: false\s*$/m)
const scratch = await mkdtemp(join(tmpdir(), 'genoffice-release-'))
const env = {
  ...process.env,
  GENOFFICE_APP_BIN: executable,
  GENOFFICE_HOME: scratch,
  GENOFFICE_USER_DATA: scratch,
  GENOFFICE_LANG: 'en',
  GENOFFICE_NO_SPARE_VIEW: '1',
}
delete env.ELECTRON_RUN_AS_NODE
await writeFile(
  join(scratch, 'app-settings.json'),
  '{"onboardingSeen":true,"restoreLastSession":false}',
)

const bundle = join(dirname(executable), 'resources', 'cli', 'genoffice.cjs')
const mcp = spawn(executable, [bundle, 'mcp'], {
  env: { ...env, ELECTRON_RUN_AS_NODE: '1' },
  stdio: ['pipe', 'pipe', 'inherit'],
  windowsHide: true,
})
const exited = once(mcp, 'exit')
const lines = createInterface({ input: mcp.stdout })[Symbol.asyncIterator]()
let id = 0

async function rpc(method, params, notification = false) {
  const packet = { jsonrpc: '2.0', method, params, ...(notification ? {} : { id: ++id }) }
  mcp.stdin.write(JSON.stringify(packet) + '\n')
  if (notification) return
  for (;;) {
    const { done, value } = await lines.next()
    assert(!done, `MCP exited during ${method}`)
    const reply = JSON.parse(value)
    if (reply.id !== id) continue
    assert(!reply.error, JSON.stringify(reply.error))
    return reply.result
  }
}

async function tool(name, args) {
  const result = await rpc('tools/call', { name, arguments: args })
  const output = result.content
    .filter((item) => item.type === 'text')
    .map((item) => item.text)
    .join('\n')
  assert(!result.isError, `${name} failed: ${output}`)
  return output
}

async function withEditor(file, kind, use) {
  const app = await electron.launch({
    executablePath: executable,
    args: [file],
    env,
    timeout: 45_000,
  })
  try {
    await expect
      .poll(() => app.windows().some((page) => page.url().includes(`://${kind}/`)), {
        timeout: 30_000,
      })
      .toBe(true)
    const page = app.windows().find((window) => window.url().includes(`://${kind}/`))
    page.setDefaultTimeout(20_000)
    await use(app, page)
  } finally {
    const force = setTimeout(() => app.process().kill(), 10_000)
    try {
      await app.close()
    } finally {
      clearTimeout(force)
    }
  }
}

const original = 'GenOffice original'
const edited = 'Windows saved edit'
const sheetName = 'Release smoke'
const doc = join(scratch, 'release.docx')
const sheet = join(scratch, 'release.xlsx')
const slides = join(scratch, 'release.pptx')
const failures = []

async function check(name, verify) {
  try {
    await verify()
    console.log(`${name}: passed`)
  } catch (error) {
    failures.push(new Error(`${name} failed`, { cause: error }))
    console.error(`${name}: ${error.message}`)
  }
}

const slideText = (page) =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    return (
      slide?.nodes
        .flatMap((node) => node.text?.lines ?? [])
        .flatMap((line) => line.runs.map((run) => run.text))
        .join('') ?? ''
    )
  })

try {
  const info = await rpc('initialize', {
    protocolVersion: '2024-11-05',
    capabilities: {},
    clientInfo: { name: 'windows-release-smoke', version: '1' },
  })
  assert.equal(info.serverInfo.version, version)
  await rpc('notifications/initialized', {}, true)
  const list = await rpc('tools/list', {})
  for (const name of ['create_docx', 'create_xlsx', 'create_pptx', 'create_pdf', 'pdf_read']) {
    assert(
      list.tools.some((item) => item.name === name),
      `Missing MCP tool ${name}`,
    )
  }
  console.log(`Installed MCP ${version} initialized and listed tools`)

  await check('DOCX edit, save, MCP readback and reopen', async () => {
    await tool('create_docx', { out: doc, markdown: original })
    await withEditor(doc, 'docs', async (_app, page) => {
      const paragraph = page.locator('.doc-page p').filter({ hasText: original }).first()
      await paragraph.click({ timeout: 30_000 })
      await page.keyboard.press('End')
      await page.keyboard.insertText(` ${edited}`)
      await page.keyboard.press('Control+s')
      await expect.poll(() => tool('docs_read', { file: doc })).toContain(edited)
    })
    await withEditor(doc, 'docs', async (_app, page) => {
      await expect(page.locator('.doc-page p').filter({ hasText: edited }).first()).toBeVisible()
    })
  })

  await check('DOCX phonetic guide sizes via installed MCP', async () => {
    const file = join(scratch, 'guide.docx')
    const base = '月光'
    await tool('create_docx', { out: file, markdown: base })
    await tool('docs_apply', {
      file,
      ops: [
        { op: 'setFont', target: { blockIndexes: [0] }, fontSize: 13 },
        {
          op: 'add_phonetic_guide',
          blockIndex: 0,
          base,
          reading: 'yuè guāng',
          sizePt: 6.5,
          offsetPt: 2,
        },
      ],
    })
    const saved = JSON.parse(await tool('docs_read', { file }))
    const guide = saved.detail.items[0].phoneticGuides[0]
    assert.equal(guide.baseSizePt, 13)
    assert.equal(guide.sizePt, 6.5)
    assert.equal(guide.offsetPt, 2)
  })

  await check('XLSX edit, save, MCP readback and reopen', async () => {
    await tool('create_xlsx', {
      out: sheet,
      data: { sheets: [{ name: sheetName, rows: [[original, 17]] }] },
    })
    await tool('sheet_apply', {
      file: sheet,
      sheet: sheetName,
      cells: [{ cell: 'A1', value: edited }],
    })
    const saved = JSON.parse(await tool('sheet_read', { file: sheet, range: 'A1:B1' }))
    assert.deepEqual(saved.detail.rows, [[edited, 17]])
    await withEditor(sheet, 'sheets', async (_app, page) => {
      await expect(page.getByRole('tab', { name: sheetName, selected: true })).toBeVisible({
        timeout: 30_000,
      })
      await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')
    })
  })

  await check('Encrypted XLSX metadata, range, sparse paging and checks via installed MCP', () =>
    checkProtectedWorkbook(scratch, tool),
  )

  await check('PPTX edit, save, MCP readback and reopen', async () => {
    await tool('create_pptx', {
      out: slides,
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: 914400, y: 914400, cx: 3657600, cy: 914400 },
          paragraphs: [{ runs: [{ text: original }] }],
        },
      ],
    })
    await tool('slides_apply', {
      file: slides,
      ops: [
        {
          op: 'addElement',
          target: { slide: 0 },
          kind: 'textbox',
          offset: { x: 914400, y: 2000000, cx: 3657600, cy: 914400 },
          paragraphs: [{ runs: [{ text: edited }] }],
        },
      ],
    })
    assert((await tool('slides_read', { file: slides, full: true })).includes(edited))
    await withEditor(slides, 'slides', async (_app, page) => {
      await expect.poll(() => slideText(page)).toContain(edited)
    })
  })

  await check('PDF export and MCP text readback', async () => {
    const pdf = join(scratch, 'release.pdf')
    await tool('create_pdf', { from: doc, out: pdf })
    const bytes = await readFile(pdf)
    assert.equal(bytes.subarray(0, 5).toString(), '%PDF-')
    assert(
      (await tool('pdf_read', { file: pdf })).includes(edited),
      'PDF text did not match saved DOCX',
    )
  })
  if (failures.length) throw new AggregateError(failures, 'Windows release acceptance failed')
} finally {
  mcp.stdin.end()
  const force = setTimeout(() => mcp.kill(), 5_000)
  try {
    await exited
  } finally {
    clearTimeout(force)
  }
}
