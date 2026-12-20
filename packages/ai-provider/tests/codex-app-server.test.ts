import { describe, expect, it, vi } from 'vitest'
import { mkdtemp, mkdir, readFile, rm, utimes, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import type { AgentToolDef } from '@genoffice/agent-core'
import { MAX_STREAM_TOOL_CALLS, MAX_TOOL_JSON_CHARS } from '../src/protocols/shared'
import {
  activePermissionProfileId,
  buildCodexAppServerPrompt,
  codexAppServerLaunchArgs,
  codexAppServerOutputSchema,
  codexThreadStartParams,
  listCodexModels,
  parseCodexAppServerTurn,
  resolveCodexCliPath,
  waitForTurn,
  type CodexTurnTransport,
  type RpcMessage,
} from '../src/codex-app-server'

function fakeTransport(script: RpcMessage[]): CodexTurnTransport {
  let listener: ((message: RpcMessage) => void) | undefined
  return {
    request: async (method) => {
      if (method === 'turn/start') {
        queueMicrotask(() => script.forEach((message) => listener?.(message)))
        return { turn: { id: 't1' } }
      }
      return {}
    },
    onNotification: (next) => {
      listener = next
      return () => {
        listener = undefined
      }
    },
  }
}

const noopCallbacks = {
  signal: new AbortController().signal,
  onDelta: () => undefined,
  onToolCall: () => undefined,
}

const tools: AgentToolDef[] = [
  {
    name: 'replace_text',
    description: 'Replace document text',
    inputSchema: {
      type: 'object',
      properties: { before: { type: 'string' }, after: { type: 'string' } },
      required: ['before', 'after'],
    },
  },
]

describe('Codex app-server bridge', () => {
  it.skipIf(process.platform === 'win32')(
    'resolves a macOS GUI launch without a login shell',
    async () => {
      const home = await mkdtemp(join(tmpdir(), 'genoffice mac '))
      const personal = join(home, 'my-opt-bin', 'bin')
      const cli = join(
        home,
        'Applications',
        'ChatGPT.app',
        'Contents',
        'Resources',
        'codex-cli',
        'bin',
      )
      const custom = join(home, 'private bin')
      const options = { platform: 'darwin' as const, env: { HOME: home, PATH: '/usr/bin:/bin' } }
      try {
        for (const directory of [personal, cli, custom]) {
          await mkdir(directory, { recursive: true })
          await writeFile(join(directory, 'codex'), '#!/bin/sh\n', { mode: 0o700 })
        }
        await expect(resolveCodexCliPath('codex', options)).resolves.toBe(join(personal, 'codex'))
        options.env.PATH = `${custom}:/opt/homebrew/bin:/usr/bin`
        await expect(resolveCodexCliPath('', options)).resolves.toBe(join(custom, 'codex'))
        await expect(resolveCodexCliPath(cli, options)).resolves.toBe(join(cli, 'codex'))
        await rm(join(personal, 'codex'))
        await writeFile(join(personal, 'codex'), 'not executable', { mode: 0o600 })
        options.env.PATH = '/usr/bin:/bin'
        await expect(resolveCodexCliPath('', options)).resolves.toBe(join(cli, 'codex'))
        const native = join(cli, '..', 'CodexCLI.app', 'Contents', 'MacOS')
        await mkdir(native, { recursive: true })
        await writeFile(join(native, 'codex'), '#!/bin/sh\n', { mode: 0o700 })
        await expect(resolveCodexCliPath('', options)).resolves.toBe(join(native, 'codex'))
        await expect(resolveCodexCliPath(join(cli, 'codex'), options)).resolves.toBe(
          join(cli, 'codex'),
        )
      } finally {
        await rm(home, { recursive: true, force: true })
      }
    },
  )

  it.skipIf(process.platform !== 'darwin')(
    'filters the macOS child PATH before the handshake',
    async () => {
      const home = await mkdtemp(join(tmpdir(), 'genoffice-path-'))
      try {
        const fixture = join(home, 'fake-cli')
        await writeFile(fixture, '#!/bin/sh\nprintf "%s" "$PATH" > "$HOME/seen"\nexit 1\n', {
          mode: 0o700,
        })
        vi.stubEnv('HOME', home)
        vi.stubEnv(
          'PATH',
          '/private/tools:/opt/homebrew/bin:/opt/homebrew/opt/llvm/bin:/usr/bin:/bin',
        )
        // This local stub exits before initialization, without handling any RPCs.
        await expect(listCodexModels(fixture)).rejects.toThrow()
        expect((await readFile(join(home, 'seen'), 'utf8')).split(':')).toEqual([
          home,
          '/private/tools',
          join(home, 'my-opt-bin', 'bin'),
          '/usr/bin',
          '/bin',
        ])
      } finally {
        vi.unstubAllEnvs()
        await rm(home, { recursive: true, force: true })
      }
    },
  )

  it('automatically selects the newest complete desktop-managed Codex install', async () => {
    const root = await mkdtemp(join(tmpdir(), 'genoffice-codex-discovery-'))
    try {
      const older = join(root, 'old-release')
      const newer = join(root, 'new-release')
      await mkdir(older)
      await mkdir(newer)
      for (const directory of [older, newer]) {
        await writeFile(join(directory, 'codex.exe'), '')
        await writeFile(join(directory, 'codex-code-mode-host.exe'), '')
      }
      await utimes(join(older, 'codex.exe'), new Date(1_000), new Date(1_000))
      await utimes(join(newer, 'codex.exe'), new Date(2_000), new Date(2_000))
      await utimes(older, new Date(1_000), new Date(1_000))
      await utimes(newer, new Date(2_000), new Date(2_000))

      await expect(
        resolveCodexCliPath('', { platform: 'win32', managedInstallRoot: root, env: {} }),
      ).resolves.toBe(join(newer, 'codex.exe'))
    } finally {
      await rm(root, { recursive: true, force: true })
    }
  })

  it('migrates a stale saved hash path to the current managed install', async () => {
    const root = await mkdtemp(join(tmpdir(), 'genoffice-codex-migration-'))
    try {
      const current = join(root, 'current-release')
      await mkdir(current)
      await writeFile(join(current, 'codex.exe'), '')
      await writeFile(join(current, 'codex-code-mode-host.exe'), '')

      await expect(
        resolveCodexCliPath(join(root, 'removed-release', 'codex.exe'), {
          platform: 'win32',
          managedInstallRoot: root,
          env: {},
        }),
      ).resolves.toBe(join(current, 'codex.exe'))
    } finally {
      await rm(root, { recursive: true, force: true })
    }
  })

  it('starts the official stdio app-server instead of assuming an HTTP endpoint', () => {
    expect(codexAppServerLaunchArgs()).toEqual(['app-server', '--listen', 'stdio://'])
  })

  it('confines Codex tool reads to the temp dir through a permission profile', () => {
    const config = { apiKey: '', model: 'gpt-5.6-terra' }
    const params = codexThreadStartParams(config, '/tmp/genoffice-codex-x', 'profile')
    expect(params).not.toHaveProperty('sandbox')
    expect(params.approvalPolicy).toBe('never')
    expect(params.config).toEqual({
      default_permissions: 'genoffice',
      permissions: {
        genoffice: {
          filesystem: { ':minimal': 'read', '/tmp/genoffice-codex-x': 'read' },
        },
      },
    })
    expect(codexThreadStartParams(config, '/tmp/genoffice-codex-x', 'read-only')).toMatchObject({
      sandbox: 'read-only',
    })
    expect(activePermissionProfileId({ activePermissionProfile: { id: 'genoffice' } })).toBe(
      'genoffice',
    )
    expect(activePermissionProfileId({ activePermissionProfile: null })).toBeUndefined()
  })

  it('builds a strict one-turn output schema with only known tool names', () => {
    const schema = codexAppServerOutputSchema(tools) as {
      properties: { toolCalls: { items: { properties: { name: { enum: string[] } } } } }
    }
    expect(schema.properties.toolCalls.items.properties.name.enum).toEqual(['replace_text'])
    expect(codexAppServerOutputSchema([])).toMatchObject({
      properties: { toolCalls: { maxItems: 0 } },
    })
  })

  it('serializes new conversation events, tool results and schemas', () => {
    const prompt = buildCodexAppServerPrompt(
      'Edit only when requested.',
      [
        { role: 'user', text: 'Change A to B.' },
        {
          role: 'assistant',
          text: '',
          toolCalls: [{ id: 'call-1', name: 'replace_text', input: { before: 'A', after: 'B' } }],
        },
        { role: 'tool', results: [{ id: 'call-1', name: 'replace_text', output: 'done' }] },
      ],
      tools,
      8192,
    )
    expect(prompt).toContain('Edit only when requested.')
    expect(prompt).toContain('replace_text')
    expect(prompt).toContain('"output":"done"')
    expect(prompt).toContain('8192 output tokens')
  })

  it('parses text and JSON-encoded GenOffice tool arguments', () => {
    expect(
      parseCodexAppServerTurn(
        JSON.stringify({
          text: 'I will make that change.',
          toolCalls: [
            {
              id: 'call-1',
              name: 'replace_text',
              inputJson: JSON.stringify({ before: 'A', after: 'B' }),
            },
          ],
        }),
        tools,
      ),
    ).toEqual({
      text: 'I will make that change.',
      toolCalls: [{ id: 'call-1', name: 'replace_text', input: { before: 'A', after: 'B' } }],
    })
  })

  it('rejects unknown tools and empty final turns', () => {
    expect(() =>
      parseCodexAppServerTurn(
        JSON.stringify({ text: '', toolCalls: [{ id: 'x', name: 'shell', inputJson: '{}' }] }),
        tools,
      ),
    ).toThrow('unknown tool')
    expect(() =>
      parseCodexAppServerTurn(JSON.stringify({ text: '', toolCalls: [] }), tools),
    ).toThrow('no content')
  })

  it('rejects a turn over the per-turn tool call and argument budgets', () => {
    const call = (i: number) => ({ id: `c${i}`, name: 'replace_text', inputJson: '{"a":1}' })
    expect(() =>
      parseCodexAppServerTurn(
        JSON.stringify({
          text: 'working on it',
          toolCalls: Array.from({ length: MAX_STREAM_TOOL_CALLS + 1 }, (_, i) => call(i)),
        }),
        tools,
      ),
    ).toThrow(/Too many streamed tool calls/)
    expect(() =>
      parseCodexAppServerTurn(
        JSON.stringify({
          text: 'working on it',
          toolCalls: [
            {
              id: 'c1',
              name: 'replace_text',
              inputJson: `"${'a'.repeat(MAX_TOOL_JSON_CHARS + 1)}"`,
            },
          ],
        }),
        tools,
      ),
    ).toThrow(/Tool call arguments exceeded the codex-app-server buffer limit/)
  })

  it('keeps waiting through transient stream errors Codex retries itself', async () => {
    const transport = fakeTransport([
      {
        method: 'error',
        params: {
          threadId: 'th',
          turnId: 't1',
          willRetry: true,
          error: { message: 'Reconnecting... 2/5' },
        },
      },
      {
        method: 'item/completed',
        params: { threadId: 'th', turnId: 't1', item: { type: 'agentMessage', text: 'done' } },
      },
      {
        method: 'turn/completed',
        params: { threadId: 'th', turnId: 't1', turn: { id: 't1', status: 'completed' } },
      },
    ])
    await expect(
      waitForTurn(
        transport,
        'th',
        () => transport.request('turn/start', {}),
        noopCallbacks.signal,
        noopCallbacks,
      ),
    ).resolves.toBe('done')
  })

  it('interrupts the server turn when the abort lands before the turn id is known (genoffice#1110)', async () => {
    const calls: { method: string; params: unknown }[] = []
    let releaseStart: (() => void) | undefined
    const transport: CodexTurnTransport = {
      request: async (method, params) => {
        calls.push({ method, params })
        if (method === 'turn/start') {
          await new Promise<void>((r) => (releaseStart = r))
          return { turn: { id: 't1' } }
        }
        return {}
      },
      onNotification: () => () => undefined,
    }
    const controller = new AbortController()
    const pending = waitForTurn(
      transport,
      'th',
      () => transport.request('turn/start', {}),
      controller.signal,
      { ...noopCallbacks, signal: controller.signal },
    )
    await Promise.resolve()
    controller.abort()
    await expect(pending).rejects.toThrow()
    expect(calls.map((c) => c.method)).toEqual(['turn/start'])
    releaseStart?.()
    await new Promise((r) => setTimeout(r, 0))
    expect(calls.map((c) => c.method)).toEqual(['turn/start', 'turn/interrupt'])
    expect(calls[1]!.params).toEqual({ threadId: 'th', turnId: 't1' })
  })

  it('fails the turn on a non-retried error notification', async () => {
    const transport = fakeTransport([
      {
        method: 'error',
        params: { threadId: 'th', turnId: 't1', willRetry: false, error: { message: 'boom' } },
      },
    ])
    await expect(
      waitForTurn(
        transport,
        'th',
        () => transport.request('turn/start', {}),
        noopCallbacks.signal,
        noopCallbacks,
      ),
    ).rejects.toThrow('boom')
  })
})
