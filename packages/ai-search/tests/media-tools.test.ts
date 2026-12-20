import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { generateImageWithProvider, analyzeMediaWithProvider } from '@genoffice/ai-provider'
import { generateImageTool, analyzeMediaTool } from '../src/media-tools'

vi.mock('@genoffice/ai-provider', async (original) => ({
  ...(await original<typeof import('@genoffice/ai-provider')>()),
  generateImageWithProvider: vi.fn(async () => ({ bytes: Buffer.from('ok'), mime: 'image/png' })),
  analyzeMediaWithProvider: vi.fn(async () => 'ok'),
}))
vi.mock('@genoffice/electron-utils/generated-images', () => ({
  storeGeneratedImage: () => 'file:///generated.png',
}))

let dir: string
let settings: string
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'media-tools-'))
  settings = join(dir, 'settings.json')
  writeFileSync(
    settings,
    JSON.stringify({
      providers: {},
      media: {
        imageProvider: 'openai',
        analysisProvider: 'openai',
        providers: {
          openai: { apiKey: 'test', imageModel: 'gpt-image-1', analysisModel: 'gpt-4o' },
        },
      },
    }),
  )
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
  vi.clearAllMocks()
})

describe('media tools use only user settings', () => {
  it('does not fetch references or call a service for stale cloud settings', async () => {
    writeFileSync(
      settings,
      JSON.stringify({
        providers: {},
        gskToolsEnabled: true,
        media: { imageProvider: 'genspark' },
      }),
    )
    expect((await generateImageTool(settings, { prompt: 'icon' })).error).toMatch(/Configure/)
    expect(
      (await analyzeMediaTool(settings, { mediaUrls: ['missing'], requirements: 'describe' }))
        .error,
    ).toMatch(/Configure/)
    expect(generateImageWithProvider).not.toHaveBeenCalled()
    expect(analyzeMediaWithProvider).not.toHaveBeenCalled()
  })
  it.each([true, false])(
    'passes transparency %s only to the configured provider',
    async (transparentBackground) => {
      const r = await generateImageTool(settings, { prompt: 'icon', transparentBackground })
      expect(r.url).toBe('file:///generated.png')
      expect(generateImageWithProvider).toHaveBeenCalledExactlyOnceWith(
        'openai',
        expect.anything(),
        expect.objectContaining({ transparent: transparentBackground }),
      )
    },
  )
  it('reports a vendor error without trying another service', async () => {
    vi.mocked(generateImageWithProvider).mockRejectedValueOnce(new Error('quota exceeded'))
    expect(await generateImageTool(settings, { prompt: 'icon' })).toEqual({
      error: 'quota exceeded',
    })
    expect(generateImageWithProvider).toHaveBeenCalledTimes(1)
  })
  it('rejects over-budget references before generation or analysis', async () => {
    const refs = Array(13).fill('data:image/png;base64,YQ==')
    const r = await generateImageTool(settings, { prompt: 'icon', referenceImageUrls: refs })
    const a = await analyzeMediaTool(settings, { mediaUrls: refs, requirements: 'describe' })
    expect(r.error).toMatch(/13, limit 12/)
    expect(a.error).toMatch(/13, limit 12/)
    expect(generateImageWithProvider).not.toHaveBeenCalled()
    expect(analyzeMediaWithProvider).not.toHaveBeenCalled()
  })
  it('accepts twelve references within the budget', async () => {
    const r = await generateImageTool(settings, {
      prompt: 'icon',
      referenceImageUrls: Array(12).fill('data:image/png;base64,YQ=='),
    })
    expect(r.url).toBe('file:///generated.png')
    expect(generateImageWithProvider).toHaveBeenCalledTimes(1)
  })
})
