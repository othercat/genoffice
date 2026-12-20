import { describe, expect, it } from 'vitest'
import { resolveNamingProvider } from '../src/main/ai-naming-provider'

describe('resolveNamingProvider', () => {
  it('does not name documents through a legacy cloud account', () => {
    expect(
      resolveNamingProvider({ provider: 'genspark', providers: { genspark: { apiKey: 'old' } } }),
    ).toBeNull()
  })

  it('declines when the settings file could not be read at all', () => {
    expect(resolveNamingProvider(null)).toBeNull()
  })

  it('honors a configured provider', () => {
    const resolved = resolveNamingProvider({
      provider: 'anthropic',
      providers: { anthropic: { apiKey: 'sk-ant', model: 'claude-sonnet-4-6' } },
    })
    expect(resolved?.provider).toBe('anthropic')
    expect(resolved?.config.apiKey).toBe('sk-ant')
    expect(resolved?.config.model).toBe('claude-sonnet-4-6')
  })

  it('declines incomplete and unknown providers', () => {
    expect(
      resolveNamingProvider({
        provider: 'anthropic',
        providers: { anthropic: { apiKey: 'k', model: '' } },
      }),
    ).toBeNull()
    expect(resolveNamingProvider({ provider: 'unknown', providers: {} })).toBeNull()
  })

  it('does not need a key for codex', () => {
    const resolved = resolveNamingProvider({ provider: 'codex', providers: {} })
    expect(resolved?.provider).toBe('codex')
  })

  it("resolves a custom endpoint's key from the environment", () => {
    process.env.GENOFFICE_NAMING_TEST_KEY = 'from-env'
    try {
      const resolved = resolveNamingProvider({
        provider: 'custom',
        providers: {
          custom: {
            apiKey: '',
            model: 'local-model',
            baseUrl: 'http://127.0.0.1:11434/v1',
            profile: { apiKeyEnv: 'GENOFFICE_NAMING_TEST_KEY' },
          },
        },
      })
      expect(resolved?.provider).toBe('custom')
      expect(resolved?.config.apiKey).toBe('from-env')
    } finally {
      delete process.env.GENOFFICE_NAMING_TEST_KEY
    }
  })
})
