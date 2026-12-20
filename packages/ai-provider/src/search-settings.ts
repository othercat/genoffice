import type {
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSearchSettings,
  AiSettings,
} from './types'

export const AI_SEARCH_PROVIDERS: AiSearchProviderMeta[] = [
  { id: 'disabled', label: 'Off', keyPlaceholder: '', imageSearch: false },
  { id: 'serper', label: 'Serper', keyPlaceholder: 'Serper API key', imageSearch: true },
  { id: 'serply', label: 'Serply', keyPlaceholder: 'Serply API key', imageSearch: true },
  { id: 'searchapi', label: 'SearchApi', keyPlaceholder: 'SearchApi API key', imageSearch: true },
  { id: 'tavily', label: 'Tavily', keyPlaceholder: 'tvly-...', imageSearch: false },
  { id: 'parallel', label: 'Parallel', keyPlaceholder: 'Parallel API key', imageSearch: false },
  // exa/firecrawl: AI-search APIs without an image endpoint (like Tavily/Parallel)
  { id: 'exa', label: 'Exa', keyPlaceholder: 'Exa API key', imageSearch: false },
  { id: 'firecrawl', label: 'Firecrawl', keyPlaceholder: 'fc-...', imageSearch: false },
  // keenable: keyless like Parallel; a key only raises the rate limits
  { id: 'keenable', label: 'Keenable', keyPlaceholder: 'Keenable API key', imageSearch: false },
]

export function defaultAiSearchSettings(): AiSearchSettings {
  return {
    provider: 'disabled',
    providers: {
      serper: { apiKey: '' },
      serply: { apiKey: '' },
      searchapi: { apiKey: '' },
      tavily: { apiKey: '' },
      parallel: { apiKey: '' },
      exa: { apiKey: '' },
      firecrawl: { apiKey: '' },
      keenable: { apiKey: '' },
    },
  }
}

export function resolveAiSearchSettings(
  stored: Partial<AiSearchSettings> | undefined,
): AiSearchSettings {
  const defaults = defaultAiSearchSettings()
  if (!stored) return defaults
  const providers = { ...defaults.providers }
  for (const id of [
    'serper',
    'serply',
    'searchapi',
    'tavily',
    'parallel',
    'exa',
    'firecrawl',
    'keenable',
  ] as const) {
    const key = stored.providers?.[id]?.apiKey
    if (typeof key === 'string') providers[id] = { apiKey: key.trim() }
  }
  const provider =
    AI_SEARCH_PROVIDERS.find((m) => m.id === stored.provider)?.id ?? defaults.provider
  return { provider, providers }
}

/** Only user-selected backends may run. Parallel and Keenable also support anonymous access. */
export function activeSearchProvider(
  settings: Pick<AiSettings, 'search'>,
): Exclude<AiSearchProviderId, 'genspark' | 'disabled'> | null {
  const id = settings.search?.provider
  if (!id || id === 'disabled' || id === 'genspark') return null
  if (!AI_SEARCH_PROVIDERS.some((m) => m.id === id)) return null
  if (id === 'parallel' || id === 'keenable') return id
  return settings.search?.providers?.[id]?.apiKey?.trim() ? id : null
}
