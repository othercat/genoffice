import {
  activeSearchProvider,
  type AiSearchProviderId,
  type AiSettings,
} from '@genoffice/ai-provider'
import { imageSearch, webSearch, type SearchOptions } from './index'
import { readAiSettingsFile } from './media-tools'

export function searchOptionsFromSettings(settings: AiSettings): SearchOptions {
  const provider = activeSearchProvider(settings)
  if (!provider) return { useGsk: false }
  const key = settings.search!.providers?.[provider]?.apiKey?.trim() ?? ''
  if (provider === 'parallel') return { useGsk: false, parallelKey: key, prefer: 'parallel' }
  if (provider === 'serply') return { useGsk: false, serplyKey: key, prefer: 'serply' }
  if (provider === 'searchapi') return { useGsk: false, searchapiKey: key, prefer: 'searchapi' }
  if (provider === 'exa') return { useGsk: false, exaKey: key, prefer: 'exa' }
  if (provider === 'firecrawl') return { useGsk: false, firecrawlKey: key, prefer: 'firecrawl' }
  if (provider === 'keenable') return { useGsk: false, keenableKey: key, prefer: 'keenable' }
  return provider === 'tavily'
    ? { useGsk: false, tavilyKey: key, prefer: 'tavily' }
    : { useGsk: false, serperKey: key }
}

export function webSearchTool(
  settingsPath: string,
  query: string,
  maxResults = 6,
): ReturnType<typeof webSearch> {
  const settings = readAiSettingsFile(settingsPath)
  if (!activeSearchProvider(settings))
    return Promise.resolve({
      results: [],
      method: 'error',
      error: 'Configure a search provider in Settings.',
    })
  return webSearch(query, maxResults, {
    ...searchOptionsFromSettings(settings),
    onlySelected: true,
  })
}

export function imageSearchTool(settingsPath: string, query: string, maxResults = 8) {
  const settings = readAiSettingsFile(settingsPath)
  if (!activeSearchProvider(settings))
    return Promise.resolve({
      images: [],
      method: 'error',
      error: 'Configure a search provider in Settings.',
    })
  return imageSearch(query, maxResults, {
    ...searchOptionsFromSettings(settings),
    onlySelected: true,
  })
}

/** settings-UI test: the selected backend (keyed or free) must answer one minimal query. */
export async function testSearchProvider(
  provider: AiSearchProviderId,
  apiKey: string,
): Promise<{ ok: boolean; error?: string }> {
  if (provider === 'genspark' || provider === 'disabled')
    return { ok: false, error: 'Select a search provider.' }
  apiKey = apiKey.trim()
  if (!apiKey && provider !== 'parallel' && provider !== 'keenable')
    return { ok: false, error: 'API key is empty' }
  const options: SearchOptions = {
    onlySelected: true,
    serperKey: provider === 'serper' ? apiKey : '',
    serplyKey: provider === 'serply' ? apiKey : '',
    searchapiKey: provider === 'searchapi' ? apiKey : '',
    tavilyKey: provider === 'tavily' ? apiKey : '',
    parallelKey: provider === 'parallel' ? apiKey : '',
    exaKey: provider === 'exa' ? apiKey : '',
    firecrawlKey: provider === 'firecrawl' ? apiKey : '',
    keenableKey: provider === 'keenable' ? apiKey : '',
    prefer: provider,
  }
  const r = await webSearch('GenOffice', 1, options)
  if (r.method === provider) return { ok: true }
  return {
    ok: false,
    error:
      r.method === 'error'
        ? (r.error ?? 'search failed')
        : `${provider} did not answer (service unavailable, key rejected or quota exhausted); fell back to ${r.method}`,
  }
}
