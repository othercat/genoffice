import { createI18n, defineStrings } from '@genoffice/i18n'
import { zh } from './zh'
import { en } from './en'
import { zhTW } from './zh-TW'

export type StudioKey = keyof typeof zh
// Share the English copy for labels without a reviewed translation.
export const studioText = createI18n(
  defineStrings({
    zh,
    en,
    'zh-TW': zhTW,
    ja: en,
    ko: en,
    fr: en,
    de: en,
    es: en,
    th: en,
    id: en,
    ru: en,
    ar: en,
    pt: en,
    it: en,
    pl: en,
    cs: en,
    nl: en,
    ms: en,
    he: en,
    hi: en,
    vi: en,
    tr: en,
    hu: en,
  }),
)
