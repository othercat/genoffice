import { rubyReadingStyleOf } from '@genoffice/docx-engine'

/** a reading's font ('' = the base text's), its size and its distance above the base, in points */
export interface RubyReading {
  font: string
  sizePt: number
  offsetPt: number
}

export const DEFAULT_BASE_HALF_POINTS = 21

/** Word raises a reading by the base size less a point; anything more is the dialog's distance */
export const restRaise = (baseHalfPoints: number): number => Math.max(0, baseHalfPoints - 2)

/** the reading of a guide as the dialog and the page show it */
export function rubyReadingOf(xml: string, baseHalfPoints = DEFAULT_BASE_HALF_POINTS): RubyReading {
  const style = rubyReadingStyleOf(xml)
  const base = style.baseSizeHalfPoints ?? baseHalfPoints
  const raise = style.raiseHalfPoints ?? restRaise(base)
  return {
    font: style.font ?? '',
    sizePt: (style.sizeHalfPoints ?? Math.max(2, Math.round(base / 2))) / 2,
    offsetPt: Math.max(0, raise - restRaise(base)) / 2,
  }
}
