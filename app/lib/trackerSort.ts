// Excel-style value ordering and matching for the Tracker grid. Pure functions.
//
// Excel sorts: numbers (and dates) first, then text A-Z, then errors (#N/A…),
// then blanks. Filter lists treat "Delivered" and "delivered" as one value.

/** Case-insensitive identity used for filter matching ("Delivered" == "delivered"). */
export const foldKey = (s: string): string => s.toLowerCase()

const NUM_RE = /^\s*-?\$?\s*-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?\s*%?\s*$/
const ERR_RE = /^#[A-Z0-9/!?]+$/i

/** "1,200", "$45.50", "12%" -> number; anything else -> null. */
export function parseNumberText(s: string): number | null {
  if (!NUM_RE.test(s)) return null
  const n = Number(s.replace(/[\s$,%]/g, ''))
  return Number.isFinite(n) ? n : null
}

/** 0 = number, 1 = text, 2 = Excel error value. Blank is handled by callers (always last). */
export function textRank(s: string): 0 | 1 | 2 {
  if (parseNumberText(s) !== null) return 0
  return ERR_RE.test(s.trim()) ? 2 : 1
}

/** Compare two NON-blank cell texts the way Excel orders a column: numbers, text, errors. */
export function compareCellText(a: string, b: string): number {
  const ra = textRank(a), rb = textRank(b)
  if (ra !== rb) return ra - rb
  if (ra === 0) {
    const d = (parseNumberText(a) as number) - (parseNumberText(b) as number)
    if (d !== 0) return d
  }
  return a.localeCompare(b)
}

/** A Date/ISO placeholder that really means "empty cell" (Excel serial 0 → 12/30/1899, or 1970 epoch). */
export function isEmptyDatePlaceholder(raw: unknown): boolean {
  if (raw instanceof Date) return !isNaN(raw.getTime()) && raw.getFullYear() < 1990
  if (typeof raw === 'string') return /^(1899-12-30|1900-01-0[01]|1970-01-01)T00:00:00/.test(raw)
  return false
}

/** Unique filter-list values: case variants merged (first spelling kept), blank split out, sorted. */
export function uniqueFilterValues(
  texts: Iterable<string>, isDate: boolean, dateValue: (s: string) => number | null,
): string[] {
  const byFold = new Map<string, string>()
  for (const t of texts) { const k = foldKey(t); if (!byFold.has(k)) byFold.set(k, t) }
  const hasBlank = byFold.delete('')
  const arr = Array.from(byFold.values())
  if (isDate) {
    // Dates first (oldest to newest), then any words (Excel order), blank last.
    arr.sort((a, b) => {
      const da = dateValue(a), db = dateValue(b)
      if (da !== null && db !== null) return da - db
      if (da !== null) return -1
      if (db !== null) return 1
      return compareCellText(a, b)
    })
  } else {
    arr.sort(compareCellText)
  }
  if (hasBlank) arr.push('')
  return arr
}
