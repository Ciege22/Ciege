// Pure helpers for the Excel-API read path (no network, no app imports, so
// they can be tested on their own).
//
// Why this exists: on 12/10/2026 SharePoint began refusing every way of
// downloading a file's bytes for this app (401 on both the direct link and
// Graph /content) while Graph's Excel API — which asks Excel Online for cell
// values instead of fetching the file — kept working. The Excel API returns
// plain JSON values, so these helpers turn those values back into a small
// in-memory .xlsx (only the one sheet the app needs) and hand it to the SAME
// parsers the downloaded file goes through. Nothing downstream changes, and
// nothing here is stored anywhere.
import * as XLSX from 'xlsx'

/** Excel column number (1-based) -> letters: 1 -> A, 27 -> AA. */
export function columnLetters(n: number): string {
  let s = ''
  while (n > 0) {
    const r = (n - 1) % 26
    s = String.fromCharCode(65 + r) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

/** True when an Excel number format displays a date and/or time (the Excel
 * API returns dates as plain serial numbers, so the format is the only way to
 * tell a date cell from an ordinary number). */
export function isDateFormat(fmt: unknown): boolean {
  if (typeof fmt !== 'string' || !fmt) return false
  const f = fmt
    .replace(/"[^"]*"/g, '')   // quoted literal text
    .replace(/\\./g, '')       // escaped characters
    .replace(/\[[^\]]*\]/g, m => (/^\[(h+|m+|s+)\]$/i.test(m) ? m.slice(1, -1) : '')) // keep [h]/[mm]/[ss], drop [$-409]/[Red]
  if (/^\s*general\s*$/i.test(f)) return false
  return /[dmyhs]/i.test(f)
}

export interface RangeBlock {
  /** Zero-based row index in the sheet where this block's first row sits. */
  firstRow: number
  values: unknown[][]
  numberFormat: unknown[][]
}

/** Splits `totalRows` rows into [firstRow, lastRow] (zero-based, inclusive)
 * pieces of at most `cellBudget` cells each, for `cols` columns. */
export function planRowChunks(totalRows: number, cols: number, cellBudget: number): [number, number][] {
  const perChunk = Math.max(1, Math.floor(cellBudget / Math.max(1, cols)))
  const out: [number, number][] = []
  for (let r = 0; r < totalRows; r += perChunk) out.push([r, Math.min(totalRows - 1, r + perChunk - 1)])
  return out
}

/** Builds a one-sheet .xlsx from Excel-API blocks. Blank cells ("") stay
 * truly blank, date-formatted numbers keep their format (so the parser's
 * cellDates read turns them into Dates exactly as it does for a real file),
 * everything else keeps its value and type. */
export function buildWorkbookBuffer(sheetName: string, blocks: RangeBlock[]): ArrayBuffer {
  const aoa: unknown[][] = []
  for (const b of blocks) {
    b.values.forEach((row, i) => {
      const fmts = b.numberFormat[i] ?? []
      aoa[b.firstRow + i] = row.map((v, c) => {
        if (v === '' || v === null || v === undefined) return null
        if (typeof v === 'number' && isDateFormat(fmts[c])) return { t: 'n', v, z: String(fmts[c]) }
        return v
      })
    })
  }
  // Rows nobody filled (should not happen) become empty rows, not holes.
  for (let i = 0; i < aoa.length; i++) if (!aoa[i]) aoa[i] = []
  const ws = XLSX.utils.aoa_to_sheet(aoa as unknown[][])
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, sheetName)
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer
}
