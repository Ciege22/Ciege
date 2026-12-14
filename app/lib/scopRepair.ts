// SCOP "Construction Complete Actual" repair.
//
// Background (12/14/2026): SharePoint refuses file downloads for this app, so
// SCOP is read through Graph's Excel API, which asks Excel Online for cell
// values. In the COP tracker that column is a formula; Excel Online evaluates
// it to #VALUE! for every row (desktop Excel and the old download showed the
// last saved dates). CJ confirmed the column mirrors MS16 Implementation Ends A
// in the master tracker, so when the SCOP file's own cells are errors we fill
// each HOP's date from the master tracker instead. Every OTHER SCOP column
// still comes from the SCOP file. Cells that already hold a real date are never
// touched, so if downloads ever work again this does nothing.
//
// Pure functions over rows already in memory — nothing is stored anywhere.
import { SCOP_COLUMNS } from './scop'
import { buildTrackerDateMap, normalizeTrackerHop } from './grTracker'

export interface ScopRepairInfo {
  /** Rows whose Construction Complete Actual was an error and got a tracker date. */
  filled: number
  /** Rows with an error whose HOP is in the tracker but has no MS16 Ends A (left blank = not complete). */
  notComplete: number
  /** Rows with an error whose HOP was not found in the tracker (left blank). */
  notFound: number
  /** Rows that were errors in total. */
  total: number
}

function columnIndex(headerRow: unknown[], name: string): number {
  const want = name.trim().toLowerCase()
  return headerRow.findIndex(h => String(h ?? '').trim().toLowerCase() === want)
}

/** A cell the Excel API could not evaluate comes back as an Excel error string. */
function isExcelError(v: unknown): boolean {
  return typeof v === 'string' && /^#[A-Z0-9/!?_]+$/i.test(v.trim())
}

/** True when SCOP's Construction Complete Actual column holds Excel errors. */
export function scopNeedsConstructionRepair(rows: unknown[][] | null | undefined): boolean {
  if (!rows || rows.length < 2) return false
  const c = columnIndex(rows[0] ?? [], SCOP_COLUMNS.CONSTRUCTION_COMPLETE_ACTUAL)
  if (c < 0) return false
  for (let i = 1; i < rows.length; i++) if (isExcelError((rows[i] ?? [])[c])) return true
  return false
}

/** Returns a copy of the SCOP stored rows (header at index 0) with error cells in
 * Construction Complete Actual replaced by the master tracker's MS16 Ends A. */
export function repairScopConstructionComplete(
  scopRows: unknown[][], trackerRows: unknown[][],
): { rows: unknown[][]; info: ScopRepairInfo } {
  const header = scopRows[0] ?? []
  const cca = columnIndex(header, SCOP_COLUMNS.CONSTRUCTION_COMPLETE_ACTUAL)
  const hopCol = columnIndex(header, SCOP_COLUMNS.HOP)
  const info: ScopRepairInfo = { filled: 0, notComplete: 0, notFound: 0, total: 0 }
  if (cca < 0 || hopCol < 0) return { rows: scopRows, info }

  const trackerByHop = buildTrackerDateMap(trackerRows)
  const out: unknown[][] = [scopRows[0]]
  for (let i = 1; i < scopRows.length; i++) {
    const row = scopRows[i] ?? []
    if (!isExcelError(row[cca])) { out.push(row); continue }
    info.total++
    const hop = String(row[hopCol] ?? '').trim()
    const t = hop ? trackerByHop.get(normalizeTrackerHop(hop).trim().toLowerCase()) : undefined
    const copy = row.slice()
    if (!t) { info.notFound++; copy[cca] = null }
    else if (!t.ms16a) { info.notComplete++; copy[cca] = null }
    else { info.filled++; copy[cca] = t.ms16a }
    out.push(copy)
  }
  return { rows: out, info }
}
