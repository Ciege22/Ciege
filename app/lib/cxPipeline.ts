// Construction Pipeline — the Cx Starts / Cx Completes month-over-month charts
// from the weekly deck, computed live from the tracker already loaded in the
// browser so they move every time the tracker refreshes.
//
// The counting rules deliberately mirror the deck builder
// (backend/build_deck.py extract_data → cx_starts_fc / cx_starts_act /
// cx_complete_fc / cx_complete_act) so a bar here matches the same bar on the
// slide built from the same tracker:
//   • DON 444 rows only, one row per HOP (the FIRST row, like the deck's
//     drop_duplicates(subset=['HOP'])).
//   • "Qualified forecasted" bars count only QUALIFIED HOPs — NTP A and
//     Material Received A both have a real date (year >= 2025) — bucketed by
//     MS15 F (starts) or MS16 F (completes). This is the deck's Forecast bar.
//   • "All forecasted" counts every forecasted HOP regardless of readiness,
//     split into qualified / missing material / missing NTP / missing both
//     (web page only — the deck keeps the qualified-only bar).
//   • Actual bars count every DON 444 HOP (qualified or not) by MS15 A / MS16 A.
//   • Months run from the earliest qualified forecast through at least
//     Mar/27, and everything up through Jan/26 is folded into one "Jan/26+"
//     bucket.
//
// Only counts are produced — no HOP names, sites or coordinates leave the
// tracker rows. The Plan numbers (aggregate counts the PM types in) are the
// one thing saved to Supabase.

import { supabase } from './supabase'

const MONTH_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

export interface CxSeries {
  labels: string[]
  months: [number, number][] // [month 1-12, year]; the Jan/26+ bucket is [1, 2026]
  forecast: number[]        // QUALIFIED forecast: NTP + material both in hand
  actual: number[]
  // Everything forecast for the month regardless of readiness, split by what
  // is still missing. allForecast = forecast + missingMaterial + missingNtp +
  // missingBoth, always.
  allForecast: number[]
  missingMaterial: number[] // has NTP, no material
  missingNtp: number[]      // has material, no NTP
  missingBoth: number[]     // neither
}

export interface CxPipeline {
  starts: CxSeries
  completes: CxSeries
  totalHops: number
  startedHops: number
  completedHops: number
}

export interface CxPlan {
  starts: Record<string, number>
  complete: Record<string, number>
}

export const EMPTY_PLAN: CxPlan = { starts: {}, complete: {} }

// Same guard every other date parser in this app uses: a blank Excel cell can
// round-trip as the 1899-12-30 / 1970 epoch, which is not a real date.
function parseDate(val: unknown): Date | null {
  if (val == null || val === '') return null
  if (val instanceof Date) {
    return isNaN(val.getTime()) || val.getFullYear() < 1990 ? null : val
  }
  if (typeof val === 'number') {
    if (val > 40000 && val < 60000) {
      const d = new Date((val - 25569) * 86400 * 1000)
      return isNaN(d.getTime()) || d.getFullYear() < 1990 ? null : d
    }
    return null
  }
  const s = String(val).trim()
  if (!s || s === 'null' || s === 'undefined' || s === 'NaN') return null
  const d = new Date(s)
  if (!isNaN(d.getTime())) return d.getFullYear() < 1990 ? null : d
  const parts = s.split('/')
  if (parts.length === 3) {
    const d2 = new Date(parseInt(parts[2]), parseInt(parts[0]) - 1, parseInt(parts[1]))
    return isNaN(d2.getTime()) || d2.getFullYear() < 1990 ? null : d2
  }
  return null
}

export function monthLabel(month: number, year: number): string {
  return `${MONTH_ABBR[month - 1]}/${String(year).slice(2)}`
}

function monthRange(min: Date, max: Date): [number, number][] {
  const out: [number, number][] = []
  let y = min.getFullYear()
  let m = min.getMonth() + 1
  const ey = max.getFullYear()
  const em = max.getMonth() + 1
  while (y < ey || (y === ey && m <= em)) {
    out.push([m, y])
    m += 1
    if (m > 12) { m = 1; y += 1 }
  }
  return out
}

function countIn(dates: (Date | null)[], m: number, y: number): number {
  let n = 0
  for (const d of dates) if (d && d.getMonth() + 1 === m && d.getFullYear() === y) n++
  return n
}

// Folds every month up through Jan/2026 into a single "Jan/26+" bucket.
function consolidate(months: [number, number][], ...arrays: number[][]): { months: [number, number][]; labels: string[]; arrays: number[][] } {
  const isPre = (m: number, y: number) => y < 2026 || (y === 2026 && m === 1)
  const preIdx: number[] = []
  const postIdx: number[] = []
  months.forEach(([m, y], i) => (isPre(m, y) ? preIdx : postIdx).push(i))
  if (preIdx.length === 0) {
    return { months, labels: months.map(([m, y]) => monthLabel(m, y)), arrays }
  }
  return {
    months: [[1, 2026], ...postIdx.map(i => months[i])],
    labels: ['Jan/26+', ...postIdx.map(i => monthLabel(months[i][0], months[i][1]))],
    arrays: arrays.map(arr => [preIdx.reduce((s, i) => s + arr[i], 0), ...postIdx.map(i => arr[i])]),
  }
}

/** Returns null when the rows don't have the expected HOP header yet. */
export function computeCxPipeline(rows: unknown[][]): CxPipeline | null {
  let headerRow = -1
  for (let i = 0; i < Math.min(10, rows.length); i++) {
    if ((rows[i] as unknown[])?.some(c => String(c).trim() === 'HOP')) { headerRow = i; break }
  }
  if (headerRow === -1) return null

  const headers = rows[headerRow] as unknown[]
  const col = (name: string) => headers.findIndex(h => String(h).trim() === name)
  const hopCol = col('HOP')
  const donCol = col('DON 444')
  const ms15fCol = col('MS15 Implementation Start F')
  const ms15aCol = col('MS15 Implementation Start A')
  const ms16fCol = col('MS16 Implementation Ends F')
  const ms16aCol = col('MS16 Implementation Ends A')
  const ntpCol = col('NTP A')
  const matCol = headers.findIndex(h => String(h).trim().replace(/\s+/g, ' ') === 'Material Received A')
  if ([hopCol, donCol, ms15fCol, ms15aCol, ms16fCol, ms16aCol].some(c => c < 0)) return null

  // DON 444 only, first row per HOP (the deck's drop_duplicates keeps the first).
  const seen = new Set<string>()
  const hops: unknown[][] = []
  for (let i = headerRow + 1; i < rows.length; i++) {
    const row = rows[i] as unknown[]
    if (!row) continue
    if (String(row[donCol] ?? '').trim().toUpperCase() !== 'DON 444') continue
    const hop = String(row[hopCol] ?? '').trim()
    if (!hop || hop === 'undefined') continue
    if (seen.has(hop)) continue
    seen.add(hop)
    hops.push(row)
  }

  const hasNtpOf = (row: unknown[]) => {
    const ntp = ntpCol >= 0 ? parseDate(row[ntpCol]) : null
    return !!(ntp && ntp.getFullYear() >= 2025)
  }
  const hasMatOf = (row: unknown[]) => {
    const mat = matCol >= 0 ? parseDate(row[matCol]) : null
    return !!(mat && mat.getFullYear() >= 2025)
  }

  const ms15f = hops.map(r => parseDate(r[ms15fCol]))
  const ms15a = hops.map(r => parseDate(r[ms15aCol]))
  const ms16f = hops.map(r => parseDate(r[ms16fCol]))
  const ms16a = hops.map(r => parseDate(r[ms16aCol]))
  const hasNtp = hops.map(hasNtpOf)
  const hasMat = hops.map(hasMatOf)
  const isQual = hops.map((_, i) => hasNtp[i] && hasMat[i])
  const pick = (dates: (Date | null)[], keep: (i: number) => boolean) => dates.map((d, i) => (keep(i) ? d : null))

  const build = (fcAll: (Date | null)[], act: (Date | null)[]): CxSeries => {
    const fcQual = pick(fcAll, i => isQual[i])
    // The month range now has to cover EVERY forecasted HOP (not just the
    // qualified ones) so an unqualified HOP pushed out to a later month still
    // gets a column. For the qualified series this only ever adds columns.
    const real = fcAll.filter((d): d is Date => d !== null)
    const floor = new Date(2027, 2, 1)
    const min = real.length ? new Date(Math.min(...real.map(d => d.getTime()))) : new Date(2026, 2, 1)
    const maxReal = real.length ? new Date(Math.max(...real.map(d => d.getTime()))) : floor
    const max = maxReal > floor ? maxReal : floor
    const months = monthRange(min, max)
    const count = (dates: (Date | null)[]) => months.map(([m, y]) => countIn(dates, m, y))
    const fc = count(fcQual)
    const ac = count(act)
    const all = count(fcAll)
    const missMat = count(pick(fcAll, i => hasNtp[i] && !hasMat[i]))
    const missNtp = count(pick(fcAll, i => !hasNtp[i] && hasMat[i]))
    const missBoth = count(pick(fcAll, i => !hasNtp[i] && !hasMat[i]))
    const folded = consolidate(months, fc, ac, all, missMat, missNtp, missBoth)
    const [f, a, al, mm, mn, mb] = folded.arrays
    return {
      labels: folded.labels, months: folded.months,
      forecast: f, actual: a, allForecast: al,
      missingMaterial: mm, missingNtp: mn, missingBoth: mb,
    }
  }

  return {
    starts: build(ms15f, ms15a),
    completes: build(ms16f, ms16a),
    totalHops: hops.length,
    startedHops: ms15a.filter(Boolean).length,
    completedHops: ms16a.filter(Boolean).length,
  }
}

// ─────────────────────────────────────────────
// PLAN — aggregate counts the PM types in, one number per month per chart.
// Same pm_updates_cache id/updates/updated_at pattern the rest of the app
// uses for small saved values (settings, saved views, column widths).
// ─────────────────────────────────────────────

const PLAN_ROW_ID = 'cx-pipeline-plan'

function cleanCounts(raw: unknown): Record<string, number> {
  const out: Record<string, number> = {}
  if (raw && typeof raw === 'object') {
    for (const [k, v] of Object.entries(raw as Record<string, unknown>)) {
      const n = typeof v === 'number' ? v : parseInt(String(v), 10)
      if (Number.isFinite(n) && n >= 0 && n < 100000) out[k] = Math.round(n)
    }
  }
  return out
}

export async function loadCxPlan(): Promise<CxPlan> {
  try {
    const { data } = await supabase.from('pm_updates_cache').select('updates').eq('id', PLAN_ROW_ID).maybeSingle()
    if (data?.updates) {
      const parsed = JSON.parse(data.updates)
      return { starts: cleanCounts(parsed?.starts), complete: cleanCounts(parsed?.complete) }
    }
  } catch {
    // fall through to an empty plan
  }
  return { starts: {}, complete: {} }
}

/** Returns true when the save went through. */
export async function saveCxPlan(plan: CxPlan): Promise<boolean> {
  try {
    const { error } = await supabase.from('pm_updates_cache').upsert({
      id: PLAN_ROW_ID,
      updates: JSON.stringify({ starts: cleanCounts(plan.starts), complete: cleanCounts(plan.complete) }),
      updated_at: new Date().toISOString(),
    })
    return !error
  } catch {
    return false
  }
}
