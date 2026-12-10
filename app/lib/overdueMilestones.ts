// Dashboard → "Milestones Overdue" tile and its email.
//
// A HOP is "overdue" when at least one of its milestones has passed its date
// without being actualized. Which milestones, and what "passed" means for
// each, is deliberately simple and written down here in one place:
//
//   Start     MS15 Start F is before today and MS15 Start A is blank.
//   Complete  MS16 Ends F is before today and MS16 Ends A is blank.
//   Material  Material Forecast date is before today and there is no
//             Material Received date.
//   NTP       No NTP A, and the MS15 Start F date has already passed.
//   MSS       More than 2 days after MS15 Start A with no MSS / NMS Ready.
//   Power-Up  More than 2 days after MS15 Start A with no Power-Up Completion.
//
// Start / Complete / Material / NTP only apply while the HOP is not complete
// (MS16 A blank) — a finished HOP is left out. MSS and Power-Up are the
// exception: they trail construction, so they are still checked after a HOP
// completes (a finished HOP with no MSS date is exactly what this tile should
// catch). The cutovers and Decom have no rule yet, so they are not tracked.
//
// Pure functions only — no tracker data is stored anywhere; the caller hands in
// values it already parsed from the in-memory tracker rows.
import { applyEmailRouting, type EmailRouting } from './settings'

export type OverdueKind = 'Start' | 'Complete' | 'Material' | 'NTP' | 'MSS' | 'Power-Up'

export interface OverdueItem {
  kind: OverdueKind
  due: string      // M/D/YYYY
  daysLate: number // whole days, always >= 1
}

// MSS and Power-Up are expected within this many days of the actual start.
export const MSS_POWER_UP_WINDOW_DAYS = 2

export interface OverdueInput {
  today: Date
  ms15f: Date | null
  ms15a: Date | null
  ms16f: Date | null
  ms16a: Date | null
  hasNtp: boolean
  // null when the tracker has no Material Forecast date (or it holds a status
  // note instead of a date) — then Material is simply not checked.
  materialForecast: Date | null
  hasMaterialReceived: boolean
  // Each of these is only checked when the tracker actually has the column.
  mssTracked: boolean
  mssDone: boolean
  powerUpTracked: boolean
  powerUpDone: boolean
}

const DAY_MS = 24 * 60 * 60 * 1000
const startOfDay = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate())
const fmt = (d: Date) => `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`
const daysBetween = (later: Date, earlier: Date) =>
  Math.round((startOfDay(later).getTime() - startOfDay(earlier).getTime()) / DAY_MS)

export function computeOverdue(i: OverdueInput): OverdueItem[] {
  const out: OverdueItem[] = []
  const today = startOfDay(i.today)
  const complete = !!i.ms16a

  const push = (kind: OverdueKind, due: Date) => {
    const late = daysBetween(today, due)
    if (late >= 1) out.push({ kind, due: fmt(due), daysLate: late })
  }

  if (!complete) {
    if (i.ms15f && !i.ms15a) push('Start', i.ms15f)
    if (i.ms16f) push('Complete', i.ms16f)
    if (i.materialForecast && !i.hasMaterialReceived) push('Material', i.materialForecast)
    if (!i.hasNtp && i.ms15f) push('NTP', i.ms15f)
  }

  if (i.ms15a) {
    const due = new Date(i.ms15a.getFullYear(), i.ms15a.getMonth(), i.ms15a.getDate() + MSS_POWER_UP_WINDOW_DAYS)
    if (i.mssTracked && !i.mssDone) push('MSS', due)
    if (i.powerUpTracked && !i.powerUpDone) push('Power-Up', due)
  }

  return out
}

// A sub-milestone cell counts as filled when it holds a real date OR a real
// status word (e.g. "N/A", "Not required") — only a truly blank cell, or the
// Excel zero-date artifact (1899-12-30 / 1970-01-01) a blank cell can turn
// into, counts as missing. Same idea as the GC view's MSS/Power-Up cells.
export function cellFilled(value: unknown, parseD: (v: unknown) => Date | null): boolean {
  if (value == null || value === '') return false
  if (parseD(value)) return true
  if (value instanceof Date || typeof value === 'number') return false
  const s = String(value).trim()
  if (!s) return false
  if (/^(1899-12-30|1970-01-01)/.test(s)) return false
  const l = s.toLowerCase()
  return l !== 'nan' && l !== 'null' && l !== 'undefined'
}

export const maxDaysLate = (items: OverdueItem[]) => items.reduce((m, x) => Math.max(m, x.daysLate), 0)

export const overdueSummary = (items: OverdueItem[]) =>
  [...items].sort((a, b) => b.daysLate - a.daysLate).map(x => `${x.kind} ${x.daysLate}d`).join(', ')

// Notes come from the tracker's "CX Notes:" column. Each HOP has two site
// rows that can carry different notes, so both are combined. A note is
// flattened to one line so it can't break the email layout, and capped so one
// very long history can't push the whole draft past what a mail link carries.
export function combineNotes(values: unknown[], max = 300): string {
  const seen = new Set<string>()
  const parts: string[] = []
  for (const v of values) {
    const flat = String(v ?? '').replace(/\s+/g, ' ').trim()
    if (!flat || flat.toLowerCase() === 'nan') continue
    if (seen.has(flat)) continue
    seen.add(flat)
    parts.push(flat)
  }
  const joined = parts.join(' | ')
  return joined.length > max ? `${joined.slice(0, max - 1).trimEnd()}…` : joined
}

export interface OverdueEmailHop {
  hop: string
  pathId: string
  cm: string
  notes: string
  overdue: OverdueItem[]
}

function todayStr(): string {
  const d = new Date()
  return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`
}

export interface OverdueEmail { to: string; cc: string; subject: string; body: string }

// Plain "\n" line breaks (no HTML table, no tabs) so it opens cleanly as a
// plain-text mail link, and so the clipboard fallback for long lists pastes
// as-is. Grouped by CM because that is who is held to the date.
export function buildOverdueMilestonesEmail(
  hops: OverdueEmailHop[],
  ccList: string[],
  routing: Record<string, EmailRouting> | undefined,
): OverdueEmail {
  const subject = `Overdue Milestones | ${hops.length} HOP${hops.length === 1 ? '' : 's'} | ${todayStr()}`

  const byCm = new Map<string, OverdueEmailHop[]>()
  hops.forEach(h => {
    const key = h.cm.trim() || 'UNASSIGNED CM'
    byCm.set(key, [...(byCm.get(key) ?? []), h])
  })
  const cmNames = Array.from(byCm.keys()).sort((a, b) => a.localeCompare(b))

  let body = `Hi Team,\n\n`
  body += `Please confirm actuals below, if they did not complete what is the new forecast.\n\n`
  body += `${hops.length} HOP${hops.length === 1 ? '' : 's'} with an overdue milestone:\n\n`
  cmNames.forEach(cm => {
    const list = [...(byCm.get(cm) ?? [])].sort((a, b) => maxDaysLate(b.overdue) - maxDaysLate(a.overdue))
    body += `${cm.toUpperCase()} (${list.length} HOP${list.length === 1 ? '' : 's'})\n\n`
    list.forEach(h => {
      body += `• ${h.hop}  |  Path ID ${h.pathId || '—'}\n`
      body += `Overdue: ${[...h.overdue].sort((a, b) => b.daysLate - a.daysLate).map(x => `${x.kind} – was ${x.due.replace(/\/\d{4}$/, '')} (${x.daysLate}d late)`).join(' · ')}\n`
      body += `Notes: ${h.notes || '—'}\n\n`
    })
  })
  body += `Thank you,\nCJ`

  const { to, cc } = applyEmailRouting(routing, 'overdueMilestonesEmail', [], ccList)
  return { to, cc, subject, body }
}
