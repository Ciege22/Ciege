// SCOP reconciliation — SCREEN ONLY. Answers "why does the SCOP screen count
// fewer construction-complete HOPs than the dashboard?" by comparing the master
// tracker's completed HOPs (MS16 Implementation Ends A) with what the SCOP
// screen counted. Pure functions over rows already in memory; nothing is stored,
// and nothing here feeds the SCOP numbers, exports, deck or emails.
import { SCOP_COLUMNS, ScopRow } from './scop'
import { normalizeTrackerHop, parseDateAny } from './grTracker'

export type NotCountedReason =
  | 'not-in-scop'          // no row for this HOP in the SCOP file
  | 'spelled-differently'  // SCOP has a row whose name only differs by spacing / punctuation
  | 'not-nokia'            // SCOP row exists but Service provider is not Nokia
  | 'cancelled'            // SCOP row is Nokia but marked cancelled (CXLD)
  | 'date-not-read'        // in scope but the date did not count (should not happen)

export interface NotCountedItem {
  hop: string
  reason: NotCountedReason
  detail: string
  scopName?: string
  ms16a: Date
}

export interface ScopOnlyItem {
  hop: string
  provider: string
  /** A master tracker HOP whose name only differs by spacing / punctuation. */
  possibleMasterName?: string
  possibleMasterComplete?: boolean
}

export interface ScopReconciliation {
  masterTotal: number
  masterComplete: number
  counted: number
  notCounted: NotCountedItem[]
  scopNotInMaster: ScopOnlyItem[]
}

const key = (s: string) => normalizeTrackerHop(s).trim().toLowerCase()
// Looser: ignore case, spaces and punctuation so "AB-1 <> AB-2" and "ab-1  to ab-2" meet.
const looseKey = (s: string) => normalizeTrackerHop(s).toLowerCase().replace(/[^a-z0-9]/g, '')

function col(header: unknown[], name: string): number {
  const want = name.trim().toLowerCase()
  return header.findIndex(h => String(h ?? '').trim().toLowerCase() === want)
}

interface MasterHop { name: string; ms16a: Date | null }

/** Same filter the dashboard and every other tracker read uses: DON 444 rows, one per HOP. */
function readMaster(trackerRows: unknown[][]): Map<string, MasterHop> {
  const out = new Map<string, MasterHop>()
  let headerRow = -1
  for (let i = 0; i < 10; i++) {
    if ((trackerRows[i] as unknown[] | undefined)?.some(c => String(c).trim() === 'HOP')) { headerRow = i; break }
  }
  if (headerRow === -1) return out
  const headers = trackerRows[headerRow] as unknown[]
  const find = (n: string) => headers.findIndex(h => String(h).trim() === n)
  const hopC = find('HOP'), donC = find('DON 444'), ms16C = find('MS16 Implementation Ends A')
  for (let i = headerRow + 1; i < trackerRows.length; i++) {
    const row = (trackerRows[i] ?? []) as unknown[]
    if (String(row[donC] || '').trim().toUpperCase() !== 'DON 444') continue
    const hop = String(row[hopC] || '').trim()
    if (!hop || hop === 'undefined') continue
    const k = key(hop)
    if (out.has(k)) continue
    out.set(k, { name: hop, ms16a: parseDateAny(row[ms16C]) })
  }
  return out
}

export function reconcileScopWithMaster(
  trackerRows: unknown[][], scopRows: unknown[][], dataset: ScopRow[],
): ScopReconciliation {
  const master = readMaster(trackerRows)
  const header = scopRows[0] ?? []
  const hopC = col(header, SCOP_COLUMNS.HOP)
  const provC = col(header, SCOP_COLUMNS.SCOPE)

  const scopAll = new Map<string, { name: string; provider: string }>()
  const scopLoose = new Map<string, string>()
  for (let i = 1; i < scopRows.length; i++) {
    const r = (scopRows[i] ?? []) as unknown[]
    const hop = String(r[hopC] ?? '').trim()
    if (!hop) continue
    const k = key(hop)
    if (!scopAll.has(k)) scopAll.set(k, { name: hop, provider: String(r[provC] ?? '').trim() })
    const lk = looseKey(hop)
    if (!scopLoose.has(lk)) scopLoose.set(lk, hop)
  }
  const inScope = new Map<string, ScopRow>()
  for (const d of dataset) { const k = key(d.hop); if (!inScope.has(k)) inScope.set(k, d) }

  const masterLoose = new Map<string, MasterHop>()
  for (const m of master.values()) { const lk = looseKey(m.name); if (!masterLoose.has(lk)) masterLoose.set(lk, m) }

  let masterComplete = 0, counted = 0
  const notCounted: NotCountedItem[] = []
  for (const [k, m] of master) {
    if (!m.ms16a) continue
    masterComplete++
    const ds = inScope.get(k)
    if (ds && ds.isConstructionComplete) { counted++; continue }
    if (ds) { notCounted.push({ hop: m.name, reason: 'date-not-read', detail: 'In SCOP scope, but its completion date did not count.', ms16a: m.ms16a }); continue }
    const any = scopAll.get(k)
    if (any) {
      if (any.provider.toLowerCase() !== 'nokia') {
        notCounted.push({ hop: m.name, reason: 'not-nokia', detail: `SCOP lists Service provider = "${any.provider || 'blank'}", so it is outside Nokia's scope.`, ms16a: m.ms16a })
      } else {
        notCounted.push({ hop: m.name, reason: 'cancelled', detail: 'SCOP marks this HOP cancelled (CXLD), so it is dropped from scope.', ms16a: m.ms16a })
      }
      continue
    }
    const near = scopLoose.get(looseKey(m.name))
    if (near) {
      notCounted.push({ hop: m.name, reason: 'spelled-differently', detail: 'SCOP has this HOP under a slightly different spelling, so the two files do not match.', scopName: near, ms16a: m.ms16a })
    } else {
      notCounted.push({ hop: m.name, reason: 'not-in-scop', detail: 'No row for this HOP in the SCOP tracker.', ms16a: m.ms16a })
    }
  }

  const scopNotInMaster: ScopOnlyItem[] = []
  for (const [k, s] of scopAll) {
    if (master.has(k)) continue
    const near = masterLoose.get(looseKey(s.name))
    scopNotInMaster.push({
      hop: s.name, provider: s.provider || 'blank',
      ...(near ? { possibleMasterName: near.name, possibleMasterComplete: !!near.ms16a } : {}),
    })
  }

  return { masterTotal: master.size, masterComplete, counted, notCounted, scopNotInMaster }
}
