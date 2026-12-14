// Diagnostic only (used by /sharepoint-test): tries each way of reading one
// SharePoint file and reports ONLY the HTTP status and Graph's error code /
// message for each — never any file contents or cell values. Built to answer
// "which step is being refused with a 401, and would the Excel API get through
// where the file download doesn't?" without changing how the real app loads.
import { isDateFormat, columnLetters, type RangeBlock } from './excelApiConvert'
import {
  FILES, GRAPH_BASE, resolveSiteId, pickSheet, getNamedFileItem, readNamedFileViaExcelApi, type SharePointFileKey, type FetchControl,
} from './sharepoint'

export interface ProbeStep {
  name: string
  ok: boolean
  status: number | null // null = the request itself failed (network/CORS)
  detail: string
}

const control: FetchControl = { timeoutMs: 150_000 }

async function errorDetail(res: Response): Promise<string> {
  let body = ''
  try { body = await res.text() } catch { /* ignore */ }
  if (!body) return `${res.status} ${res.statusText || ''} (no error message in response body)`.trim()
  try {
    const j = JSON.parse(body) as { error?: { code?: string; message?: string; innerError?: { code?: string } } }
    const e = j.error
    if (e) return [e.code, e.innerError?.code, e.message].filter(Boolean).join(' · ')
  } catch { /* not JSON */ }
  return body.slice(0, 200).replace(/\s+/g, ' ')
}

async function timedFetch(url: string, init: RequestInit): Promise<Response> {
  const ctl = new AbortController()
  const t = setTimeout(() => ctl.abort(), control.timeoutMs)
  try { return await fetch(url, { ...init, signal: ctl.signal }) } finally { clearTimeout(t) }
}

export async function probeFileAccess(
  accessToken: string, key: SharePointFileKey, onStep: (steps: ProbeStep[]) => void,
): Promise<ProbeStep[]> {
  const { site, path } = FILES[key]
  const steps: ProbeStep[] = []
  const push = (s: ProbeStep) => { steps.push(s); onStep([...steps]) }
  const auth = { headers: { Authorization: `Bearer ${accessToken}` } }
  const guard = async (name: string, fn: () => Promise<ProbeStep>) => {
    try { push(await fn()) } catch (err) {
      push({ name, ok: false, status: null, detail: err instanceof Error ? err.message : 'Request failed' })
    }
  }

  let siteId = ''
  await guard('1. Find the site', async () => {
    siteId = await resolveSiteId(accessToken, site, control)
    return { name: '1. Find the site', ok: true, status: 200, detail: 'Site found.' }
  })
  if (!siteId) return steps

  const itemUrl = `${GRAPH_BASE}/sites/${siteId}/drive/root:${encodeURI(path)}`
  let downloadUrl = ''
  let itemId = ''
  await guard('2. Read file info (Graph)', async () => {
    const res = await timedFetch(itemUrl, auth)
    if (!res.ok) return { name: '2. Read file info (Graph)', ok: false, status: res.status, detail: await errorDetail(res) }
    const j = await res.json() as { id?: string; size?: number; '@microsoft.graph.downloadUrl'?: string }
    itemId = j.id ?? ''
    downloadUrl = j['@microsoft.graph.downloadUrl'] ?? ''
    return {
      name: '2. Read file info (Graph)', ok: true, status: res.status,
      detail: `Found, ${(j.size ?? 0).toLocaleString()} bytes. Direct download link ${downloadUrl ? 'provided' : 'NOT provided'}.`,
    }
  })

  if (downloadUrl) {
    await guard('3. Direct download link', async () => {
      const res = await timedFetch(downloadUrl, { headers: { Range: 'bytes=0-1023' } })
      return {
        name: '3. Direct download link', ok: res.ok, status: res.status,
        detail: res.ok ? 'First 1 KB fetched.' : await errorDetail(res),
      }
    })
  }

  await guard('4. Signed-in download (/content)', async () => {
    const res = await timedFetch(`${itemUrl}:/content`, { headers: { Authorization: `Bearer ${accessToken}`, Range: 'bytes=0-1023' } })
    return {
      name: '4. Signed-in download (/content)', ok: res.ok, status: res.status,
      detail: res.ok ? 'First 1 KB fetched.' : await errorDetail(res),
    }
  })

  if (itemId) {
    // Excel API checks, each timed and tried ONCE (no retries) so the numbers
    // show what this particular workbook can and can't do. Built for the big
    // CR file, where Excel Online answers 504 "took too long".
    const wb = `${GRAPH_BASE}/sites/${siteId}/drive/items/${itemId}/workbook`
    const timed = async (name: string, fn: () => Promise<{ ok: boolean; status: number; detail: string }>) => {
      const t0 = Date.now()
      try {
        const r = await fn()
        push({ name, ok: r.ok, status: r.status, detail: `${r.detail} [${((Date.now() - t0) / 1000).toFixed(1)}s]` })
      } catch (err) {
        push({ name, ok: false, status: null, detail: `${err instanceof Error ? err.message : 'Request failed'} [${((Date.now() - t0) / 1000).toFixed(1)}s]` })
      }
    }
    let sheetName: string | null = null
    await timed('5. Excel API: list sheets', async () => {
      const res = await timedFetch(`${wb}/worksheets?$select=name`, auth)
      if (!res.ok) return { ok: false, status: res.status, detail: await errorDetail(res) }
      const j = await res.json() as { value?: { name: string }[] }
      const names = (j.value ?? []).map(v => v.name)
      sheetName = pickSheet(key, names)
      return { ok: true, status: res.status, detail: `Sheets: ${names.join(', ') || '(none)'}. Using: ${sheetName ?? '(none matched)'}` }
    })
    if (!sheetName) sheetName = key === 'cr' ? 'CR Tracker' : 'HOPs'

    let sessionHeader: Record<string, string> = {}
    await timed('6. Excel API: open read-only session', async () => {
      const res = await timedFetch(`${wb}/createSession`, {
        method: 'POST', headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ persistChanges: false }),
      })
      if (!res.ok) return { ok: false, status: res.status, detail: await errorDetail(res) }
      const j = await res.json() as { id?: string }
      if (j.id) sessionHeader = { 'workbook-session-id': j.id }
      return { ok: true, status: res.status, detail: 'Session opened (nothing is saved to the file).' }
    })

    const sheetUrl = `${wb}/worksheets('${encodeURIComponent(String(sheetName).replace(/'/g, "''"))}')`
    const rangeStep = (label: string, address: string, select: string) =>
      timed(label, async () => {
        const res = await timedFetch(`${sheetUrl}/range(address='${address}')?$select=${select}`, { headers: { Authorization: `Bearer ${accessToken}`, ...sessionHeader } })
        return { ok: res.ok, status: res.status, detail: res.ok ? `Read OK (${address}, ${select}; values not shown).` : await errorDetail(res) }
      })
    await rangeStep('7. Read 3x3 cells (values only)', 'A1:C3', 'values')
    await rangeStep('8. Read 3x3 cells (number formats only)', 'A1:C3', 'numberFormat')
    await rangeStep('9. Read 200 rows x 32 cols (values only)', 'A1:AF200', 'values')
    await rangeStep('10. Read 200 rows x 32 cols (values + formats)', 'A1:AF200', 'values,numberFormat')
    await timed('11. Find the sheet\'s used range', async () => {
      const res = await timedFetch(`${sheetUrl}/usedRange(valuesOnly=true)?$select=rowCount,columnCount`, { headers: { Authorization: `Bearer ${accessToken}`, ...sessionHeader } })
      if (!res.ok) return { ok: false, status: res.status, detail: await errorDetail(res) }
      const j = await res.json() as { rowCount?: number; columnCount?: number }
      return { ok: true, status: res.status, detail: `${j.rowCount ?? '?'} rows x ${j.columnCount ?? '?'} columns` }
    })
    if (sessionHeader['workbook-session-id']) {
      fetch(`${wb}/closeSession`, { method: 'POST', headers: { Authorization: `Bearer ${accessToken}`, ...sessionHeader } }).catch(() => {})
    }
  }
  return steps
}

// ─────────────────────────────────────────────
// Column check — STRUCTURE ONLY. For each requested column header it reports
// how many cells are blank / date-formatted numbers / plain numbers / text /
// true-false, plus the distinct number formats Excel reports. It never prints
// a cell value (no HOP names, dates or amounts), so a screenshot of it can be
// shared safely. Reads through the same Excel API path the app now uses.
// ─────────────────────────────────────────────
export async function checkColumns(accessToken: string, key: SharePointFileKey, headers: string[]): Promise<string[]> {
  const out: string[] = []
  const { id, size } = await getNamedFileItem(accessToken, key)
  let blocks: RangeBlock[] = []
  await readNamedFileViaExcelApi(accessToken, key, id, control, size, b => { blocks = b })
  const rows: unknown[][] = []
  const fmts: unknown[][] = []
  blocks.forEach(b => b.values.forEach((r, i) => { rows[b.firstRow + i] = r; fmts[b.firstRow + i] = b.numberFormat[i] ?? [] }))
  out.push(`Rows read: ${rows.length}`)

  const wanted = headers.map(h => h.trim().toLowerCase()).filter(Boolean)
  let headerRow = -1
  for (let r = 0; r < Math.min(rows.length, 25) && headerRow < 0; r++) {
    if ((rows[r] ?? []).some(c => typeof c === 'string' && wanted.includes(c.trim().toLowerCase()))) headerRow = r
  }
  if (headerRow < 0) { out.push(`None of these headers were found in the first 25 rows: ${headers.join(' | ')}`); return out }
  out.push(`Header row found at sheet row ${headerRow + 1}.`)
  const headerCells = (rows[headerRow] ?? []).map(c => String(c ?? '').trim())

  for (const h of headers) {
    const lc = h.trim().toLowerCase()
    const col = headerCells.findIndex(c => c.toLowerCase() === lc)
    if (col < 0) {
      const near = headerCells.filter(c => c && lc.split(/\s+/).some(w => w.length > 3 && c.toLowerCase().includes(w)))
      out.push(`"${h}": NOT FOUND. Similar headers: ${near.join(' | ') || '(none)'}`)
      continue
    }
    const t = { blank: 0, dateNum: 0, plainNum: 0, text: 0, bool: 0 }
    const fmtCount = new Map<string, number>()
    let nokia = 0
    for (let r = headerRow + 1; r < rows.length; r++) {
      const v = (rows[r] ?? [])[col]
      const f = String((fmts[r] ?? [])[col] ?? '')
      if (v === '' || v === null || v === undefined) { t.blank++; continue }
      if (typeof v === 'number') {
        if (isDateFormat(f)) t.dateNum++; else t.plainNum++
        fmtCount.set(f, (fmtCount.get(f) ?? 0) + 1)
      } else if (typeof v === 'boolean') t.bool++
      else { t.text++; if (String(v).trim().toLowerCase() === 'nokia') nokia++ }
    }
    const topFmts = Array.from(fmtCount.entries()).sort((a, b) => b[1] - a[1]).slice(0, 4).map(([f, n]) => `"${f}" x${n}`).join(', ')
    out.push(`"${h}" (col ${col + 1}): blank ${t.blank} · date-formatted numbers ${t.dateNum} · plain numbers ${t.plainNum} · text ${t.text} · true/false ${t.bool}`
      + (nokia ? ` · text equal to "Nokia": ${nokia}` : '') + (topFmts ? ` · number formats: ${topFmts}` : ''))
  }

  // Deeper look: ask Excel itself how it classifies a slice of each column
  // (valueTypes: Empty / String / Integer / Double / Boolean / Error) next to
  // what the app receives, over up to 80 data rows. Counts and first-character
  // classes only — never a value.
  try {
    const { site } = FILES[key]
    const siteId = await resolveSiteId(accessToken, site, control)
    const wbUrl = `${GRAPH_BASE}/sites/${siteId}/drive/items/${id}/workbook`
    const sheetsRes = await timedFetch(`${wbUrl}/worksheets?$select=name`, { headers: { Authorization: `Bearer ${accessToken}` } })
    const names = ((await sheetsRes.json()) as { value?: { name: string }[] }).value?.map(v => v.name) ?? []
    const sheet = pickSheet(key, names)
    if (sheet) {
      const sheetUrl = `${wbUrl}/worksheets('${encodeURIComponent(sheet.replace(/'/g, "''"))}')`
      for (const h of headers) {
        const col = headerCells.findIndex(c => c.toLowerCase() === h.trim().toLowerCase())
        if (col < 0) continue
        const L = columnLetters(col + 1)
        const first = headerRow + 2, last = headerRow + 81
        const res = await timedFetch(
          `${sheetUrl}/range(address='${L}${first}:${L}${last}')?$select=values,valueTypes,numberFormat,formulas`,
          { headers: { Authorization: `Bearer ${accessToken}` } })
        if (!res.ok) { out.push(`Deep check "${h}": ${await errorDetail(res)}`); continue }
        const j = await res.json() as { values: unknown[][]; valueTypes: unknown[][]; numberFormat: unknown[][]; formulas?: unknown[][] }
        const vt = new Map<string, number>(), fm = new Map<string, number>(), cls = new Map<string, number>()
        j.values.forEach((row, i) => {
          const v = row[0]
          const t = String(j.valueTypes?.[i]?.[0] ?? '?')
          vt.set(t, (vt.get(t) ?? 0) + 1)
          const f = String(j.numberFormat?.[i]?.[0] ?? '')
          fm.set(f, (fm.get(f) ?? 0) + 1)
          if (typeof v === 'string' && v !== '') {
            const c = v.startsWith('#') ? `error-like "${v.slice(0, 12)}"`
              : /^\d{1,4}[\/\-.]\d{1,2}[\/\-.]\d{1,4}/.test(v) ? 'date-like text'
              : /^\d+(\.\d+)?$/.test(v) ? 'numeric text'
              : /^[A-Za-z]/.test(v) ? 'starts with letter' : 'other text'
            cls.set(c, (cls.get(c) ?? 0) + 1)
          }
        })
        const fmt = (m: Map<string, number>) => Array.from(m.entries()).sort((a, b) => b[1] - a[1]).slice(0, 5).map(([k, n]) => `${k} x${n}`).join(', ') || '(none)'
        out.push(`Deep check "${h}" (${j.values.length} rows): Excel valueTypes: ${fmt(vt)} · formats: ${fmt(fm)} · text kinds: ${fmt(cls)}`)
        // Formula SHAPE only: how many cells are formulas, which functions they
        // call, and whether they point at another workbook ([..]) or sheet (!).
        // Function names only — no references, values or text are printed.
        const fcells = (j.formulas ?? []).map(r => r[0]).filter((f): f is string => typeof f === 'string' && f.startsWith('='))
        if (fcells.length || (j.formulas ?? []).length) {
          const fn = new Map<string, number>()
          fcells.forEach(f => new Set(Array.from(f.matchAll(/([A-Za-z_][A-Za-z0-9_.]*)\(/g)).map(m => m[1].toUpperCase())).forEach(n => fn.set(n, (fn.get(n) ?? 0) + 1)))
          out.push(`  formulas in this slice: ${fcells.length} of ${j.values.length} cells · functions used: ${fmt(fn)} · point at another workbook ([..]): ${fcells.filter(f => /\[[^\]]+\]/.test(f) && !/\[#/.test(f)).length} · cross-sheet refs (!): ${fcells.filter(f => f.includes('!')).length} · longest formula: ${fcells.reduce((m, f) => Math.max(m, f.length), 0)} chars`)
        }
      }
    }
  } catch (err) {
    out.push(`Deep check failed: ${err instanceof Error ? err.message : 'unknown error'}`)
  }
  return out
}
