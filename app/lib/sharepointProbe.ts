// Diagnostic only (used by /sharepoint-test): tries each way of reading one
// SharePoint file and reports ONLY the HTTP status and Graph's error code /
// message for each — never any file contents or cell values. Built to answer
// "which step is being refused with a 401, and would the Excel API get through
// where the file download doesn't?" without changing how the real app loads.
import {
  FILES, GRAPH_BASE, resolveSiteId, type SharePointFileKey, type FetchControl,
} from './sharepoint'

export interface ProbeStep {
  name: string
  ok: boolean
  status: number | null // null = the request itself failed (network/CORS)
  detail: string
}

const control: FetchControl = { timeoutMs: 60_000 }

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
    const wb = `${GRAPH_BASE}/sites/${siteId}/drive/items/${itemId}/workbook`
    await guard('5. Excel API: list sheets', async () => {
      const res = await timedFetch(`${wb}/worksheets?$select=name`, auth)
      if (!res.ok) return { name: '5. Excel API: list sheets', ok: false, status: res.status, detail: await errorDetail(res) }
      const j = await res.json() as { value?: { name: string }[] }
      return { name: '5. Excel API: list sheets', ok: true, status: res.status, detail: `Sheets: ${(j.value ?? []).map(v => v.name).join(', ') || '(none)'}` }
    })
    await guard('6. Excel API: read a small range', async () => {
      const res = await timedFetch(`${wb}/worksheets('HOPs')/range(address='A1:C3')?$select=address`, auth)
      return {
        name: '6. Excel API: read a small range', ok: res.ok, status: res.status,
        detail: res.ok ? 'Range read OK (values not shown).' : await errorDetail(res),
      }
    })
  }
  return steps
}
