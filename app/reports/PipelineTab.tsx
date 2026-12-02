'use client'

import { useEffect, useMemo, useRef, useState } from 'react'
import { useIsAuthenticated } from '@azure/msal-react'
import { useSharePointFile } from '../components/SharePointDataProvider'
import MicrosoftLogin from '../components/MicrosoftLogin'
import SharePointSourceLine from '../components/SharePointSourceLine'
import {
  computeCxPipeline, loadCxPlan, saveCxPlan, monthLabel,
  CxSeries, CxPlan, EMPTY_PLAN,
} from '../lib/cxPipeline'
import { renderPipelineImage } from '../lib/cxPipelineImage'
import { EmailSettings, DEFAULT_EMAIL, loadEmailSettings, applyEmailRouting } from '../lib/settings'

// Same colors as the deck's charts so the page reads like the slides.
const COLORS = { plan: '#A6A6A6', forecast: '#124191', actual: '#70AD47' }
// "All forecasted" is one orange bar, stacked in four shades by readiness.
const ORANGE = {
  qualified: '#E8590C',   // has NTP + material (the same HOPs as the blue bar) — vivid orange
  noMaterial: '#FF9F1C',  // has NTP, waiting on material — bright orange
  noNtp: '#FFC857',       // has material, waiting on NTP — sunny gold
  neither: '#FFE9C7',     // waiting on both — soft cream (outlined so it never disappears)
}
const ORANGE_EDGE = '#F59E0B'

const EMPTY_ROWS: unknown[][] = []

type PlanKey = 'starts' | 'complete'
type SaveState = 'idle' | 'saving' | 'saved' | 'error'

function niceMax(v: number): number {
  if (v <= 5) return 5
  return Math.ceil(v / 5) * 5
}

function CxChart({ title, series, plan }: { title: string; series: CxSeries; plan: Record<string, number> }) {
  const W = 1000, H = 380
  const m = { top: 30, right: 16, bottom: 78, left: 38 }
  const plotW = W - m.left - m.right
  const plotH = H - m.top - m.bottom
  const planVals = series.labels.map(l => plan[l] ?? 0)
  const yMax = niceMax(Math.max(1, ...planVals, ...series.allForecast, ...series.forecast, ...series.actual))
  const ticks: number[] = []
  const step = yMax <= 10 ? 1 : 5
  for (let t = 0; t <= yMax; t += step) ticks.push(t)
  const groupW = plotW / series.labels.length
  const barW = Math.min(20, (groupW * 0.84) / 4)
  const y = (v: number) => m.top + plotH - (v / yMax) * plotH
  const base = m.top + plotH
  const barX = (i: number, idx: number) => m.left + i * groupW + (groupW - barW * 4) / 2 + idx * barW

  const simpleBars = (vals: number[], idx: number, color: string, name: string) =>
    vals.map((v, i) => {
      if (!v || v <= 0) return null
      const x = barX(i, idx)
      return (
        <g key={`${name}-${i}`}>
          <rect x={x} y={y(v)} width={barW} height={Math.max(0, base - y(v))} fill={color}>
            <title>{`${series.labels[i]} · ${name}: ${v}`}</title>
          </rect>
          <text x={x + barW / 2} y={y(v) - 4} textAnchor="middle" fontSize="11" fill="#111827">{v}</text>
        </g>
      )
    })

  // The orange "All forecasted" bar: one bar, stacked bottom-to-top as
  // qualified / waiting on material / waiting on NTP / waiting on both.
  const allBars = series.allForecast.map((total, i) => {
    if (!total || total <= 0) return null
    const x = barX(i, 1)
    const parts: [number, string, string][] = [
      [series.forecast[i], ORANGE.qualified, 'Qualified (NTP + material)'],
      [series.missingMaterial[i], ORANGE.noMaterial, 'Waiting on material'],
      [series.missingNtp[i], ORANGE.noNtp, 'Waiting on NTP'],
      [series.missingBoth[i], ORANGE.neither, 'Waiting on NTP + material'],
    ]
    let acc = 0
    return (
      <g key={`all-${i}`}>
        {parts.map(([v, color, name]) => {
          if (!v || v <= 0) return null
          const top = y(acc + v)
          const h = y(acc) - top
          acc += v
          return (
            <g key={name}>
              <rect x={x} y={top} width={barW} height={Math.max(0, h)} fill={color}
                stroke={color === ORANGE.neither ? ORANGE_EDGE : '#FFFFFF'} strokeWidth={color === ORANGE.neither ? 1 : 1.5}>
                <title>{`${series.labels[i]} · ${name}: ${v} (all forecasted: ${total})`}</title>
              </rect>
              {h >= 12 && (
                <text x={x + barW / 2} y={top + h / 2 + 3} textAnchor="middle" fontSize="9"
                  fill={color === ORANGE.qualified ? '#FFFFFF' : '#111827'}>{v}</text>
              )}
            </g>
          )
        })}
        <text x={x + barW / 2} y={y(total) - 4} textAnchor="middle" fontSize="11" fontWeight="bold" fill="#111827">{total}</text>
      </g>
    )
  })

  const legend: [string, string][] = [['Plan', COLORS.plan], ['All forecasted', ORANGE.noMaterial], ['Qualified forecasted', COLORS.forecast], ['Actual', COLORS.actual]]
  const stackKey: [string, string][] = [['NTP + material', ORANGE.qualified], ['Waiting on material', ORANGE.noMaterial], ['Waiting on NTP', ORANGE.noNtp], ['Waiting on both', ORANGE.neither]]

  return (
    <div className="rounded-xl bg-white p-4 shadow-lg">
      <h3 className="text-center text-sm font-bold" style={{ color: COLORS.forecast }}>{title}</h3>
      <svg data-cx-chart={title} viewBox={`0 0 ${W} ${H}`} className="w-full h-auto" role="img" aria-label={title}>
        <rect width={W} height={H} fill="#FFFFFF" />
        {ticks.map(t => (
          <g key={t}>
            <line x1={m.left} x2={W - m.right} y1={y(t)} y2={y(t)} stroke="#E5E7EB" />
            <text x={m.left - 6} y={y(t) + 4} textAnchor="end" fontSize="12" fill="#6B7280">{t}</text>
          </g>
        ))}
        {simpleBars(planVals, 0, COLORS.plan, 'Plan')}
        {allBars}
        {simpleBars(series.forecast, 2, COLORS.forecast, 'Qualified forecasted')}
        {simpleBars(series.actual, 3, COLORS.actual, 'Actual')}
        {series.labels.map((l, i) => (
          <text key={l} x={m.left + i * groupW + groupW / 2} y={base + 18} textAnchor="middle" fontSize="12" fill="#6B7280">
            {l.includes('+') ? l : l.replace(/^(\w{3})\/(\d\d)$/, '$2-$1')}
          </text>
        ))}
        <line x1={m.left} x2={W - m.right} y1={base} y2={base} stroke="#9CA3AF" />
        {legend.map(([name, color], i) => (
          <g key={name} transform={`translate(${W / 2 - 250 + i * 135}, ${H - 38})`}>
            <rect width="10" height="10" y="-9" fill={color} />
            <text x="15" fontSize="12" fill="#374151">{name}</text>
          </g>
        ))}
        <text x={W / 2 - 250} y={H - 12} fontSize="11" fill="#6B7280">All forecasted =</text>
        {stackKey.map(([name, color], i) => (
          <g key={name} transform={`translate(${W / 2 - 160 + i * 118}, ${H - 12})`}>
            <rect width="9" height="9" y="-8" fill={color} stroke={color === ORANGE.neither ? ORANGE_EDGE : 'none'} />
            <text x="13" fontSize="11" fill="#6B7280">{name}</text>
          </g>
        ))}
      </svg>
    </div>
  )
}

function PlanEditor({
  title, series, values, onChange, onCommit,
}: {
  title: string
  series: CxSeries
  values: Record<string, number>
  onChange: (label: string, v: string) => void
  onCommit: () => void
}) {
  return (
    <div className="rounded-xl border border-gray-700 bg-gray-900 p-4">
      <p className="text-sm font-semibold text-gray-200 mb-3">{title} — Plan (type a number, it saves when you click away)</p>
      <div className="grid grid-cols-3 sm:grid-cols-5 lg:grid-cols-8 gap-2">
        {series.labels.map(l => (
          <label key={l} className="flex flex-col text-[11px] text-gray-400">
            {l}
            <input
              type="number" min={0} inputMode="numeric"
              value={values[l] ?? ''}
              onChange={e => onChange(l, e.target.value)}
              onBlur={onCommit}
              onKeyDown={e => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur() }}
              className="mt-1 rounded-md border border-gray-600 bg-gray-800 px-2 py-1 text-sm text-white focus:border-blue-500 focus:outline-none"
            />
          </label>
        ))}
      </div>
    </div>
  )
}

export default function PipelineTab() {
  const isAuthenticated = useIsAuthenticated()
  const trackerFile = useSharePointFile('tracker')
  const rows = trackerFile.rows ?? EMPTY_ROWS
  const data = useMemo(() => (rows.length ? computeCxPipeline(rows) : null), [rows])

  const [plan, setPlan] = useState<CxPlan>(EMPTY_PLAN)
  const [planLoaded, setPlanLoaded] = useState(false)
  const [saveState, setSaveState] = useState<SaveState>('idle')
  const [emailSettings, setEmailSettings] = useState<EmailSettings>(DEFAULT_EMAIL)
  const [shareStatus, setShareStatus] = useState<string>('')
  const [sharing, setSharing] = useState(false)
  const chartsRef = useRef<HTMLDivElement>(null)
  const lastSaved = useRef<string>('')
  const planRef = useRef<CxPlan>(EMPTY_PLAN)
  useEffect(() => { planRef.current = plan }, [plan])

  useEffect(() => {
    let cancelled = false
    const load = async () => {
      const p = await loadCxPlan()
      if (cancelled) return
      lastSaved.current = JSON.stringify(p)
      setPlan(p)
      setPlanLoaded(true)
    }
    void load()
    return () => { cancelled = true }
  }, [])

  useEffect(() => { loadEmailSettings().then(setEmailSettings) }, [])

  const setPlanValue = (key: PlanKey, label: string, raw: string) => {
    setPlan(prev => {
      const next = { ...prev, [key]: { ...prev[key] } }
      if (raw === '') delete next[key][label]
      else {
        const n = parseInt(raw, 10)
        if (Number.isFinite(n) && n >= 0) next[key][label] = n
      }
      return next
    })
  }

  const commitPlan = async () => {
    const snapshot = JSON.stringify(planRef.current)
    if (snapshot === lastSaved.current) return
    setSaveState('saving')
    const ok = await saveCxPlan(planRef.current)
    if (ok) { lastSaved.current = snapshot; setSaveState('saved') } else setSaveState('error')
  }

  if (!isAuthenticated) {
    return (
      <div className="bg-gray-900 rounded-xl border border-gray-700 p-6 mb-8 text-center">
        <p className="text-gray-400 mb-3">Sign in with your Nokia account to load the tracker from SharePoint.</p>
        <div className="flex justify-center"><MicrosoftLogin /></div>
      </div>
    )
  }

  // Callout lines under each chart, same wording as the slide: last month's
  // actuals, this month's plan / qualified / actual, and the running total.
  const now = new Date()
  const thisKey = monthLabel(now.getMonth() + 1, now.getFullYear())
  const prev = new Date(now.getFullYear(), now.getMonth() - 1, 1)
  const prevKey = monthLabel(prev.getMonth() + 1, prev.getFullYear())
  const monthName = (d: Date) => d.toLocaleString('en-US', { month: 'short' }) + '.'
  const sum = (arr: number[]) => arr.reduce((a, b) => a + b, 0)

  // Everything the callout, the totals tiles, the picture and the email text
  // say comes from this one place, so they can never disagree.
  const info = (kind: PlanKey) => {
    if (!data) return null
    const s = kind === 'starts' ? data.starts : data.completes
    const verb = kind === 'starts' ? 'started' : 'completed'
    const at = (arr: number[], key: string) => {
      const i = s.labels.indexOf(key)
      return i >= 0 ? arr[i] : 0
    }
    const done = kind === 'starts' ? data.startedHops : data.completedHops
    const totals = {
      plan: sum(s.labels.map(l => plan[kind][l] ?? 0)),
      allForecast: sum(s.allForecast),
      forecast: sum(s.forecast),
      actual: sum(s.actual),
    }
    const allNow = at(s.allForecast, thisKey)
    const qualNow = at(s.forecast, thisKey)
    const waiting = { material: at(s.missingMaterial, thisKey), ntp: at(s.missingNtp, thisKey), both: at(s.missingBoth, thisKey) }
    const lines = [
      `${monthName(prev)} – ${at(s.actual, prevKey)} HOPs ${verb}`,
      `${monthName(now)} – ${plan[kind][thisKey] ?? 0} planned, ${allNow} forecasted (${qualNow} qualified), ${at(s.actual, thisKey)} ${verb}`,
    ]
    if (allNow - qualNow > 0) {
      lines.push(`${monthName(now)} not yet qualified – ${waiting.material} waiting on material · ${waiting.ntp} waiting on NTP · ${waiting.both} waiting on both`)
    }
    return {
      headline: `Monthly construction ${kind === 'starts' ? 'start' : 'completion'} activity — qualified = NTP issued and materials received.`,
      lines,
      totalLead: `Total Cx ${kind === 'starts' ? 'Started' : 'Complete'}:`,
      totalBold: `${done} of ${data.totalHops} HOPs, ${data.totalHops - done} remaining`,
      totals,
      totalsLine: `All months — Plan ${totals.plan} · All forecasted ${totals.allForecast} · Qualified forecasted ${totals.forecast} · Actual ${totals.actual}`,
    }
  }

  const totalsTiles = (kind: PlanKey) => {
    const t = info(kind)?.totals
    if (!t) return null
    const tiles: [string, number, string][] = [
      ['Plan total', t.plan, '#D1D5DB'],
      ['All forecasted total', t.allForecast, '#FB923C'],
      ['Qualified forecasted total', t.forecast, '#60A5FA'],
      ['Actual total', t.actual, COLORS.actual],
    ]
    return (
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        {tiles.map(([label, v, color]) => (
          <div key={label} className="rounded-xl border border-gray-700 bg-gray-900 p-3 text-center">
            <div className="text-2xl font-bold" style={{ color }}>{v}</div>
            <div className="text-xs font-semibold text-gray-300 mt-0.5">{label}</div>
            <div className="text-[11px] text-gray-500">all months on the chart</div>
          </div>
        ))}
      </div>
    )
  }

  const callout = (kind: PlanKey) => {
    const c = info(kind)
    if (!c) return null
    return (
      <div className="rounded-xl border-l-4 bg-white p-4 text-sm text-gray-800 shadow-lg" style={{ borderColor: '#00A0B0' }}>
        <p className="font-bold mb-2" style={{ color: '#4472C4' }}>{c.headline}</p>
        <ul className="space-y-1 list-disc pl-5">
          {c.lines.map(l => <li key={l}>{l}</li>)}
          <li>{c.totalLead} <b><i>{c.totalBold}</i></b></li>
        </ul>
      </div>
    )
  }

  const dateStr = now.toLocaleDateString('en-US')

  const makePicture = async (): Promise<Blob | null> => {
    const root = chartsRef.current
    const starts = info('starts'); const comps = info('complete')
    if (!root || !starts || !comps) return null
    const svgs = Array.from(root.querySelectorAll('svg[data-cx-chart]')) as SVGSVGElement[]
    const byTitle = (t: string) => svgs.find(x => x.getAttribute('data-cx-chart') === t)
    const a = byTitle('Cx Starts'); const b = byTitle('Cx Completes')
    if (!a || !b) return null
    const sec = (title: string, svg: SVGSVGElement, c: NonNullable<typeof starts>) => ({
      title, svg, headline: c.headline,
      lines: [...c.lines, `${c.totalLead} ${c.totalBold}`],
      totalsLine: c.totalsLine,
    })
    return renderPipelineImage(`Construction Pipeline — ${dateStr}`, [sec('Cx Starts', a, starts), sec('Cx Completes', b, comps)])
  }

  const downloadPicture = async () => {
    setShareStatus('')
    try {
      const blob = await makePicture()
      if (!blob) { setShareStatus('⚠ Charts are not ready yet.'); return }
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `Construction_Pipeline_${now.getMonth() + 1}-${now.getDate()}-${now.getFullYear()}.png`
      a.click()
      setTimeout(() => URL.revokeObjectURL(url), 5000)
      setShareStatus('✓ Picture downloaded.')
    } catch {
      setShareStatus('⚠ Could not make the picture.')
    }
  }

  // One click: put the charts on the clipboard as a picture AND open a draft in
  // the person's mail app (To/CC from Settings → Email Routing → "Construction
  // Pipeline Charts"). A link can't carry an attachment, so the draft starts
  // with a line saying to press Ctrl+V. Counts only — nothing leaves the
  // browser except into the person's own clipboard and mail app.
  const emailCharts = () => {
    const starts = info('starts'); const comps = info('complete')
    if (!starts || !comps) return
    setSharing(true); setShareStatus('')
    const { to, cc } = applyEmailRouting(emailSettings.routing, 'pipelineChartsEmail', [], [])

    const section = (name: string, c: NonNullable<typeof starts>) =>
      `${name} — all months: Plan ${c.totals.plan} | All forecasted ${c.totals.allForecast} | Qualified forecasted ${c.totals.forecast} | Actual ${c.totals.actual}\n` +
      [...c.lines, `${c.totalLead} ${c.totalBold}`].map(l => `  • ${l}`).join('\n')
    const body =
      '[Press Ctrl+V here to paste the charts, then delete this line]\n\n' +
      `Construction Pipeline — ${dateStr}\n\n` +
      `${section('Cx Starts', starts)}\n\n${section('Cx Completes', comps)}\n`
    const subject = `Viaero MW Program — Construction Pipeline (Cx Starts & Completes) — ${dateStr}`
    const url = `mailto:${to}?cc=${encodeURIComponent(cc)}&subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`

    // Start the picture + clipboard copy first, then open the draft, all inside
    // this click so the browser still treats it as a user action.
    let copyPromise: Promise<void> | null = null
    try {
      const blobPromise = makePicture().then(b => { if (!b) throw new Error('not ready'); return b })
      if (typeof ClipboardItem !== 'undefined' && navigator.clipboard?.write) {
        copyPromise = navigator.clipboard.write([new ClipboardItem({ 'image/png': blobPromise })])
      }
    } catch {
      copyPromise = null
    }
    window.open(url)

    if (!copyPromise) {
      setSharing(false)
      setShareStatus('⚠ Your browser would not copy the picture — use "Download picture" and attach it to the draft.')
      return
    }
    copyPromise
      .then(() => setShareStatus(`✓ Charts copied. In the draft, click the body and press Ctrl+V.${to ? '' : ' (No recipient set yet — add one in Settings → Email Routing.)'}`))
      .catch(() => setShareStatus('⚠ Could not copy the picture — use "Download picture" and attach it to the draft.'))
      .finally(() => setSharing(false))
  }

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div>
          <p className="text-sm font-semibold text-gray-400 mb-2">TRACKER (LIVE)</p>
          <SharePointSourceLine fileKey="tracker" />
        </div>
        <div className="md:col-span-2 text-sm text-gray-400 self-end">
          These charts rebuild from the tracker every time it loads or refreshes — update your forecasts in the tracker,
          click Refresh from SharePoint, and the bars move. Orange = everything forecasted for the month, stacked by what each HOP
          is still waiting on; blue = only the qualified HOPs (NTP and materials both in hand); green = actuals for every HOP.
        </div>
      </div>

      {!data ? (
        <div className="rounded-xl border border-gray-700 bg-gray-900 p-6 text-center text-gray-400">
          {trackerFile.loading ? 'Loading the tracker from SharePoint…' : 'No tracker data loaded yet — click Refresh from SharePoint.'}
        </div>
      ) : (
        <>
          <div className="flex items-center gap-3 flex-wrap">
            <button type="button" onClick={emailCharts} disabled={sharing}
              className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-500 disabled:opacity-60">
              ✉️ Email charts to my manager
            </button>
            <button type="button" onClick={downloadPicture}
              className="rounded-lg bg-gray-800 px-4 py-2 text-sm font-semibold text-gray-200 hover:bg-gray-700">
              ⬇ Download picture
            </button>
            {shareStatus && <span className="text-xs text-gray-300">{shareStatus}</span>}
          </div>

          <div ref={chartsRef} className="space-y-6">
            <CxChart title="Cx Starts" series={data.starts} plan={plan.starts} />
            {totalsTiles('starts')}
            {callout('starts')}
            <CxChart title="Cx Completes" series={data.completes} plan={plan.complete} />
            {totalsTiles('complete')}
            {callout('complete')}
          </div>

          <div className="flex items-center justify-between gap-3 flex-wrap">
            <h3 className="text-lg font-bold">Plan numbers</h3>
            <span className="text-xs text-gray-400">
              {!planLoaded ? 'Loading saved plan…'
                : saveState === 'saving' ? 'Saving…'
                : saveState === 'saved' ? '✓ Saved'
                : saveState === 'error' ? '⚠ Could not save — try again'
                : 'Saved plan loaded'}
            </span>
          </div>
          <PlanEditor title="Cx Starts" series={data.starts} values={plan.starts}
            onChange={(l, v) => setPlanValue('starts', l, v)} onCommit={commitPlan} />
          <PlanEditor title="Cx Completes" series={data.completes} values={plan.complete}
            onChange={(l, v) => setPlanValue('complete', l, v)} onCommit={commitPlan} />
        </>
      )}
    </div>
  )
}
