'use client'

import { useEffect, useState, useCallback } from 'react'
import Link from 'next/link'
import * as XLSX from 'xlsx'
import { useIsAuthenticated } from '@azure/msal-react'
import { saveTrackerSnapshot, loadTrackerSnapshot, getPreviousSnapshot, supabase } from './lib/supabase'
import { GrRow, GrSortOption, GR_SORT_OPTIONS, buildGrRowsFromSources, groupGrRows, sortGrRowsBy, fmtMoney, fmtMoneyShort } from './lib/grTracker'
import { ThresholdSettings, DEFAULT_THRESHOLDS, loadThresholdSettings, loadDisplaySettings, loadEmailSettings, EmailRouting } from './lib/settings'
import { parseDecomRows, parseTrackerHopsForDecom, findMissingDecom, MissingDecomSite, fmtDecomDate } from './lib/decom'
import { PendingUpdate, SOURCE_LABELS, SOURCE_BADGE_CLASSES, loadPendingUpdates, persistPendingUpdates } from './lib/pendingUpdates'
import { computeSpoStatus, SpoStatus } from './lib/spoStatus'
import { SpoBatchForHops } from './components/SpoBatchBar'
import { buildMaterialWatchEmailMailto, buildHopHardwarePoMap } from './lib/materialWatchEmail'
import { buildNtpUrgentEmailMailto } from './lib/ntpUrgentEmail'
import { buildVendorConflictEmailMailto } from './lib/vendorConflictEmail'
import { buildPendingCpoEmailMailto, buildHopServiceCpoMap } from './lib/pendingCpoEmail'
import {
  computeOverdue, cellFilled, combineNotes, maxDaysLate, overdueSummary, buildOverdueMilestonesEmail,
  type OverdueItem,
} from './lib/overdueMilestones'
import { openMailtoSafely } from './lib/openMailto'
import { useSharePointFile } from './components/SharePointDataProvider'
import MicrosoftLogin from './components/MicrosoftLogin'
import SharePointSourceLine from './components/SharePointSourceLine'
import { FILES } from './lib/sharepoint'

// Display name for the tracker box — derived from the SharePoint path
// (the real source now) rather than whatever a past manual upload was
// named, since a user can rename the file they drag in but the live
// SharePoint source never changes.
const TRACKER_FILENAME = FILES.tracker.path.split('/').pop() ?? 'Tracker'

// Decom isn't its own page (it lives inside Reports' Decom section and
// GC Call View's Decom tab), so it isn't listed as a separate nav card here
// — a dedicated "Decom" link would either duplicate Reports or 404.
const navItems = [
  { label: "Customer Slide Deck", href: "/deck-builder-v2", emoji: "🃏" },
  { label: "Map", href: "/map", emoji: "🗺️" },
  { label: "SPO Requests", href: "/spo-request", emoji: "📨" },
  { label: "GC Call View", href: "/gc-call", emoji: "🏗️" },
  { label: "CM Call View", href: "/cm-view", emoji: "👷" },
  { label: "GR Tracker", href: "/gr-tracker", emoji: "💰" },
  { label: "GC Clean-Up", href: "/gc-cleanup", emoji: "🧹" },
  { label: "Schedule Optimizer", href: "/schedule", emoji: "📅" },
  { label: "NTP Tracker", href: "/ntp-tracker", emoji: "⏱️" },
  { label: "Reports", href: "/reports", emoji: "📋" },
  { label: "Tracker", href: "/tracker", emoji: "🔭" },
  { label: "Settings", href: "/settings", emoji: "⚙️" },
];

const stats = [
  { label: "Active Decks", value: "12", delta: "+8%" },
  { label: "Open Actions", value: "34", delta: "-4%" },
  { label: "NTPs Pending", value: "7", delta: "+14%" },
  { label: "SCOP Invoices", value: "18", delta: "+22%" },
];

// Data-quality check: flags any column whose "percent of DON 444 rows with a
// value" craters between the previous snapshot and this one. Built for
// formula-driven lookup columns (NTP A, NTP Action Owner, NTP is waiting on)
// that pull from another tracker — their value is whatever was cached in the
// file when it was last saved, not a live recalculation, so a file saved
// before Excel resolved those links comes through mostly blank even though
// the same file looks fine the moment you open it in Excel. Generic over
// every column (not hardcoded to those three) so it also catches this
// happening to some other lookup-driven column later. Pure function of its
// two row arrays — no component state — so it lives at module scope.
const POPULATION_DROP_MIN_PREV_PCT = 0.3  // ignore columns that were already sparse — nothing to regress from
const POPULATION_DROP_MIN_DELTA = 0.4     // only flag a real collapse, not normal week-to-week variation
function detectColumnPopulationDrops(newRows: unknown[][], oldRows: unknown[][]): { column: string; prevPct: number; currentPct: number }[] {
  const getHeaderInfo = (rows: unknown[][]): { headers: string[]; index: number } => {
    for (let i = 0; i < 10; i++) {
      if ((rows[i] as unknown[])?.some(c => String(c).trim() === 'HOP')) return { headers: (rows[i] as unknown[]).map(h => String(h).trim()), index: i }
    }
    return { headers: [], index: -1 }
  }

  const populationRates = (rows: unknown[][]): Record<string, number> => {
    const { headers, index } = getHeaderInfo(rows)
    if (headers.length === 0) return {}
    const hopCol = headers.findIndex(h => h === 'HOP')
    const don444Col = headers.findIndex(h => h === 'DON 444')
    const dataRows: unknown[][] = []
    for (let i = index + 1; i < rows.length; i++) {
      const row = rows[i] as unknown[]
      if (!row) continue
      if (String(row[don444Col] ?? '').trim().toUpperCase() !== 'DON 444') continue
      const hop = String(row[hopCol] ?? '').trim()
      if (!hop || hop === 'undefined') continue
      dataRows.push(row)
    }
    const rates: Record<string, number> = {}
    if (dataRows.length === 0) return rates
    headers.forEach((h, i) => {
      if (!h) return
      const populated = dataRows.filter(r => r[i] !== null && r[i] !== undefined && String(r[i]).trim() !== '').length
      rates[h] = populated / dataRows.length
    })
    return rates
  }

  const currentRates = populationRates(newRows)
  const prevRates = populationRates(oldRows)
  const drops: { column: string; prevPct: number; currentPct: number }[] = []
  Object.entries(prevRates).forEach(([column, prevPct]) => {
    const currentPct = currentRates[column] ?? 0
    if (prevPct >= POPULATION_DROP_MIN_PREV_PCT && prevPct - currentPct >= POPULATION_DROP_MIN_DELTA) {
      drops.push({ column, prevPct, currentPct })
    }
  })
  return drops.sort((a, b) => (b.prevPct - b.currentPct) - (a.prevPct - a.currentPct))
}

function WeatherWidget() {
  const [weather, setWeather] = useState<{
    time: string
    temp: number
    condition: string
    wind: number
    windDir: number
    precip: number
    hourly: { time: string; temp: number; condition: string; precip: number; wind: number }[]
  } | null>(null)

  const getWindDir = (deg: number) => {
    const dirs = ['N','NE','E','SE','S','SW','W','NW']
    return dirs[Math.round(deg / 45) % 8]
  }

  useEffect(() => {
    const fetchWeather = async () => {
      try {
        // Kearny, NJ 07032
        const res = await fetch(
          'https://api.open-meteo.com/v1/forecast?latitude=40.7684&longitude=-74.1454&current=temperature_2m,weathercode,windspeed_10m,winddirection_10m,precipitation&hourly=temperature_2m,weathercode,precipitation_probability,windspeed_10m&temperature_unit=fahrenheit&timezone=America%2FNew_York&forecast_days=1'
        )
        const data = await res.json()
        const now = new Date()
        const currentHour = now.getHours()

        const getCondition = (code: number) => {
          if (code === 0) return '☀️ Clear'
          if (code <= 3) return '⛅ Partly Cloudy'
          if (code <= 49) return '🌫️ Foggy'
          if (code <= 69) return '🌧️ Rain'
          if (code <= 79) return '🌨️ Snow'
          if (code <= 99) return '⛈️ Thunderstorm'
          return '🌤️ Mixed'
        }

        const hourly = data.hourly.time
          .slice(currentHour, currentHour + 6)
          .map((t: string, i: number) => ({
            time: new Date(t).toLocaleTimeString('en-US', { hour: 'numeric', hour12: true }),
            temp: Math.round(data.hourly.temperature_2m[currentHour + i]),
            condition: getCondition(data.hourly.weathercode[currentHour + i]),
            precip: data.hourly.precipitation_probability[currentHour + i] ?? 0,
            wind: Math.round(data.hourly.windspeed_10m[currentHour + i] ?? 0)
          }))

        setWeather({
          time: now.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit', hour12: true }),
          temp: Math.round(data.current.temperature_2m),
          condition: getCondition(data.current.weathercode),
          wind: Math.round(data.current.windspeed_10m ?? 0),
          windDir: data.current.winddirection_10m ?? 0,
          precip: data.current.precipitation ?? 0,
          hourly
        })
      } catch (e) {
        console.error('Weather fetch failed', e)
      }
    }
    fetchWeather()
    const interval = setInterval(fetchWeather, 300000)
    return () => clearInterval(interval)
  }, [])

  if (!weather) return <p className="text-gray-400 text-sm">Loading weather...</p>

  return (
    <div className="flex flex-col gap-2">
      <div className="flex items-center gap-4 flex-wrap">
        <span className="text-gray-300 text-sm font-semibold">{weather.time}</span>
        <span className="text-white text-lg font-bold">{weather.temp}°F</span>
        <span className="text-gray-300 text-sm">{weather.condition}</span>
        <span className="text-gray-400 text-sm">💨 {weather.wind} mph {getWindDir(weather.windDir)}</span>
        <span className="text-gray-400 text-sm">🌧️ {weather.precip} mm</span>
        <span className="text-gray-500 text-xs">Kearny, NJ 07032</span>
      </div>
      <div className="flex gap-4 flex-wrap">
        {weather.hourly.map((h, i) => (
          <div key={i} className="text-center bg-gray-800 rounded-lg px-3 py-2">
            <p className="text-gray-500 text-xs">{h.time}</p>
            <p className="text-white text-sm font-semibold">{h.temp}°F</p>
            <p className="text-gray-400 text-xs">{h.condition.split(' ')[0]}</p>
            <p className="text-blue-400 text-xs">💧 {h.precip}%</p>
            <p className="text-gray-400 text-xs">💨 {h.wind} mph</p>
          </div>
        ))}
      </div>
    </div>
  )
}

// Inline microwave-dish icon — two parabolic dishes facing each other with a
// lightning bolt between them, matching the Nebraska widget's compact 40x20 spec.
function MicrowaveDishIcon() {
  return (
    <svg width="84" height="42" viewBox="0 0 40 20" fill="none" xmlns="http://www.w3.org/2000/svg">
      {/* Left dish — concave arc opening right, on a small stand */}
      <path d="M5 2 Q15 10 5 18" stroke="#124191" strokeWidth="1.75" fill="none" strokeLinecap="round" />
      <line x1="5" y1="18" x2="7" y2="20" stroke="#124191" strokeWidth="1.5" strokeLinecap="round" />
      {/* Right dish — mirrored, concave arc opening left, on a small stand */}
      <path d="M35 2 Q25 10 35 18" stroke="#124191" strokeWidth="1.75" fill="none" strokeLinecap="round" />
      <line x1="35" y1="18" x2="33" y2="20" stroke="#124191" strokeWidth="1.5" strokeLinecap="round" />
      {/* Lightning bolt between the dishes */}
      <path d="M21 2 L17 10 L20 10 L18.5 18 L23.5 9 L20.5 9 Z" fill="#00A0B0" />
    </svg>
  )
}

const NEBRASKA_DEADLINE = new Date(2026, 10, 8) // November 8, 2026

function daysUntilNebraskaDeadline(): number {
  const today = new Date()
  today.setHours(0, 0, 0, 0)
  const target = new Date(NEBRASKA_DEADLINE)
  target.setHours(0, 0, 0, 0)
  return Math.round((target.getTime() - today.getTime()) / (1000 * 60 * 60 * 24))
}

function nebraskaDeadlineColor(daysRemaining: number): string {
  if (daysRemaining > 60) return '#27AE60'
  if (daysRemaining >= 30) return '#E67E22'
  return '#C0392B'
}

// MS16 Implementation Ends A is stored as a formatted "M/D/YYYY" string (or
// '') on hopDetails — same "blank or year < 2025" validity check used
// elsewhere in this file for NTP dates, applied here to MS16A.
function hasValidMs16a(ms16a: string): boolean {
  if (!ms16a) return false
  const d = new Date(ms16a)
  return !isNaN(d.getTime()) && d.getFullYear() >= 2025
}

// A Nebraska HOP has an "NE-" site token: the HOP name starts with it, or it
// follows a "-" (e.g. CO-BUCHANAN-NE-SIDNEY). A plain substring match also
// caught names like CO-BETHUNE-… and CO-BOONE-…, so match the token instead.
const NEBRASKA_HOP_PATTERN = /(^|-)NE-/i

// Shared row shape for hopDetails — named at module scope (rather than
// inferred inline inside Home, as before) so NebraskaWidget can be typed
// against the same shape the dashboard's own HOP-list modal renders, instead
// of the narrower { hop, ms16a } slice it used to take. The modal table
// already has FC Start / FC End columns (ms15f / ms16f) — reusing it here is
// what makes "click the widget, see FC Start + Forecasted Completion" free.
interface HopDetail {
  hop: string, pathId: string, gc: string, nokiaPm: string,
  ms15f: string, ms15a: string, ms16f: string, ms16a: string,
  hasNtp: boolean, ntpWaitingOn: string,
  hasMat: boolean, hasSpo: boolean, hasCpo: boolean, hasSpoRequest: boolean,
  daysOut: number | null, daysElapsed: number | null,
  inProgress: boolean, complete: boolean, over18d: boolean,
  startingThisWeek: boolean, ntpUrgent: boolean,
  needsSpoRequest: boolean, spoRequested: boolean, pendingCpo: boolean,
  materialWatch: boolean, vendorConflict: boolean,
  // Which vendor(s) and date(s) caused vendorConflict — blank when there's
  // no conflict. Dashboard → Vendor Conflicts tile's email needs the real
  // detail, not just the yes/no flag.
  vendorConflictDetail: string,
  currentMonthFc: boolean, currentMonthAct: boolean,
  currentMonthFcStart: boolean, currentMonthActStart: boolean,
  // Milestones Overdue tile: the site CM, the tracker's CX Notes (both site
  // rows combined) and every milestone that is past its date without an actual.
  cm: string, notes: string, overdue: OverdueItem[],
}

// Clicking the widget opens the same "sites" modal every other dashboard tile
// uses (title + HOP table with FC Start/FC End/AC Start/AC End/NTP/Mat/SPO
// columns) — onOpenModal is Home's setModalTitle/setModalHops/setShowModal
// trio, called directly (not through openModal) so the list stays unfiltered
// by pmFilter, matching what the widget itself counts.
function NebraskaWidget({ hopDetails, onOpenModal }: {
  hopDetails: HopDetail[]
  onOpenModal: (title: string, hops: HopDetail[]) => void
}) {
  const neHops = hopDetails.filter(h => NEBRASKA_HOP_PATTERN.test(h.hop))
  const total = neHops.length
  const remainingHops = neHops.filter(h => !hasValidMs16a(h.ms16a))
  const remaining = remainingHops.length
  const complete = total - remaining
  const progress = total > 0 ? Math.round((complete / total) * 100) : 0
  const daysRemaining = daysUntilNebraskaDeadline()
  // Every HOP done — a success state entirely independent of the days-until
  // urgency coloring below, which would otherwise still paint this red once
  // the deadline is inside 30 days even though there's nothing left to do.
  const isDone = total > 0 && remaining === 0
  const color = isDone ? '#27AE60' : nebraskaDeadlineColor(daysRemaining)
  const filledBars = Math.round(progress / 10)

  return (
    <div
      onClick={() => onOpenModal('Nebraska Deadline — Remaining HOPs (FC Start / FC End)', remainingHops)}
      title={isDone
        ? `Nebraska program complete${daysRemaining > 0 ? ` — beat the Nov 8, 2026 target by ${daysRemaining} day${daysRemaining === 1 ? '' : 's'}` : ''}`
        : 'Nebraska program deadline: Nov 8, 2026 — click for the remaining HOPs'}
      className={`flex items-center gap-4 rounded-xl border px-6 py-4 backdrop-blur-sm flex-shrink-0 cursor-pointer transition-colors ${
        isDone ? 'bg-emerald-950/30 hover:bg-emerald-950/50 nebraska-complete-glow' : 'bg-black/20 hover:bg-black/30'
      }`}
      style={{ borderColor: color }}
    >
      <MicrowaveDishIcon />
      <div className="leading-tight">
        <p className="text-sm font-bold uppercase tracking-wider" style={{ color }}>
          {isDone ? '✅ Nebraska — Complete' : 'Nebraska Deadline'}
        </p>
        <p className="text-sm text-zinc-400">
          {isDone
            ? (daysRemaining > 0 ? `Beat the Nov 8 target by ${daysRemaining} day${daysRemaining === 1 ? '' : 's'}` : 'Nov 8, 2026 target')
            : 'Nov 8, 2026'}
        </p>
        <p className="text-base font-mono tracking-tighter" style={{ color }}>
          {'█'.repeat(filledBars)}{'░'.repeat(10 - filledBars)} {progress}%
        </p>
        <p className="text-sm text-zinc-300">
          {isDone ? `🎉 All ${total} HOPs complete` : `${remaining} HOPs left · ${daysRemaining} days`}
        </p>
      </div>
    </div>
  )
}

// ─── Sites modal — the shared HOP-list popup every dashboard tile (KPI
// cards, focus items, the Nebraska widget) opens via setModalTitle/
// setModalHops/setShowModal. Each column header doubles as a sort toggle and
// carries its own filter control, for "quick isolated views" ad hoc per open
// — mirrors the Tracker grid's per-column filter/sort concept, just a
// lighter self-contained version scoped to this one popup instead of a
// saved-view system.
type ModalSortDir = 'asc' | 'desc'
type ModalColKind = 'text' | 'date' | 'bool' | 'spo' | 'number'

interface ModalCol {
  key: string
  label: string
  kind: ModalColKind
  get: (h: HopDetail) => string   // display text; also the text/date filter + sort source
  getBool?: (h: HopDetail) => boolean
}

const MODAL_COLUMNS: ModalCol[] = [
  { key: 'hop', label: 'HOP', kind: 'text', get: h => h.hop },
  { key: 'pathId', label: 'Path ID', kind: 'text', get: h => h.pathId },
  { key: 'gc', label: 'GC', kind: 'text', get: h => h.gc },
  { key: 'nokiaPm', label: 'Nokia PM', kind: 'text', get: h => h.nokiaPm },
  { key: 'ms15f', label: 'FC Start', kind: 'date', get: h => h.ms15f },
  { key: 'ms15a', label: 'AC Start', kind: 'date', get: h => h.ms15a },
  { key: 'ms16f', label: 'FC End', kind: 'date', get: h => h.ms16f },
  { key: 'ms16a', label: 'AC End', kind: 'date', get: h => h.ms16a },
  { key: 'hasNtp', label: 'NTP', kind: 'bool', get: h => (h.hasNtp ? 'Yes' : 'No'), getBool: h => h.hasNtp },
  { key: 'ntpWaitingOn', label: 'NTP Waiting On', kind: 'text', get: h => h.ntpWaitingOn },
  { key: 'hasMat', label: 'Mat', kind: 'bool', get: h => (h.hasMat ? 'Yes' : 'No'), getBool: h => h.hasMat },
  { key: 'spo', label: 'SPO', kind: 'spo', get: h => computeSpoStatus(h.hasSpo, h.hasCpo, h.hasSpoRequest).label },
]

// The Milestones Overdue tile's list adds four columns on the end — which
// milestone(s) are late, how late the worst one is, the site CM, and the
// tracker's CX Notes. Every other tile's list is unchanged.
const OVERDUE_TITLE = 'Milestones Overdue'
const OVERDUE_COLUMNS: ModalCol[] = [
  { key: 'cm', label: 'CM', kind: 'text', get: h => h.cm },
  { key: 'overdue', label: 'Overdue', kind: 'text', get: h => overdueSummary(h.overdue) },
  { key: 'daysLate', label: 'Days Late', kind: 'number', get: h => String(maxDaysLate(h.overdue)) },
  { key: 'notes', label: 'Notes', kind: 'text', get: h => h.notes },
]

function modalDateValue(text: string): number | null {
  if (!text) return null
  const t = new Date(text.trim()).getTime()
  return isNaN(t) ? null : t
}

// 0=pending CPO, 1=needs request, 2=requested, 3=issued — ordering for sort only.
const SPO_RANK: Record<SpoStatus, number> = { pending_cpo: 0, needs_request: 1, requested: 2, issued: 3 }
function modalSpoRank(h: HopDetail): number {
  return SPO_RANK[computeSpoStatus(h.hasSpo, h.hasCpo, h.hasSpoRequest).status]
}

function modalRowMatches(h: HopDetail, col: ModalCol, filterVal: string): boolean {
  if (!filterVal) return true
  if (col.kind === 'bool') return filterVal === 'yes' ? !!col.getBool?.(h) : !col.getBool?.(h)
  if (col.kind === 'spo') return computeSpoStatus(h.hasSpo, h.hasCpo, h.hasSpoRequest).status === filterVal
  return col.get(h).toLowerCase().includes(filterVal.toLowerCase())
}

function HopsModal({ title, hops, onClose, footer }: { title: string; hops: HopDetail[]; onClose: () => void; footer?: React.ReactNode }) {
  const isOverdue = title === OVERDUE_TITLE
  const columns = isOverdue ? [...MODAL_COLUMNS, ...OVERDUE_COLUMNS] : MODAL_COLUMNS
  const [filters, setFilters] = useState<Record<string, string>>({})
  // The overdue list opens worst-first; every other list opens unsorted.
  const [sortKey, setSortKey] = useState<string | null>(isOverdue ? 'daysLate' : null)
  const [sortDir, setSortDir] = useState<ModalSortDir>(isOverdue ? 'desc' : 'asc')

  const toggleSort = (key: string) => {
    if (sortKey !== key) { setSortKey(key); setSortDir('asc'); return }
    if (sortDir === 'asc') { setSortDir('desc'); return }
    setSortKey(null)
  }

  const activeFilterCount = Object.values(filters).filter(Boolean).length
  const clearAll = () => { setFilters({}); setSortKey(null) }

  const visible = columns.reduce((rows, col) => rows.filter(h => modalRowMatches(h, col, filters[col.key] || '')), hops)

  const sortCol = sortKey ? columns.find(c => c.key === sortKey) : null
  if (sortCol) {
    const dirMul = sortDir === 'asc' ? 1 : -1
    visible.sort((a, b) => {
      // Blank dates always sort to the end, independent of direction —
      // "no FC End yet" isn't meaningfully before or after any real date.
      if (sortCol.kind === 'date') {
        const da = modalDateValue(sortCol.get(a))
        const db = modalDateValue(sortCol.get(b))
        if (da === null && db === null) return 0
        if (da === null) return 1
        if (db === null) return -1
        return (da - db) * dirMul
      }
      let cmp: number
      if (sortCol.kind === 'bool') cmp = Number(sortCol.getBool?.(a)) - Number(sortCol.getBool?.(b))
      else if (sortCol.kind === 'spo') cmp = modalSpoRank(a) - modalSpoRank(b)
      else if (sortCol.kind === 'number') cmp = (parseFloat(sortCol.get(a)) || 0) - (parseFloat(sortCol.get(b)) || 0)
      else cmp = sortCol.get(a).localeCompare(sortCol.get(b))
      return cmp * dirMul
    })
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/70" onClick={onClose}>
      <div className="bg-gray-900 border border-gray-700 rounded-xl shadow-2xl w-full max-w-6xl max-h-[80vh] flex flex-col mx-4" onClick={e => e.stopPropagation()}>
        <div className="flex items-center justify-between px-6 py-4 border-b border-gray-700">
          <h2 className="text-white font-semibold text-lg">
            {title}{' '}
            <span className="text-gray-400 text-sm ml-2">
              ({visible.length === hops.length ? `${hops.length} sites` : `${visible.length} of ${hops.length} sites`})
            </span>
          </h2>
          <div className="flex items-center gap-3">
            {(activeFilterCount > 0 || sortKey) && (
              <button onClick={clearAll} className="text-gray-400 hover:text-white text-xs underline">✕ Clear filters/sort</button>
            )}
            <button onClick={onClose} className="text-gray-400 hover:text-white text-xl leading-none">&times;</button>
          </div>
        {footer && <div className="px-6 py-3 border-b border-gray-700">{footer}</div>}
        </div>
        <div className="overflow-auto flex-1">
          {hops.length === 0 ? (
            <p className="text-gray-500 text-center py-10">No sites match this filter.</p>
          ) : (
            <table className="w-full text-xs text-left">
              <thead className="sticky top-0 bg-gray-800 text-gray-400 z-10">
                <tr>
                  {columns.map(col => (
                    <th key={col.key} className="px-3 py-2 align-top font-normal">
                      <button onClick={() => toggleSort(col.key)}
                        className="flex items-center gap-1 font-semibold text-gray-300 hover:text-white whitespace-nowrap">
                        {col.label}
                        {sortKey === col.key && <span className="text-blue-400">{sortDir === 'asc' ? '▲' : '▼'}</span>}
                      </button>
                      <div className="mt-1">
                        {col.kind === 'bool' ? (
                          <select value={filters[col.key] || ''} onChange={e => setFilters(f => ({ ...f, [col.key]: e.target.value }))}
                            className="w-full bg-gray-900 border border-gray-700 rounded px-1 py-0.5 text-gray-300 text-xs focus:outline-none focus:border-blue-500">
                            <option value="">All</option>
                            <option value="yes">✓</option>
                            <option value="no">✗</option>
                          </select>
                        ) : col.kind === 'spo' ? (
                          <select value={filters[col.key] || ''} onChange={e => setFilters(f => ({ ...f, [col.key]: e.target.value }))}
                            className="w-full bg-gray-900 border border-gray-700 rounded px-1 py-0.5 text-gray-300 text-xs focus:outline-none focus:border-blue-500">
                            <option value="">All</option>
                            <option value="issued">✓ Issued</option>
                            <option value="requested">📨 Requested</option>
                            <option value="needs_request">⚡ Needs Request</option>
                            <option value="pending_cpo">✗ Pending CPO</option>
                          </select>
                        ) : (
                          <input value={filters[col.key] || ''} onChange={e => setFilters(f => ({ ...f, [col.key]: e.target.value }))}
                            placeholder="filter…"
                            className="w-full bg-gray-900 border border-gray-700 rounded px-1.5 py-0.5 text-gray-300 text-xs placeholder-gray-600 focus:outline-none focus:border-blue-500" />
                        )}
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {visible.length === 0 ? (
                  <tr><td colSpan={columns.length} className="px-3 py-10 text-center text-gray-500">No sites match the current filters.</td></tr>
                ) : visible.map((h, i) => (
                  <tr key={h.hop + i} className={i % 2 === 0 ? 'bg-gray-900' : 'bg-gray-850'}>
                    <td className="px-3 py-1.5 font-mono text-white">{h.hop}</td>
                    <td className="px-3 py-1.5 text-gray-400 whitespace-nowrap">{h.pathId || '—'}</td>
                    <td className="px-3 py-1.5 text-gray-300">{h.gc}</td>
                    <td className="px-3 py-1.5 text-gray-300">{h.nokiaPm}</td>
                    <td className="px-3 py-1.5 text-gray-400">{h.ms15f}</td>
                    <td className="px-3 py-1.5 text-blue-400">{h.ms15a}</td>
                    <td className="px-3 py-1.5 text-gray-400">{h.ms16f}</td>
                    <td className="px-3 py-1.5 text-teal-400">{h.ms16a}</td>
                    <td className="px-3 py-1.5">{h.hasNtp ? <span className="text-green-400">✓</span> : <span className="text-red-400">✗</span>}</td>
                    <td className="px-3 py-1.5 text-gray-400 max-w-[180px] truncate">{h.ntpWaitingOn}</td>
                    <td className="px-3 py-1.5">{h.hasMat ? <span className="text-green-400">✓</span> : <span className="text-red-400">✗</span>}</td>
                    <td className="px-3 py-1.5" title={computeSpoStatus(h.hasSpo, h.hasCpo, h.hasSpoRequest).label}>
                      {(() => {
                        const s = computeSpoStatus(h.hasSpo, h.hasCpo, h.hasSpoRequest).status
                        if (s === 'issued') return <span className="text-green-400">✓</span>
                        if (s === 'requested') return <span className="text-blue-400">📨</span>
                        if (s === 'needs_request') return <span className="text-yellow-400">CPO</span>
                        return <span className="text-red-400">✗</span>
                      })()}
                    </td>
                    {isOverdue && (
                      <>
                        <td className="px-3 py-1.5 text-gray-300 whitespace-nowrap">{h.cm || '—'}</td>
                        <td className="px-3 py-1.5 text-red-300">{overdueSummary(h.overdue)}</td>
                        <td className="px-3 py-1.5 text-red-400 font-semibold">{maxDaysLate(h.overdue)}d</td>
                        <td className="px-3 py-1.5 text-gray-400 max-w-[260px] truncate" title={h.notes}>{h.notes || '—'}</td>
                      </>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      </div>
    </div>
  )
}

// Material Watch tile's modal footer — one email to the material team
// confirming forecasted material dates for every site in the list. Same
// self-contained load-its-own-settings pattern as SpoBatchForHops.
function MaterialWatchEmailBar({ hops, trackerRawRows }: { hops: HopDetail[]; trackerRawRows: unknown[][] }) {
  const [routing, setRouting] = useState<Record<string, EmailRouting> | undefined>(undefined)
  const [ccList, setCcList] = useState<string[]>([])
  const [sending, setSending] = useState(false)

  useEffect(() => {
    loadEmailSettings().then(e => { setRouting(e.routing); setCcList(e.ccList) }).catch(() => {})
  }, [])

  const send = () => {
    setSending(true)
    try {
      const poMap = buildHopHardwarePoMap(trackerRawRows)
      const items = hops.map(h => ({
        hop: h.hop, gc: h.gc, pathId: h.pathId, ms15f: h.ms15f, daysOut: h.daysOut,
        hardwarePos: poMap.get(h.hop) ?? [],
      }))
      window.location.href = buildMaterialWatchEmailMailto(items, ccList, routing)
    } finally {
      setSending(false)
    }
  }

  return (
    <div className="flex items-center justify-between gap-3">
      <p className="text-xs text-gray-400">
        Drafts one email to the material team confirming forecasted material dates for these {hops.length} site{hops.length === 1 ? '' : 's'}.
      </p>
      <button onClick={send} disabled={hops.length === 0 || sending}
        className="bg-orange-700 hover:bg-orange-600 disabled:opacity-40 text-white text-sm font-semibold rounded px-4 py-2 whitespace-nowrap">
        {sending ? 'Opening…' : '✉️ Email Material Team'}
      </button>
    </div>
  )
}

// NTP Urgent tile's modal footer — one combined chase email for every HOP
// missing NTP within the urgent window, regardless of who owns the
// blocker (see app/lib/ntpUrgentEmail.ts for why this stays combined
// instead of reusing NTP Tracker's owner-split emails). Same
// self-contained pattern as MaterialWatchEmailBar.
function NtpUrgentEmailBar({ hops }: { hops: HopDetail[] }) {
  const [routing, setRouting] = useState<Record<string, EmailRouting> | undefined>(undefined)
  const [ccList, setCcList] = useState<string[]>([])
  const [sending, setSending] = useState(false)

  useEffect(() => {
    loadEmailSettings().then(e => { setRouting(e.routing); setCcList(e.ccList) }).catch(() => {})
  }, [])

  const send = () => {
    setSending(true)
    try {
      const items = hops.map(h => ({
        hop: h.hop, gc: h.gc, pathId: h.pathId, ms15f: h.ms15f, daysOut: h.daysOut,
        ntpWaitingOn: h.ntpWaitingOn,
      }))
      window.location.href = buildNtpUrgentEmailMailto(items, ccList, routing)
    } finally {
      setSending(false)
    }
  }

  return (
    <div className="flex items-center justify-between gap-3">
      <p className="text-xs text-gray-400">
        Drafts one combined email chasing NTP for these {hops.length} HOP{hops.length === 1 ? '' : 's'}.
      </p>
      <button onClick={send} disabled={hops.length === 0 || sending}
        className="bg-orange-700 hover:bg-orange-600 disabled:opacity-40 text-white text-sm font-semibold rounded px-4 py-2 whitespace-nowrap">
        {sending ? 'Opening…' : '✉️ Email NTP Chase'}
      </button>
    </div>
  )
}

// Vendor Conflicts tile's modal footer — flags the real vendor + date
// conflict per HOP (see vendorConflictDetail on HopDetail), not just the
// yes/no flag. Recipients aren't configured yet — see settings.ts's
// 'vendorConflictEmail' routing entry.
function VendorConflictEmailBar({ hops }: { hops: HopDetail[] }) {
  const [routing, setRouting] = useState<Record<string, EmailRouting> | undefined>(undefined)
  const [ccList, setCcList] = useState<string[]>([])
  const [sending, setSending] = useState(false)

  useEffect(() => {
    loadEmailSettings().then(e => { setRouting(e.routing); setCcList(e.ccList) }).catch(() => {})
  }, [])

  const send = () => {
    setSending(true)
    try {
      const items = hops.map(h => ({
        hop: h.hop, gc: h.gc, pathId: h.pathId, ms15f: h.ms15f, daysOut: h.daysOut,
        vendorConflictDetail: h.vendorConflictDetail,
      }))
      window.location.href = buildVendorConflictEmailMailto(items, ccList, routing)
    } finally {
      setSending(false)
    }
  }

  return (
    <div className="flex items-center justify-between gap-3">
      <p className="text-xs text-gray-400">
        Drafts one email flagging the vendor schedule conflict for these {hops.length} HOP{hops.length === 1 ? '' : 's'}.
      </p>
      <button onClick={send} disabled={hops.length === 0 || sending}
        className="bg-orange-700 hover:bg-orange-600 disabled:opacity-40 text-white text-sm font-semibold rounded px-4 py-2 whitespace-nowrap">
        {sending ? 'Opening…' : '✉️ Email Vendor Conflict'}
      </button>
    </div>
  )
}

// Milestones Overdue tile's modal footer — a count chip per milestone type plus
// one email to the CMs/team asking them to confirm actuals or give a new
// forecast. Long lists go through openMailtoSafely (full text on the clipboard,
// Ctrl+V into the draft) since a mail link can't carry a few dozen HOPs.
function OverdueMilestonesEmailBar({ hops }: { hops: HopDetail[] }) {
  const [routing, setRouting] = useState<Record<string, EmailRouting> | undefined>(undefined)
  const [ccList, setCcList] = useState<string[]>([])
  const [status, setStatus] = useState('')

  useEffect(() => {
    loadEmailSettings().then(e => { setRouting(e.routing); setCcList(e.ccList) }).catch(() => {})
  }, [])

  const kinds = ['Start', 'Complete', 'Material', 'NTP', 'MSS', 'Power-Up'] as const
  const counts = kinds.map(k => [k, hops.filter(h => h.overdue.some(o => o.kind === k)).length] as const)

  const send = () => {
    const mail = buildOverdueMilestonesEmail(
      hops.map(h => ({ hop: h.hop, pathId: h.pathId, cm: h.cm, notes: h.notes, overdue: h.overdue })),
      ccList, routing,
    )
    const result = openMailtoSafely(mail.to, mail.cc, mail.subject, mail.body)
    setStatus(
      result === 'copied' ? '✓ Draft opened. The full email is on your clipboard — click the body, press Ctrl+A, then Ctrl+V.'
        : result === 'truncated' ? '⚠ Draft opened but only the start fit — copy the list from the table instead.'
        : '',
    )
  }

  return (
    <div className="space-y-2">
      <div className="flex items-center justify-between gap-3 flex-wrap">
        <div className="flex gap-2 flex-wrap text-xs">
          {counts.map(([k, n]) => (
            <span key={k} className="bg-gray-800 border border-gray-700 rounded-full px-3 py-1 text-gray-300">
              {k} <b className={n > 0 ? 'text-red-400' : 'text-gray-500'}>{n}</b>
            </span>
          ))}
        </div>
        <button onClick={send} disabled={hops.length === 0}
          className="bg-orange-700 hover:bg-orange-600 disabled:opacity-40 text-white text-sm font-semibold rounded px-4 py-2 whitespace-nowrap">
          ✉️ Email Overdue Milestones
        </button>
      </div>
      {status && <p className="text-xs text-gray-400">{status}</p>}
    </div>
  )
}

// Pending CPO tile's modal footer — chases whoever owns getting the CPO
// issued (Settings → Email Routing's 'pendingCpoEmail' slot isn't filled
// in yet) so Nokia can request the SPO. Same self-contained pattern as the
// other tile email bars above.
function PendingCpoEmailBar({ hops, trackerRawRows }: { hops: HopDetail[]; trackerRawRows: unknown[][] }) {
  const [routing, setRouting] = useState<Record<string, EmailRouting> | undefined>(undefined)
  const [ccList, setCcList] = useState<string[]>([])
  const [sending, setSending] = useState(false)

  useEffect(() => {
    loadEmailSettings().then(e => { setRouting(e.routing); setCcList(e.ccList) }).catch(() => {})
  }, [])

  const send = () => {
    setSending(true)
    try {
      const cpoMap = buildHopServiceCpoMap(trackerRawRows)
      const items = hops.map(h => ({
        hop: h.hop, pathId: h.pathId, ms15f: h.ms15f, daysOut: h.daysOut,
        ntpWaitingOn: h.ntpWaitingOn,
        serviceCpos: cpoMap.get(h.hop) ?? [],
      }))
      window.location.href = buildPendingCpoEmailMailto(items, ccList, routing)
    } finally {
      setSending(false)
    }
  }

  return (
    <div className="flex items-center justify-between gap-3">
      <p className="text-xs text-gray-400">
        Drafts one email chasing the CPO for these {hops.length} HOP{hops.length === 1 ? '' : 's'}.
      </p>
      <button onClick={send} disabled={hops.length === 0 || sending}
        className="bg-orange-700 hover:bg-orange-600 disabled:opacity-40 text-white text-sm font-semibold rounded px-4 py-2 whitespace-nowrap">
        {sending ? 'Opening…' : '✉️ Email Pending CPO'}
      </button>
    </div>
  )
}

export default function Home() {
  const [snapshotInfo, setSnapshotInfo] = useState<{ filename: string; uploaded_at: string; hop_count: number } | null>(null)
  // Columns whose populated-rate collapsed vs. the previous snapshot — see
  // detectColumnPopulationDrops. Persists across page loads (recomputed
  // whenever the current snapshot loads, not just right after an upload) so
  // it doesn't silently disappear the moment you leave and come back.
  const [dataQualityWarnings, setDataQualityWarnings] = useState<{ column: string; prevPct: number; currentPct: number }[]>([])
  const [uploading, setUploading] = useState(false)
  const [kpis, setKpis] = useState<{
    totalHops: number
    ntpComplete: number
    materialsReceived: number
    startsToDate: number
    completesToDate: number
    activeNow: number
    over18d: number
    startingThisWeek: number
    ntpUrgent: number
    spoRequested: number
    pendingCpo: number
    openActions: number
    needsSpoRequest: number
    materialWatch: number
    vendorConflicts: number
    currentMonthFcComplete: number
    currentMonthActComplete: number
    currentMonthFcStart: number
    currentMonthActStart: number
  } | null>(null)
  const [modalTitle, setModalTitle] = useState('')
  const [modalHops, setModalHops] = useState<HopDetail[]>([])
  const [showModal, setShowModal] = useState(false)
  const [hopDetails, setHopDetails] = useState<HopDetail[]>([])
  const [pmFilter, setPmFilter] = useState<string>('ALL')
  const [pmOptions, setPmOptions] = useState<string[]>(['ALL'])
  // Daily checkoff — resets every calendar day. Keyed by `${hop}-${actionType}`.
  const [focusChecks, setFocusChecks] = useState<Record<string, boolean>>({})
  const [showUpdatesPanel, setShowUpdatesPanel] = useState(false)
  const [focusCommentInput, setFocusCommentInput] = useState<Record<string, string>>({})
  const [expandedFocusItem, setExpandedFocusItem] = useState<string | null>(null)
  const [focusModal, setFocusModal] = useState<{ label: string; items: typeof hopDetails } | null>(null)
  const [openActionsData, setOpenActionsData] = useState<{ id: string; hop_name: string; action_text: string; action_type: string }[]>([])
  // Permanent comment history, per HOP + action type — never resets. Keyed by `${hop}-${actionType}`.
  const [focusHistory, setFocusHistory] = useState<Record<string, { date: string; text: string }[]>>({})
  const [grRows, setGrRows] = useState<GrRow[]>([])
  const [grLoaded, setGrLoaded] = useState(false)
  const [grExpanded, setGrExpanded] = useState(false)
  const [grSortBy, setGrSortBy] = useState<GrSortOption>('trigger')
  const [grRowTypeFilter, setGrRowTypeFilter] = useState<'all' | 'base' | 'cr'>('base')
  // SPO Lookup — a GC calling in cold with just an SPO number has no quick
  // way to find it today (GR Tracker / GC Call View's GR tab are both
  // scoped to whichever GC tab is already open, no search). Always visible
  // in the sidebar (not gated behind a tab) since the call can come in from
  // anywhere in the app.
  const [spoLookupQuery, setSpoLookupQuery] = useState('')
  const [thresholds, setThresholds] = useState<ThresholdSettings>(DEFAULT_THRESHOLDS)
  const [trackerRawRows, setTrackerRawRows] = useState<unknown[][]>([])
  const [decomRawRows, setDecomRawRows] = useState<unknown[][]>([])
  // Consolidated Tracker/CM View/GC Call View edit log (app/lib/pendingUpdates.ts)
  // — read-only mirror here, same shared row those three pages write to.
  const [pendingUpdates, setPendingUpdates] = useState<PendingUpdate[]>([])
  const [pmUpdatesSearch, setPmUpdatesSearch] = useState('')
  const [pmUpdatesSort, setPmUpdatesSort] = useState<'hop' | 'field'>('hop')

  // SharePoint-sourced Nokia data driving KPIs, Today's Focus, GR, Decom,
  // Missing Decom, and the Nebraska widget. The manual-upload box below
  // (handleTrackerUpload/snapshotInfo) is untouched — still a live,
  // separate fallback path, per "don't remove the upload handler yet."
  const isAuthenticated = useIsAuthenticated()
  const trackerFile = useSharePointFile('tracker')
  const decomFile = useSharePointFile('decom')
  const scopFile = useSharePointFile('scop')
  const spoFile = useSharePointFile('spo')

  useEffect(() => {
    const checkSnapshot = async () => {
      const snap = await loadTrackerSnapshot()
      if (snap) setSnapshotInfo({ filename: snap.filename, uploaded_at: snap.uploaded_at, hop_count: snap.hop_count })
    }
    checkSnapshot()
  }, [])

  useEffect(() => {
    const loadSettings = async () => {
      const [t, d] = await Promise.all([loadThresholdSettings(), loadDisplaySettings()])
      setThresholds(t)
      setPmFilter(d.defaultPmFilter)
      setGrSortBy(d.defaultSortOrder as GrSortOption)
    }
    loadSettings()
  }, [])

  const computeKPIs = useCallback((rows: unknown[][]) => {
    console.log('[kpi] computeKPIs called with', rows.length, 'rows')
    const today = new Date()
    // Zero out the time-of-day so daysOut is a clean whole-day count — otherwise
    // a HOP whose MS15F is literally today computes a negative fractional diff
    // (midnight vs. the current time) and rounds to -1, dropping out of the
    // `daysOut >= 0` "Starting This Week" window for most of the day.
    today.setHours(0, 0, 0, 0)
    const currentMonth = today.getMonth()
    const currentYear = today.getFullYear()

    let headerRow = -1
    for (let i = 0; i < 10; i++) {
      if ((rows[i] as unknown[])?.some(c => String(c).trim() === 'HOP')) { headerRow = i; break }
    }
    if (headerRow === -1) return

    console.log('[kpi] full header row:', rows[0])
    console.log('[kpi] cols 48-56:', (rows[0] as unknown[])?.slice(48, 57))

    const headers = rows[headerRow] as string[]
    const col = (name: string) => headers.findIndex(h => String(h).trim() === name)

    const hopCol      = col('HOP')
    const pathIdCol   = col('Path ID')
    const don444Col   = col('DON 444')
    const gcCol       = col('General Contractor')
    const cmCol       = col('New CM')
    const nokiaPmCol  = col('Nokia PM')
    const ntpWaitCol  = col('NTP is waiting on')
    const ms15fCol    = col('MS15 Implementation Start F')
    const ms15aCol    = col('MS15 Implementation Start A')
    const ms16fCol    = col('MS16 Implementation Ends F')
    const ms16aCol    = col('MS16 Implementation Ends A')
    const ntpCol      = col('NTP A')
    const matCol      = headers.findIndex(h => String(h).trim().replace(/\s+/g, ' ').startsWith('Material Received A'))
    const spoCol      = headers.findIndex(h => String(h).trim().toLowerCase() === 'cx spo issued')
    const spoRequestCol = headers.findIndex(h => String(h).trim().toLowerCase() === 'cx spo request')
    const cpoCol      = headers.findIndex(h => String(h).trim().toLowerCase() === 'service cpo received')
    const itwSCol     = col('ITW Schedule Start')
    const itwECol     = col('ITW Schedule Complete')
    const ssSCol      = col('Samsung Schedule Start')
    const ssECol      = col('Samsung Schedule Complete')
    const awSCol      = col('Allwave Schedule Start')
    const awECol      = col('Allwave Schedule Complete')
    // Milestones Overdue tile (see app/lib/overdueMilestones.ts). A column the
    // tracker doesn't have is simply not checked, never treated as "missing".
    const matFcCol    = col('Material Forecast +4ish')
    const mssCol      = col('MSS Completed NMS Ready')
    const powerUpCol  = col('Power-Up Completion')
    const cxNotesCol  = headers.findIndex(h => String(h).trim().replace(/^'+|'+$/g, '') === 'CX Notes:')

    console.log('[kpi] headerRow index:', headerRow)
    console.log('[kpi] ntpCol index:', ntpCol)
    console.log('[kpi] total data rows being processed:', rows.length - headerRow - 1)

    // A blank Excel date cell round-trips through Supabase/JSON as the
    // literal "1899-12-30" epoch-zero timestamp rather than true null —
    // rejecting anything before 1990 (matches the guard every other page's
    // date parser in this app already has) keeps a blank cell from being
    // treated as a real, wildly-wrong date.
    const parseD = (val: unknown): Date | null => {
      if (!val) return null
      if (val instanceof Date) return isNaN(val.getTime()) || val.getFullYear() < 1990 ? null : val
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
        const d2 = new Date(parseInt(parts[2]), parseInt(parts[0])-1, parseInt(parts[1]))
        return isNaN(d2.getTime()) || d2.getFullYear() < 1990 ? null : d2
      }
      return null
    }

    const hopRows = new Map<string, unknown[][]>()
    // Read-only diagnostic counts, computed in parallel — do not gate hopRows,
    // since computeKPIs intentionally stays PM-unfiltered (all Nokia PMs' DON
    // 444 HOPs go into hopRows/hopDetails; the CJ-only view is applied
    // downstream at render time via filteredDetails/filteredKpis, based on the
    // pmFilter dropdown state — filtering to CJ here would break that dropdown
    // for every other PM).
    const don444Rows: unknown[][] = []
    const cjRows: unknown[][] = []
    for (let i = headerRow + 1; i < rows.length; i++) {
      const row = rows[i] as unknown[]
      const don = String(row[don444Col] || '').trim().toUpperCase()
      if (don !== 'DON 444') continue
      don444Rows.push(row)
      const pm = String(row[nokiaPmCol] || '').trim().toUpperCase()
      if (pm === 'CJ') cjRows.push(row)
      const hop = String(row[hopCol] || '').trim()
      if (!hop || hop === 'undefined') continue
      if (!hopRows.has(hop)) hopRows.set(hop, [])
      hopRows.get(hop)!.push(row)
    }
    console.log('[kpi] rows surviving DON 444 filter:', don444Rows.length)
    console.log('[kpi] rows surviving Nokia PM=CJ filter:', cjRows.length)
    const multiRowHops = Array.from(hopRows.values()).filter(rows2 => rows2.length > 1).length
    console.log('[kpi] HOPs with more than one row (duplicate site rows):', multiRowHops, 'of', hopRows.size)

    // A HOP can have two site rows in the raw tracker, and one of them may be
    // a blank/partial duplicate — same rule every other page in this app uses
    // (gc-call, cm-view, tracker grid, the AI assistant context builder) to
    // avoid picking the empty row and losing real field values like NTP A.
    // computeKPIs previously just took rows2[0], the first row encountered,
    // regardless of which one actually had data.
    const pickHopRow = (rows2: unknown[][]) =>
      rows2.find(r => String((r as unknown[])[gcCol] || '').trim() && String((r as unknown[])[cmCol] || '').trim()) || rows2[0]

    let totalHops = 0, ntpComplete = 0, materialsReceived = 0
    let startsToDate = 0, completesToDate = 0, activeNow = 0, over18d = 0
    let startingThisWeek = 0, ntpUrgent = 0, spoRequested = 0, pendingCpo = 0
    let needsSpoRequest = 0, materialWatch = 0, vendorConflicts = 0
    let currentMonthFcComplete = 0, currentMonthActComplete = 0
    let currentMonthFcStart = 0, currentMonthActStart = 0

    const pmSet = new Set<string>()
    hopRows.forEach((rows2) => {
      const pm = String(rows2[0][nokiaPmCol] || '').trim()
      if (pm) pmSet.add(pm)
    })
    const pmList = ['ALL', ...Array.from(pmSet).sort()]

    hopRows.forEach((rows2) => {
      const row = pickHopRow(rows2) as unknown[]
      totalHops++

      const ntpDate = parseD(row[ntpCol] ?? null)
      const matDate = parseD(row[matCol])
      const ms15f   = parseD(row[ms15fCol])
      const ms15a   = parseD(row[ms15aCol])
      const ms16f   = parseD(row[ms16fCol])
      const ms16a   = parseD(row[ms16aCol])
      const spoDate = parseD(row[spoCol])
      const spoRequestDate = parseD(row[spoRequestCol])
      const cpoVal  = String(row[cpoCol] || '').trim()

      const hasNtp     = !!(ntpDate && ntpDate.getFullYear() >= 2025)
      const hasMat     = !!(matDate && !isNaN(matDate.getTime()) && matDate.getFullYear() >= 2020) || !!ms16a
      const hasSpo     = !!spoDate
      const hasSpoRequest = !!spoRequestDate
      const hasCpo     = cpoVal.length > 0 && cpoVal.toLowerCase() !== 'nan'
      const started    = !!ms15a
      const complete   = !!ms16a
      const inProgress = started && !complete
      const daysOut    = ms15f ? Math.round((ms15f.getTime() - today.getTime()) / (1000 * 60 * 60 * 24)) : null
      const daysElapsed = inProgress && ms15a ? Math.round((today.getTime() - ms15a.getTime()) / (1000 * 60 * 60 * 24)) : null

      if (hasNtp) ntpComplete++
      if (hasMat) materialsReceived++
      if (started) startsToDate++
      if (complete) completesToDate++
      if (inProgress) activeNow++
      if (inProgress && (daysElapsed ?? 0) > thresholds.durationAlertDays) over18d++
      // No lower bound on daysOut — a HOP whose forecast start already
      // passed without actually starting reads as more urgent than "this
      // week," not less (same fix applied in CM View/GC Call View/Weekly
      // Focus — see cm-view/page.tsx's thisWeek comment for the full story).
      if (!started && !complete && daysOut !== null && daysOut <= 7) startingThisWeek++
      if (!hasNtp && !complete && daysOut !== null && daysOut <= thresholds.ntpUrgentDays) ntpUrgent++
      if (!hasSpo && !complete) {
        const spoStatus = computeSpoStatus(hasSpo, hasCpo, hasSpoRequest).status
        if (spoStatus === 'needs_request') needsSpoRequest++
        else if (spoStatus === 'requested') spoRequested++
        else pendingCpo++
      }
      if (!hasMat && !complete && daysOut !== null && daysOut <= thresholds.materialWatchDays) materialWatch++

      if (ms16f && ms16f.getMonth() === currentMonth && ms16f.getFullYear() === currentYear) currentMonthFcComplete++
      if (ms16a && ms16a.getMonth() === currentMonth && ms16a.getFullYear() === currentYear) currentMonthActComplete++
      if (ms15f && ms15f.getMonth() === currentMonth && ms15f.getFullYear() === currentYear) currentMonthFcStart++
      if (ms15a && ms15a.getMonth() === currentMonth && ms15a.getFullYear() === currentYear) currentMonthActStart++

      let hasConflict = false
      rows2.forEach(r => {
        const itwS = parseD(r[itwSCol]); const itwE = parseD(r[itwECol])
        const ssS  = parseD(r[ssSCol]);  const ssE  = parseD(r[ssECol])
        const awS  = parseD(r[awSCol]);  const awE  = parseD(r[awECol])
        if (ms15f) {
          if (itwS && itwE && itwS <= ms15f && ms15f <= itwE) hasConflict = true
          if (ssS && ssE && ssS <= ms15f && ms15f <= ssE) hasConflict = true
          if (awS && awE && awS <= ms15f && ms15f <= awE) hasConflict = true
        }
      })
      if (hasConflict && !complete) vendorConflicts++
    })

    console.log('[kpi] NTP complete count:', ntpComplete)
    const sampleNtp = []
    for (let i = headerRow + 1; i < Math.min(headerRow + 6, rows.length); i++) {
      sampleNtp.push((rows[i] as unknown[])[ntpCol] ?? null)
    }
    console.log('[kpi] sample NTP values (first 5 rows):', sampleNtp)
    console.log('[kpi] row 2 full length:', (rows[2] as unknown[])?.length, 'row 2 col 52:', (rows[2] as unknown[])?.[52], 'row 2 col 51:', (rows[2] as unknown[])?.[51], 'row 2 col 53:', (rows[2] as unknown[])?.[53])
    console.log('[kpi] header row NTP col name:', (rows[0] as unknown[])?.[52])

    const details: {
      hop: string, pathId: string, gc: string, nokiaPm: string,
      ms15f: string, ms15a: string, ms16f: string, ms16a: string,
      hasNtp: boolean, ntpWaitingOn: string,
      hasMat: boolean, hasSpo: boolean, hasCpo: boolean, hasSpoRequest: boolean,
      daysOut: number | null, daysElapsed: number | null,
      inProgress: boolean, complete: boolean, over18d: boolean,
      startingThisWeek: boolean, ntpUrgent: boolean,
      needsSpoRequest: boolean, spoRequested: boolean, pendingCpo: boolean,
      materialWatch: boolean, vendorConflict: boolean, vendorConflictDetail: string,
      currentMonthFc: boolean, currentMonthAct: boolean,
      currentMonthFcStart: boolean, currentMonthActStart: boolean,
      cm: string, notes: string, overdue: OverdueItem[],
    }[] = []
    hopRows.forEach((rows2) => {
      const row = pickHopRow(rows2) as unknown[]
      const ntpDate = parseD(row[ntpCol] ?? null)
      const matDate = parseD(row[matCol])
      const ms15f   = parseD(row[ms15fCol])
      const ms15a   = parseD(row[ms15aCol])
      const ms16f   = parseD(row[ms16fCol])
      const ms16a   = parseD(row[ms16aCol])
      const spoDate = parseD(row[spoCol])
      const spoRequestDate = parseD(row[spoRequestCol])
      const cpoVal  = String(row[cpoCol] || '').trim()
      const hasNtp  = !!(ntpDate && ntpDate.getFullYear() >= 2025)
      const hasMat  = !!(matDate && !isNaN(matDate.getTime()) && matDate.getFullYear() >= 2020) || !!ms16a
      const hasSpo  = !!spoDate
      const hasSpoRequest = !!spoRequestDate
      const hasCpo  = cpoVal.length > 0 && cpoVal.toLowerCase() !== 'nan'
      const started    = !!ms15a
      const complete   = !!ms16a
      const inProgress = started && !complete
      const daysOut    = ms15f ? Math.round((ms15f.getTime() - today.getTime()) / (1000*60*60*24)) : null
      const daysElapsed = inProgress && ms15a ? Math.round((today.getTime() - ms15a.getTime()) / (1000*60*60*24)) : null
      const fmtD = (d: Date | null) => d ? `${d.getMonth()+1}/${d.getDate()}/${d.getFullYear()}` : ''
      let hasConflict2 = false
      // Which vendor + date range actually caused the conflict — the
      // Vendor Conflicts tile's email needs this, not just the boolean.
      const conflictParts: string[] = []
      rows2.forEach(r => {
        const itwS = parseD(r[itwSCol]); const itwE = parseD(r[itwECol])
        const ssS  = parseD(r[ssSCol]);  const ssE  = parseD(r[ssECol])
        const awS  = parseD(r[awSCol]);  const awE  = parseD(r[awECol])
        const checkV = (name: string, s: Date | null, e: Date | null) => {
          if (s && e && ms15f && s <= ms15f && ms15f <= e) {
            hasConflict2 = true
            conflictParts.push(`${name} on site through ${fmtD(e)}`)
          }
        }
        if (ms15f) {
          checkV('ITW', itwS, itwE)
          checkV('Samsung', ssS, ssE)
          checkV('Allwave', awS, awE)
        }
      })
      const overdue = computeOverdue({
        today: new Date(),
        ms15f, ms15a, ms16f, ms16a, hasNtp,
        materialForecast: matFcCol !== -1 ? parseD(row[matFcCol]) : null,
        hasMaterialReceived: !!(matDate && matDate.getFullYear() >= 2020),
        mssTracked: mssCol !== -1,
        mssDone: rows2.some(r => cellFilled((r as unknown[])[mssCol], parseD)),
        powerUpTracked: powerUpCol !== -1,
        powerUpDone: rows2.some(r => cellFilled((r as unknown[])[powerUpCol], parseD)),
      })
      details.push({
        hop: String(row[hopCol] || '').trim(),
        // Strips the leading/trailing apostrophe Excel "force text"
        // formatting leaves on this column (same artifact noted elsewhere
        // in the app for Path ID / CX Notes).
        pathId: String(row[pathIdCol] || '').trim().replace(/^'+|'+$/g, ''),
        gc: String(row[col('General Contractor')] || '').trim(),
        nokiaPm: String(row[nokiaPmCol] || '').trim(),
        ms15f: fmtD(ms15f), ms15a: fmtD(ms15a),
        ms16f: fmtD(ms16f), ms16a: fmtD(ms16a),
        hasNtp, ntpWaitingOn: String(row[ntpWaitCol] || '').trim(),
        hasMat, hasSpo, hasCpo, hasSpoRequest,
        daysOut, daysElapsed, inProgress, complete,
        over18d: inProgress && (daysElapsed??0) > thresholds.durationAlertDays,
        startingThisWeek: !started && !complete && daysOut !== null && daysOut <= 7,
        ntpUrgent: !hasNtp && !complete && daysOut !== null && daysOut <= thresholds.ntpUrgentDays,
        needsSpoRequest: !complete && computeSpoStatus(hasSpo, hasCpo, hasSpoRequest).status === 'needs_request',
        spoRequested: !complete && computeSpoStatus(hasSpo, hasCpo, hasSpoRequest).status === 'requested',
        pendingCpo: !complete && computeSpoStatus(hasSpo, hasCpo, hasSpoRequest).status === 'pending_cpo',
        materialWatch: !hasMat && !complete && daysOut !== null && daysOut <= thresholds.materialWatchDays,
        vendorConflict: hasConflict2 && !complete,
        vendorConflictDetail: Array.from(new Set(conflictParts)).join(' | '),
        currentMonthFc: !!(ms16f && ms16f.getMonth() === currentMonth && ms16f.getFullYear() === currentYear),
        currentMonthAct: !!(ms16a && ms16a.getMonth() === currentMonth && ms16a.getFullYear() === currentYear),
        currentMonthFcStart: !!(ms15f && ms15f.getMonth() === currentMonth && ms15f.getFullYear() === currentYear),
        currentMonthActStart: !!(ms15a && ms15a.getMonth() === currentMonth && ms15a.getFullYear() === currentYear),
        cm: String(row[cmCol] || '').trim(),
        notes: cxNotesCol !== -1 ? combineNotes(rows2.map(r => (r as unknown[])[cxNotesCol])) : '',
        overdue,
      })
    })
    setHopDetails(details)
    setPmOptions(pmList)

    setKpis({
      totalHops, ntpComplete, materialsReceived, startsToDate, completesToDate,
      activeNow, over18d, startingThisWeek, ntpUrgent, spoRequested, pendingCpo,
      openActions: 0, needsSpoRequest, materialWatch, vendorConflicts,
      currentMonthFcComplete, currentMonthActComplete, currentMonthFcStart, currentMonthActStart,
    })
  }, [thresholds])

  useEffect(() => {
    const rows = trackerFile.rows
    if (!rows) return
    const run = async () => {
      computeKPIs(rows)
      setTrackerRawRows(rows)
      // Compared against the last MANUAL upload's snapshot (getPreviousSnapshot
      // reads tracker_snapshot, which only the upload handler below still
      // writes) — a stand-in until there's a real "previous SharePoint
      // version" to diff against. Re-checked on every load, not just right
      // after an upload, so a bad data point's warning is still there if you
      // come back to the dashboard later instead of only flashing in the moment.
      try {
        const prevSnap = await getPreviousSnapshot()
        if (prevSnap) setDataQualityWarnings(detectColumnPopulationDrops(rows, prevSnap.data))
      } catch (err) {
        console.error('Data quality check error:', err)
      }
    }
    run()
  }, [trackerFile.rows, computeKPIs])

  useEffect(() => {
    const rows = decomFile.rows
    if (!rows) return
    const run = async () => { setDecomRawRows(rows) }
    run()
  }, [decomFile.rows])

  useEffect(() => {
    const loadFocusHistory = async () => {
      // History is permanent — not scoped by date — so this fetches every
      // focus-history-* row that exists, once. Bulk LIKE query rather than
      // per-HOP round trips.
      const { data } = await supabase
        .from('pm_updates_cache')
        .select('id, updates')
        .like('id', 'focus-history-%')
      const map: Record<string, { date: string; text: string }[]> = {}
      ;(data || []).forEach(row => {
        const key = row.id.slice('focus-history-'.length)
        try { map[key] = JSON.parse(row.updates) } catch {}
      })
      setFocusHistory(map)
    }
    loadFocusHistory()
  }, [])

  useEffect(() => {
    const loadFocusChecks = async () => {
      // Durable — not scoped by date (CJ, 11/2026: "Needs Attention Now"
      // becoming a real to-do list means a checked item needs to STAY
      // checked next time the Dashboard loads, from any device, not reset
      // every calendar day the way this used to). Open Actions no longer
      // uses this table at all — see toggleFocusItem — so this is now only
      // ever 'overdue'-type (Needs Attention Now) keys.
      const prefix = 'focus-check-'
      const { data } = await supabase
        .from('pm_updates_cache')
        .select('id')
        .like('id', `${prefix}%`)
      const map: Record<string, boolean> = {}
      ;(data || []).forEach(row => {
        const key = row.id.slice(prefix.length)
        map[key] = true
      })
      setFocusChecks(map)
    }
    loadFocusChecks()
  }, [])

  useEffect(() => {
    if (!trackerFile.rows || !decomFile.rows || !scopFile.rows || !spoFile.rows) return
    const run = async () => {
      const rows = buildGrRowsFromSources(spoFile.rows!, trackerFile.rows!, decomFile.rows!, scopFile.rows!)
      setGrRows(rows)
      setGrLoaded(true)
    }
    run()
  }, [trackerFile.rows, decomFile.rows, scopFile.rows, spoFile.rows])

  useEffect(() => {
    const loadOpenActions = async () => {
      const { data } = await supabase
        .from('hop_actions')
        .select('id, hop_name, action_text, action_type')
        .eq('completed', false)
        .order('created_at', { ascending: true })
      if (data) setOpenActionsData(data)
    }
    loadOpenActions()
  }, [])

  useEffect(() => {
    loadPendingUpdates().then(setPendingUpdates).catch(() => {})
  }, [])

  const togglePendingUpdateCompleted = (hop: string, field: string, timestamp: string) => {
    setPendingUpdates(prev => {
      const next = prev.map(u => (u.hop === hop && u.field === field && u.timestamp === timestamp ? { ...u, completed: !u.completed } : u))
      persistPendingUpdates(next)
      return next
    })
  }

  const clearCompletedPendingUpdates = () => {
    setPendingUpdates(prev => {
      const next = prev.filter(u => !u.completed)
      persistPendingUpdates(next)
      return next
    })
  }

  const clearAllPendingUpdates = () => {
    setPendingUpdates([])
    persistPendingUpdates([])
  }

  // Comment history is permanent, per HOP + action type — appends only, never overwrites.
  const saveComment = async (hop: string, actionType: string) => {
    const compositeKey = `${hop}-${actionType}`
    const comment = focusCommentInput[compositeKey]?.trim()
    if (!comment) return
    const dateStr = new Date().toLocaleDateString('en-US', { month: 'numeric', day: 'numeric', year: 'numeric' })
    const historyId = `focus-history-${compositeKey}`
    const existing = focusHistory[compositeKey] || []
    const updated = [...existing, { date: dateStr, text: comment }]
    setFocusHistory(h => ({ ...h, [compositeKey]: updated }))
    setFocusCommentInput(prev => ({ ...prev, [compositeKey]: '' }))
    console.log('[focus-save] history — writing key:', historyId, 'value:', updated)
    const { error } = await supabase.from('pm_updates_cache').upsert({
      id: historyId,
      updates: JSON.stringify(updated),
      updated_at: new Date().toISOString()
    })
    console.log('[focus-save] history — upsert error:', error)
  }

  // Open Actions — checking it off marks the REAL hop_actions row complete
  // (and removes it from the list immediately) instead of the generic
  // pm_updates_cache flag below. Bug fix, 11/2026: this used to ONLY touch
  // the generic flag, which never actually set hop_actions.completed —
  // loadOpenActions' own `.eq('completed', false)` query never saw the
  // change, so a "checked off" action just reappeared on the next load.
  const toggleOpenAction = async (actionId: string) => {
    const { error } = await supabase.from('hop_actions').update({ completed: true }).eq('id', actionId)
    if (error) { console.error('[focus-save] hop_actions completion update failed:', error); return }
    setOpenActionsData(prev => prev.filter(a => a.id !== actionId))
  }

  // Needs Attention Now — durable, not date-scoped (see loadFocusChecks'
  // note above for why this changed from a daily reset to a real to-do
  // checkoff).
  const toggleFocusItem = async (hop: string, actionType: string) => {
    const compositeKey = `${hop}-${actionType}`
    const checkId = `focus-check-${compositeKey}`
    const isChecked = !!focusChecks[compositeKey]

    if (isChecked) {
      setFocusChecks(c => {
        const next = { ...c }
        delete next[compositeKey]
        return next
      })
      const { error } = await supabase.from('pm_updates_cache').delete().eq('id', checkId)
      if (error) console.error('[focus-save] checkoff delete failed:', error)
    } else {
      setFocusChecks(c => ({ ...c, [compositeKey]: true }))
      const { error } = await supabase.from('pm_updates_cache').upsert({
        id: checkId,
        updates: JSON.stringify({ completedAt: new Date().toISOString() }),
        updated_at: new Date().toISOString()
      })
      if (error) console.error('[focus-save] checkoff upsert failed:', error)
    }
  }

  const copyUpdates = () => {
    const todayStr = new Date().toLocaleDateString('en-US', { month: 'numeric', day: 'numeric', year: 'numeric' })

    const relevantItems = focusItems.filter(item => item.value > 0 && item.label !== 'Open Actions')

    const completed = relevantItems.flatMap(item => item.getItems()
      .filter(h => !!focusChecks[`${h.hop}-${item.type}`])
      .map(h => ({ hop: h.hop, type: item.type }))
    )
    const uncompleted = relevantItems.flatMap(item => item.getItems()
      .filter(h => !focusChecks[`${h.hop}-${item.type}`])
      .map(h => ({ hop: h.hop, label: item.label, type: item.type }))
    )

    let text = `Daily Updates — ${todayStr}\n\n`

    if (completed.length > 0) {
      text += `COMPLETED:\n`
      completed.forEach(({ hop, type }) => {
        const history = focusHistory[`${hop}-${type}`] || []
        const latest = history[history.length - 1]?.text
        text += `${hop}  |  ${todayStr}: (CJ) ${latest || 'Action completed'}\n`
      })
      text += '\n'
    }

    if (uncompleted.length > 0) {
      text += `STILL PENDING:\n`
      uncompleted.forEach(({ hop, label, type }) => {
        const history = focusHistory[`${hop}-${type}`] || []
        text += `${hop}  |  ${label}${history.length > 0 ? ' — ' + history.map(h => h.text).join(' | ') : ''}\n`
      })
    }

    navigator.clipboard.writeText(text)
      .then(() => alert('✅ Copied to clipboard!'))
      .catch(() => alert('Copy failed — please try manually'))
  }

  const handleTrackerUpload = useCallback(async (file: File) => {
    setUploading(true)
    const reader = new FileReader()
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer)
        const wb = XLSX.read(data, { type: 'array', cellDates: true })
        const ws = wb.Sheets['HOPs']
        if (!ws) { alert('HOPs tab not found'); setUploading(false); return }
        const rawRows = XLSX.utils.sheet_to_json(ws, { header: 1 }) as unknown[][]
        // The worksheet's used range (!ref) can be inflated by formatting applied to
        // whole columns, making sheet_to_json emit rows all the way to Excel's max
        // row (1,048,576) even though only ~800-900 rows have real data. Trim the
        // trailing blank rows before this ever reaches Supabase.
        let lastDataRow = rawRows.length - 1
        while (lastDataRow >= 0 && !(rawRows[lastDataRow] || []).some(c => c !== null && c !== undefined && String(c).trim() !== '')) {
          lastDataRow--
        }
        const trailingTrimmedRows = rawRows.slice(0, lastDataRow + 1)
        const firstNonBlankIdx = trailingTrimmedRows.findIndex(r => (r || []).some(c => c !== null && c !== undefined && String(c).trim() !== ''))
        console.log(`[dashboard] sheet_to_json returned ${rawRows.length} raw rows, trimmed to ${trailingTrimmedRows.length} after removing trailing blank rows`)
        console.log(`[dashboard] first non-blank row (index ${firstNonBlankIdx}):`, trailingTrimmedRows[firstNonBlankIdx])
        console.log(`[dashboard] last non-blank row (index ${trailingTrimmedRows.length - 1}):`, trailingTrimmedRows[trailingTrimmedRows.length - 1])

        // The first non-blank row isn't always the real header — some tracker exports
        // have a description/comment row above it. The real header is whichever row
        // actually contains the 'DON 444' column label, so scan for that instead of
        // trusting row 0, and discard everything above it before this ever reaches
        // Supabase (every downstream consumer then finds the header at row 0).
        let headerRowIdx = trailingTrimmedRows.findIndex(r => (r || []).some(c => String(c).trim() === 'DON 444'))
        if (headerRowIdx === -1) {
          console.warn('[dashboard] could not find a row containing "DON 444" — falling back to row 0 as header')
          headerRowIdx = 0
        } else {
          console.log(`[dashboard] real header found at row index ${headerRowIdx}`)
        }
        const rows = trailingTrimmedRows.slice(headerRowIdx)

        const hopCount = rows.filter((r: unknown[]) => String(r[4] || '').trim() && String(r[4]).trim() !== 'HOP').length
        await saveTrackerSnapshot(file.name, hopCount, rows)
        setSnapshotInfo({ filename: file.name, uploaded_at: new Date().toISOString(), hop_count: hopCount })
        console.log('[kpi] about to call computeKPIs with', rows.length, 'rows')
        computeKPIs(rows)

        // Data-quality check against the previous snapshot (column
        // population-rate drops) — unrelated to the removed change-log
        // feature, just shares the same "previous snapshot" fetch.
        try {
          const prevSnap = await getPreviousSnapshot()
          if (prevSnap) setDataQualityWarnings(detectColumnPopulationDrops(rows, prevSnap.data))
        } catch (err) {
          console.error('Data quality check error:', err)
        }
      } catch (err) {
        console.error('Upload error:', err)
      }
      setUploading(false)
    }
    reader.readAsArrayBuffer(file)
  }, [computeKPIs])

  const openModal = (title: string, filter: (h: typeof hopDetails[0]) => boolean) => {
    setModalTitle(title)
    const pmFiltered = pmFilter === 'ALL' ? hopDetails : hopDetails.filter(h => h.nokiaPm === pmFilter)
    setModalHops(pmFiltered.filter(filter))
    setShowModal(true)
  }

  const filteredDetails = pmFilter === 'ALL' ? hopDetails : hopDetails.filter(h => h.nokiaPm === pmFilter)

  const filteredKpis = kpis ? {
    ...kpis,
    totalHops: filteredDetails.length,
    ntpComplete: filteredDetails.filter(h => h.hasNtp).length,
    materialsReceived: filteredDetails.filter(h => h.hasMat).length,
    startsToDate: filteredDetails.filter(h => !!h.ms15a).length,
    completesToDate: filteredDetails.filter(h => h.complete).length,
    activeNow: filteredDetails.filter(h => h.inProgress).length,
    over18d: filteredDetails.filter(h => h.over18d).length,
    startingThisWeek: filteredDetails.filter(h => h.startingThisWeek).length,
    ntpUrgent: filteredDetails.filter(h => h.ntpUrgent).length,
    spoRequested: filteredDetails.filter(h => h.spoRequested).length,
    pendingCpo: filteredDetails.filter(h => h.pendingCpo).length,
    needsSpoRequest: filteredDetails.filter(h => h.needsSpoRequest).length,
    materialWatch: filteredDetails.filter(h => h.materialWatch).length,
    vendorConflicts: filteredDetails.filter(h => h.vendorConflict).length,
    currentMonthFcComplete: filteredDetails.filter(h => h.currentMonthFc).length,
    currentMonthActComplete: filteredDetails.filter(h => h.currentMonthAct).length,
    currentMonthFcStart: filteredDetails.filter(h => h.currentMonthFcStart).length,
    currentMonthActStart: filteredDetails.filter(h => h.currentMonthActStart).length,
  } : null

  // Missing decom cross-reference — always all Nokia PMs, deliberately does not
  // respect pmFilter: whether a completed site got a decom tracker entry is a
  // program-wide data-hygiene question, not a per-PM one.
  const missingDecomSites: MissingDecomSite[] = findMissingDecom(
    parseDecomRows(decomRawRows),
    parseTrackerHopsForDecom(trackerRawRows)
  ).sort((a, b) => b.daysElapsed - a.daysElapsed)

  const grFiltered = pmFilter === 'ALL' ? grRows : grRows.filter(r => r.nokiaPm === pmFilter)
  const grGroups = groupGrRows(grFiltered)
  const grReadyByType = grRowTypeFilter === 'all' ? grGroups.ready : grGroups.ready.filter(r => r.rowType === grRowTypeFilter)
  const grReady = sortGrRowsBy(grReadyByType, grSortBy)
  const grAwareness = grGroups.awareness

  // SPO Lookup — searches every GC at once (grRows already spans the whole
  // program, unlike GR Tracker/GC Call View's per-GC-tab tables), matching
  // anywhere in the SPO Number so a partially-remembered or misheard number
  // still finds it. Same 9 columns as GC Call View's GR/Invoicing tab (see
  // the render block below) — all already on GrRow, no extra lookup needed.
  const spoLookupMatches: GrRow[] = (() => {
    const q = spoLookupQuery.trim().toLowerCase()
    if (!q) return []
    return grRows
      .filter(r => r.spoNumber.toLowerCase().includes(q))
      .slice(0, 20) // a too-short/common query (e.g. a single digit) shouldn't dump the whole program
  })()

  const focusItems = filteredKpis ? [
    {
      emoji: '🔴',
      label: 'Needs Attention Now',
      type: 'overdue',
      value: filteredDetails.filter(h => !h.complete && !h.inProgress && h.daysOut !== null && h.daysOut <= 14 && (!h.hasNtp || !h.hasMat)).length,
      unit: 'sites',
      sub: 'starting ≤14 days with blockers',
      color: 'border-red-800 hover:border-red-600',
      valueColor: 'text-red-400',
      getItems: () => filteredDetails.filter(h => !h.complete && !h.inProgress && h.daysOut !== null && h.daysOut <= 14 && (!h.hasNtp || !h.hasMat)),
    },
    // SPOs Needing Request, NTP Urgent, Material Watch, and Vendor
    // Conflicts used to ALSO appear here as a generic note+checkbox card —
    // the exact same shape as every other item in this list, with no
    // tailored action underneath (CJ: "all the tiles and dropdowns are
    // the same... I don't use much in the updates"). Those four now have
    // a dedicated one-click email instead, reached through the KPI tile
    // grid above (openModal → the HopsModal footer), so they're removed
    // from this accordion entirely rather than existing in both places.
    {
      emoji: '📋',
      label: 'Open Actions',
      type: '',
      value: openActionsData.length,
      unit: 'items',
      sub: 'from HOP Readiness tracker',
      color: 'border-blue-800 hover:border-blue-600',
      valueColor: 'text-blue-400',
      getItems: () => [] as typeof filteredDetails,
    },
  ] : []

  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100">
      <div className="mx-auto max-w-full px-12 py-12">
        <div className="grid gap-10 lg:grid-cols-[360px_minmax(0,1fr)]">
          <aside className="rounded-[32px] border border-white/10 bg-white/5 p-6 shadow-[0_24px_120px_-80px_rgba(0,0,0,0.55)] backdrop-blur-xl">
            <div className="mb-8">
              <p className="text-xs uppercase tracking-[0.4em] text-emerald-300/80">Ciege</p>
              <h1 className="mt-3 text-3xl font-semibold text-white">PM Dashboard</h1>
              <p className="mt-2 text-sm leading-6 text-zinc-400">
                Plan Execute Conquer
              </p>
            </div>

            <div className="mb-4">
              <p className="text-xs text-gray-500 uppercase font-semibold mb-2">Tracker</p>
              <div
                className="border border-dashed border-gray-600 rounded-lg p-3 cursor-pointer hover:border-blue-500 transition-colors"
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) handleTrackerUpload(f) }}
                onClick={() => document.getElementById('dashboard-tracker-upload')?.click()}
              >
                <input id="dashboard-tracker-upload" type="file" accept=".xlsx" className="hidden"
                  // Reset the input value after reading — otherwise re-
                  // selecting a file with the same name (the normal weekly-
                  // refresh case) fires no change event on some browsers, so
                  // the re-upload silently does nothing.
                  onChange={(e) => { const f = e.target.files?.[0]; if (f) handleTrackerUpload(f); e.target.value = '' }} />
                {uploading
                  ? <p className="text-blue-400 text-xs text-center">⏳ Uploading...</p>
                  : trackerFile.rows
                  ? <div>
                      <p className="text-green-400 text-xs font-semibold">✅ {TRACKER_FILENAME}</p>
                      <p className="text-gray-500 text-xs mt-1">{hopDetails.length} HOPs</p>
                    </div>
                  : <p className="text-gray-400 text-xs text-center">📂 Upload tracker here</p>
                }
              </div>
              {/* Real SharePoint refresh — the KPI/GR/Decom/Nebraska
                  sections above now read from the shared provider, so this
                  refreshes all four files it depends on. Manual upload
                  above is a separate, parallel path — not removed yet.
                  Bug fix, 11/2026: the box above used to show the OLD
                  Supabase upload record's own filename/hop_count/
                  uploaded_at (snapshotInfo, from loadTrackerSnapshot) —
                  stale the moment SharePoint had a newer version, since
                  nothing re-uploads automatically anymore. Everything
                  shown now comes from the live provider instead;
                  SharePointSourceLine gives "last modified" + "Last
                  loaded from SharePoint" in the same format Settings and
                  Reports use. */}
              {isAuthenticated ? (
                <>
                  {/* Bug fix, 11/2026 ("SharePoint refresh gets stuck"): this
                      button used to be disabled={...loading}, same bug as
                      SharePointSourceLine's own Refresh button — if any of
                      the 4 files' loads ever hung, this button went
                      permanently unclickable, matching the reported
                      "Refresh does nothing." Never disabled now; each
                      file's refresh() aborts whatever's currently running
                      for it and starts fresh, so clicking this always does
                      something even mid-hang. */}
                  <button
                    type="button"
                    onClick={() => { trackerFile.refresh(); decomFile.refresh(); scopFile.refresh(); spoFile.refresh() }}
                    className="mt-2 w-full flex items-center justify-center gap-2 rounded-lg border border-dashed border-blue-700 px-3 py-2 text-xs text-blue-300 hover:bg-blue-950/40"
                  >
                    🔄 {(trackerFile.loading || decomFile.loading || scopFile.loading || spoFile.loading) ? 'Refreshing from SharePoint…' : 'Refresh from SharePoint'}
                  </button>
                  <div className="mt-1">
                    <SharePointSourceLine fileKey="tracker" />
                  </div>
                </>
              ) : (
                <div className="mt-2">
                  <MicrosoftLogin />
                </div>
              )}
            </div>

            <div className="mb-4">
              <p className="text-xs text-gray-500 uppercase font-semibold mb-2">SPO Lookup</p>
              <input
                type="text"
                value={spoLookupQuery}
                onChange={(e) => setSpoLookupQuery(e.target.value)}
                placeholder="SPO number…"
                className="w-full rounded-lg border border-gray-600 bg-zinc-900 px-3 py-2 text-sm text-white placeholder-gray-500 focus:outline-none focus:border-blue-500"
              />
              {spoLookupQuery.trim() && (
                <div className="mt-2">
                  {spoLookupMatches.length === 0 ? (
                    <p className="text-gray-500 text-xs">No SPO number matching &quot;{spoLookupQuery.trim()}&quot;</p>
                  ) : (
                    // Same 9 columns, same order, as GC Call View's GR/
                    // Invoicing tab table (app/gc-call/page.tsx) — CJ asked
                    // for this to look like what he already knows from
                    // there, just searchable across every GC instead of
                    // scoped to whichever GC tab is open.
                    <div className="overflow-x-auto max-h-80 overflow-y-auto rounded-lg border border-gray-700">
                      <table className="w-full text-xs">
                        <thead>
                          <tr className="bg-gray-800 text-gray-400 sticky top-0">
                            <th className="text-left p-2 whitespace-nowrap">HOP</th>
                            <th className="text-left p-2 whitespace-nowrap">Path ID</th>
                            <th className="text-left p-2 whitespace-nowrap">SOG Name</th>
                            <th className="text-left p-2 whitespace-nowrap">SPO #</th>
                            <th className="text-left p-2 whitespace-nowrap">SPO Value</th>
                            <th className="text-left p-2 whitespace-nowrap">Trigger Date</th>
                            <th className="text-left p-2 whitespace-nowrap">GR Status</th>
                            <th className="text-left p-2 whitespace-nowrap">Pending Reason</th>
                            <th className="text-left p-2 whitespace-nowrap">GR Date</th>
                          </tr>
                        </thead>
                        <tbody className="bg-gray-900">
                          {spoLookupMatches.map((r, i) => (
                            <tr key={`${r.spoNumber}-${i}`} className={`border-t border-gray-800 ${!r.cjActionable ? 'text-gray-600' : 'text-gray-200'}`}>
                              <td className={`p-2 font-semibold whitespace-nowrap ${!r.cjActionable ? 'text-gray-500' : 'text-white'}`}>
                                {!r.cjActionable && <span className="mr-1">👁</span>}{r.hopDisplay}
                              </td>
                              <td className="p-2 whitespace-nowrap">{r.pathId || '—'}</td>
                              <td className="p-2 whitespace-nowrap">{r.sogName || 'CR'}</td>
                              <td className="p-2 whitespace-nowrap">{r.spoNumber || '—'}</td>
                              <td className="p-2 whitespace-nowrap">{fmtMoney(r.spoValue)}</td>
                              <td className="p-2 whitespace-nowrap">{r.triggerDate || '—'}</td>
                              <td className="p-2">
                                <span className={`text-xs px-2 py-0.5 rounded-full whitespace-nowrap ${
                                  r.status === 'GR Done' ? 'bg-green-900 text-green-200'
                                  : r.status === 'Ready to Release' ? 'bg-orange-900 text-orange-200'
                                  : 'bg-gray-700 text-gray-300'
                                }`}>
                                  {r.status === 'GR Done' ? '✓ GR Done' : r.status === 'Ready to Release' ? '⏳ Pending' : 'Not Yet'}
                                </span>
                              </td>
                              <td className="p-2 whitespace-nowrap text-gray-400">{r.pendingReason || '—'}</td>
                              <td className="p-2 whitespace-nowrap">{r.grDate || '—'}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              )}
            </div>

            <style>{`
              .nav-card {
                display: flex;
                align-items: center;
                gap: 12px;
                width: 100%;
                padding: 12px 16px;
                margin-bottom: 6px;
                border-radius: 10px;
                border-left: 3px solid transparent;
                background: linear-gradient(180deg, #1a3a6b 0%, #124191 100%);
                box-shadow: 0 4px 6px rgba(0,0,0,0.3), 0 1px 3px rgba(0,0,0,0.2);
                text-decoration: none;
                cursor: pointer;
                transition: all 0.2s ease;
              }
              .nav-card-emoji {
                font-size: 20px;
                line-height: 1;
                flex-shrink: 0;
                transition: all 0.2s ease;
              }
              .nav-card-label {
                color: #e4e7eb;
                font-size: 0.875rem;
                font-weight: 500;
              }
              .nav-card:hover {
                transform: translateY(-3px) scale(1.03);
                box-shadow: 0 8px 15px rgba(0,0,0,0.4), 0 0 12px rgba(0,160,176,0.3);
                background: linear-gradient(180deg, #234a86 0%, #1650a8 100%);
              }
              .nav-card:hover .nav-card-emoji {
                font-size: 1.3em;
              }
              .nav-card:active {
                transform: translateY(1px);
                box-shadow: inset 0 2px 4px rgba(0,0,0,0.3);
                border-left: 3px solid #00A0B0;
                background: linear-gradient(180deg, #0d2d5e 0%, #0a1f45 100%);
              }
              .nav-card:active .nav-card-emoji {
                filter: drop-shadow(0 0 6px #00A0B0);
              }
            `}</style>
            <nav>
              {navItems.map((item) => (
                <Link key={item.label} href={item.href} className="nav-card">
                  <span className="nav-card-emoji">{item.emoji}</span>
                  <span className="nav-card-label">{item.label}</span>
                </Link>
              ))}
            </nav>
          </aside>

          <main className="space-y-6">
            {dataQualityWarnings.length > 0 && (
              <section className="rounded-2xl border border-amber-500/40 bg-amber-500/10 p-5">
                <div className="flex items-start justify-between gap-4">
                  <div>
                    <p className="text-sm font-semibold text-amber-300">⚠️ Data quality warning — {dataQualityWarnings.length} column{dataQualityWarnings.length === 1 ? '' : 's'} dropped sharply vs. your last upload</p>
                    <p className="mt-1 text-xs text-amber-200/80">
                      This usually means the file was saved before its lookup formulas recalculated — open it in Excel, force a recalc (Ctrl+Alt+F9), save, and re-upload before trusting this data.
                    </p>
                    <ul className="mt-3 space-y-1 text-xs text-amber-100">
                      {dataQualityWarnings.map(w => (
                        <li key={w.column}>
                          <span className="font-semibold">{w.column}</span>: {Math.round(w.prevPct * 100)}% populated last time → {Math.round(w.currentPct * 100)}% now
                        </li>
                      ))}
                    </ul>
                  </div>
                  <button
                    onClick={() => setDataQualityWarnings([])}
                    className="text-amber-300 hover:text-amber-100 text-xs font-semibold flex-shrink-0"
                    title="Dismiss for this session"
                  >
                    ✕ Dismiss
                  </button>
                </div>
              </section>
            )}
            <section className="rounded-[32px] border border-white/10 bg-white/5 p-8 shadow-[0_24px_120px_-80px_rgba(0,0,0,0.55)] backdrop-blur-xl">
              <div className="flex flex-col gap-6 lg:flex-row lg:items-end lg:justify-between">
                <div className="max-w-2xl">
                  <p className="text-sm uppercase tracking-[0.4em] text-emerald-300/80">
                    Welcome back, team
                  </p>
                  <h2 className="mt-4 text-4xl font-semibold text-white">
                    Let's get to work!
                  </h2>
                  <div className="mt-4">
                    <WeatherWidget />
                  </div>
                </div>

                <div className="flex flex-row items-center gap-5">
                  <NebraskaWidget
                    hopDetails={hopDetails}
                    onOpenModal={(title, hops) => { setModalTitle(title); setModalHops(hops); setShowModal(true) }}
                  />
                  <img
                    src="/hylian-crest.png"
                    alt="Hylian Crest"
                    className="w-64 h-auto"
                    style={{
                      filter: 'invert(72%) sepia(98%) saturate(346%) hue-rotate(106deg) brightness(95%) contrast(88%)'
                    }}
                  />
                </div>
              </div>
            </section>

            {pmOptions.length > 1 && (
              <div className="flex gap-2 mb-4 flex-wrap items-center">
                <span className="text-gray-500 text-xs font-semibold">Nokia PM:</span>
                {pmOptions.map(pm => (
                  <button key={pm} onClick={() => setPmFilter(pm)}
                    className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${pmFilter === pm ? 'bg-blue-600 text-white' : 'bg-gray-800 text-gray-300 hover:bg-gray-700'}`}>
                    {pm}
                  </button>
                ))}
              </div>
            )}

            {filteredKpis && (
              <div className="space-y-3 mb-6">
                {/* Row 1 — Program Health */}
                <div className="grid grid-cols-2 md:grid-cols-7 gap-3">
                  {[
                    { label: 'Total HOPs', value: filteredKpis!.totalHops, color: 'text-white', sub: 'DON 444 program', filter: () => true },
                    { label: 'NTP Complete', value: filteredKpis!.ntpComplete, color: 'text-green-400', sub: `${Math.round(filteredKpis!.ntpComplete/filteredKpis!.totalHops*100)}% of program`, filter: (h: typeof hopDetails[0]) => h.hasNtp },
                    { label: 'Materials Received', value: filteredKpis!.materialsReceived, color: 'text-green-400', sub: `${Math.round(filteredKpis!.materialsReceived/filteredKpis!.totalHops*100)}% of program`, filter: (h: typeof hopDetails[0]) => h.hasMat },
                    { label: 'Starts to Date', value: filteredKpis!.startsToDate, color: 'text-blue-400', sub: 'MS15 A confirmed', filter: (h: typeof hopDetails[0]) => !!h.ms15a },
                    { label: 'Completes to Date', value: filteredKpis!.completesToDate, color: 'text-teal-400', sub: 'MS16 A confirmed', filter: (h: typeof hopDetails[0]) => h.complete },
                  ].map(({ label, value, color, sub, filter }) => (
                    <div key={label} onClick={() => openModal(label, filter)}
                      className="bg-gray-900 rounded-xl border border-gray-700 p-3 text-center cursor-pointer hover:border-blue-500 hover:bg-gray-800 transition-all">
                      <p className="text-gray-500 text-xs">{label}</p>
                      <p className={`text-2xl font-bold ${color}`}>{value}</p>
                      <p className="text-gray-600 text-xs mt-1">{sub}</p>
                    </div>
                  ))}
                  {/* Consolidated FC/Act combo tiles — Starts on the left, Complete on the
                      right, each showing "forecast/actual" as one number pair instead of
                      two separate tiles. Same color convention as the rest of the row
                      (FC = yellow, Act = emerald); clicking either opens the combined
                      FC-or-Act list for that milestone. */}
                  {(() => {
                    const monthName = new Date().toLocaleString('default', { month: 'long' })
                    return (
                      <>
                        <div
                          onClick={() => openModal(`${monthName} FC/Act Starts`, (h: typeof hopDetails[0]) => h.currentMonthFcStart || h.currentMonthActStart)}
                          className="bg-gray-900 rounded-xl border border-gray-700 p-3 text-center cursor-pointer hover:border-blue-500 hover:bg-gray-800 transition-all">
                          <p className="text-gray-500 text-xs">{monthName} FC/Act Starts</p>
                          <p className="text-2xl font-bold">
                            <span className="text-yellow-400">{filteredKpis!.currentMonthFcStart}</span>
                            <span className="text-gray-600">/</span>
                            <span className="text-emerald-400">{filteredKpis!.currentMonthActStart}</span>
                          </p>
                          <p className="text-gray-600 text-xs mt-1">MS15 F / MS15 A this month</p>
                        </div>
                        <div
                          onClick={() => openModal(`${monthName} FC/Act Complete`, (h: typeof hopDetails[0]) => h.currentMonthFc || h.currentMonthAct)}
                          className="bg-gray-900 rounded-xl border border-gray-700 p-3 text-center cursor-pointer hover:border-blue-500 hover:bg-gray-800 transition-all">
                          <p className="text-gray-500 text-xs">{monthName} FC/Act Complete</p>
                          <p className="text-2xl font-bold">
                            <span className="text-yellow-400">{filteredKpis!.currentMonthFcComplete}</span>
                            <span className="text-gray-600">/</span>
                            <span className="text-emerald-400">{filteredKpis!.currentMonthActComplete}</span>
                          </p>
                          <p className="text-gray-600 text-xs mt-1">MS16 F / MS16 A this month</p>
                        </div>
                      </>
                    )
                  })()}
                </div>

                {/* Row 2 — Needs Action Today */}
                <div className="grid grid-cols-2 md:grid-cols-5 gap-3">
                  {[
                    { label: 'Active Sites', value: filteredKpis!.activeNow, color: 'text-blue-400', sub: 'crews on site now', filter: (h: typeof hopDetails[0]) => h.inProgress },
                    { label: 'Over 18 Days', value: filteredKpis!.over18d, color: filteredKpis!.over18d > 0 ? 'text-red-400' : 'text-green-400', sub: 'past target duration', filter: (h: typeof hopDetails[0]) => h.over18d },
                    { label: 'Starting This Week', value: filteredKpis!.startingThisWeek, color: 'text-orange-400', sub: '0–7 days out', filter: (h: typeof hopDetails[0]) => h.startingThisWeek },
                    { label: 'NTP Urgent', value: filteredKpis!.ntpUrgent, color: filteredKpis!.ntpUrgent > 0 ? 'text-red-400' : 'text-green-400', sub: 'missing NTP ≤14d', filter: (h: typeof hopDetails[0]) => h.ntpUrgent },
                    { label: 'SPO Requested', value: filteredKpis!.spoRequested, color: 'text-blue-400', sub: 'requested — pending SPO creation', filter: (h: typeof hopDetails[0]) => h.spoRequested },
                  ].map(({ label, value, color, sub, filter }) => (
                    <div key={label} onClick={() => openModal(label, filter)}
                      className="bg-gray-900 rounded-xl border border-gray-700 p-3 text-center cursor-pointer hover:border-blue-500 hover:bg-gray-800 transition-all">
                      <p className="text-gray-500 text-xs">{label}</p>
                      <p className={`text-2xl font-bold ${color}`}>{value}</p>
                      <p className="text-gray-600 text-xs mt-1">{sub}</p>
                    </div>
                  ))}
                </div>

                {/* Row 3 — Actions */}
                <div className="grid grid-cols-2 md:grid-cols-6 gap-3">
                  {[
                    { label: 'Needs SPO Requested', value: filteredKpis!.needsSpoRequest, color: filteredKpis!.needsSpoRequest > 0 ? 'text-yellow-400' : 'text-green-400', sub: 'CPO in hand — request the SPO', filter: (h: typeof hopDetails[0]) => h.needsSpoRequest },
                    { label: 'Pending CPO', value: filteredKpis!.pendingCpo, color: filteredKpis!.pendingCpo > 0 ? 'text-red-400' : 'text-green-400', sub: 'no CPO yet', filter: (h: typeof hopDetails[0]) => h.pendingCpo },
                    { label: 'Material Watch', value: filteredKpis!.materialWatch, color: filteredKpis!.materialWatch > 0 ? 'text-orange-400' : 'text-green-400', sub: 'no mat ≤14d to start', filter: (h: typeof hopDetails[0]) => h.materialWatch },
                    { label: OVERDUE_TITLE, value: filteredDetails.filter(h => h.overdue.length > 0).length, color: filteredDetails.some(h => h.overdue.length > 0) ? 'text-red-400' : 'text-green-400', sub: 'HOPs with a past-due milestone', filter: (h: typeof hopDetails[0]) => h.overdue.length > 0 },
                    { label: 'Vendor Conflicts', value: filteredKpis!.vendorConflicts, color: filteredKpis!.vendorConflicts > 0 ? 'text-red-400' : 'text-green-400', sub: 'Samsung/ITW on site at start', filter: (h: typeof hopDetails[0]) => h.vendorConflict },
                    { label: 'Open Actions', value: filteredKpis!.openActions, color: 'text-blue-400', sub: 'from HOP Readiness', filter: () => false },
                  ].map(({ label, value, color, sub, filter }) => (
                    <div key={label} onClick={() => openModal(label, filter)}
                      className="bg-gray-900 rounded-xl border border-gray-700 p-3 text-center cursor-pointer hover:border-blue-500 hover:bg-gray-800 transition-all">
                      <p className="text-gray-500 text-xs">{label}</p>
                      <p className={`text-2xl font-bold ${color}`}>{value}</p>
                      <p className="text-gray-600 text-xs mt-1">{sub}</p>
                    </div>
                  ))}
                </div>
              </div>
            )}

              {/* Today's Focus */}
              {filteredKpis && (
                <div className="mb-6">
                  <div className="flex items-center gap-3 mb-3">
                    <div className="h-px bg-gray-700 flex-1" />
                    <span className="text-gray-500 text-xs font-semibold tracking-widest uppercase">
                      Today&apos;s Focus — {new Date().toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}
                    </span>
                    <div className="h-px bg-gray-700 flex-1" />
                  </div>

                  {/* Updates Button */}
                  <div className="flex justify-end mb-3">
                    <button onClick={() => setShowUpdatesPanel(!showUpdatesPanel)}
                      className="bg-gray-800 hover:bg-gray-700 border border-gray-600 text-white px-4 py-2 rounded-lg text-sm font-semibold flex items-center gap-2">
                      📝 Today&apos;s Updates ({Object.keys(focusChecks).length} completed)
                    </button>
                  </div>

                  {/* Updates Panel */}
                  {showUpdatesPanel && (
                    <div className="bg-gray-900 border border-gray-700 rounded-xl p-5 mb-4">
                      <div className="flex items-center justify-between mb-4">
                        <h3 className="text-white font-bold">📝 Today&apos;s Updates — {new Date().toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' })}</h3>
                        <button onClick={copyUpdates}
                          className="bg-teal-600 hover:bg-teal-700 text-white text-xs px-3 py-2 rounded font-semibold">
                          📋 Copy All Completed
                        </button>
                      </div>
                      {Object.keys(focusChecks).length === 0 && (
                        <p className="text-gray-500 text-sm">No completed items yet today — check off items as you action them below.</p>
                      )}
                      <div className="space-y-2">
                        {/* Open Actions excluded here — checking one off now
                            removes it from the list immediately (see
                            toggleOpenAction) rather than staying visible
                            struck-through, so it has nothing to show in a
                            "what did I complete today" summary. */}
                        {focusItems.filter(item => item.value > 0 && item.label !== 'Open Actions').map(item => (
                          <div key={item.label}>
                            {item.getItems().map(h => {
                              const compositeKey = `${h.hop}-${item.type}`
                              const isChecked = !!focusChecks[compositeKey]
                              const history = focusHistory[compositeKey] || []
                              const latest = history[history.length - 1]?.text
                              return (
                                <div key={compositeKey} className={`flex items-center gap-3 p-2 rounded-lg ${isChecked ? 'opacity-60' : ''}`}>
                                  <input type="checkbox" checked={isChecked}
                                    onChange={() => toggleFocusItem(h.hop, item.type)}
                                    className="w-4 h-4 cursor-pointer accent-green-500" />
                                  <span className={`text-sm flex-1 ${isChecked ? 'line-through text-gray-500' : 'text-white'}`}>{h.hop}</span>
                                  <span className="text-gray-500 text-xs">{item.label}</span>
                                  {isChecked && latest && (
                                    <span className="text-green-400 text-xs">✓ {latest}</span>
                                  )}
                                </div>
                              )
                            })}
                          </div>
                        ))}
                      </div>
                    </div>
                  )}

                  {/* Focus Items */}
                  <div className="flex flex-col gap-2">
                    {/* PM Updates — consolidated edit log from Tracker, CM View,
                        and GC Call View (app/lib/pendingUpdates.ts). Always shown
                        (unlike the items below, which hide at zero) so it's a
                        stable entry point to the combined list right on the
                        dashboard, on top of Needs Attention Now. */}
                    <div>
                      <div
                        onClick={() => setExpandedFocusItem(expandedFocusItem === 'PM Updates' ? null : 'PM Updates')}
                        className={`flex items-center justify-between bg-gray-900 border rounded-xl px-5 py-3 cursor-pointer transition-all ${pendingUpdates.filter(u => !u.completed).length > 0 ? 'border-amber-700 hover:border-amber-500' : 'border-gray-700 hover:border-gray-600'}`}>
                        <div className="flex items-center gap-3">
                          <span className="text-lg">📋</span>
                          <div>
                            <span className="text-white text-sm font-semibold">PM Updates</span>
                            <span className="text-gray-500 text-xs ml-2">consolidated from Tracker, CM View &amp; GC Call View</span>
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <span className={`text-xl font-bold ${pendingUpdates.filter(u => !u.completed).length > 0 ? 'text-amber-400' : 'text-gray-500'}`}>{pendingUpdates.filter(u => !u.completed).length}</span>
                          <span className="text-gray-600 text-xs">open</span>
                          <span className="text-gray-500 text-sm">{expandedFocusItem === 'PM Updates' ? '▲' : '▼'}</span>
                        </div>
                      </div>

                      {expandedFocusItem === 'PM Updates' && (
                        <div className="bg-amber-50 border border-t-0 border-amber-300 rounded-b-xl p-4">
                          {pendingUpdates.length === 0 ? (
                            <p className="text-amber-800 text-sm text-center py-2">No pending updates — nothing logged in Tracker, CM View, or GC Call View today.</p>
                          ) : (
                            <>
                              <div className="flex items-center justify-end mb-3 gap-2 flex-wrap">
                                <input
                                  type="text"
                                  placeholder="Search HOP or field..."
                                  value={pmUpdatesSearch}
                                  onChange={(e) => setPmUpdatesSearch(e.target.value)}
                                  className="bg-white border border-amber-300 text-amber-900 text-xs rounded px-2 py-1 w-44 focus:outline-none focus:border-amber-500"
                                />
                                <button onClick={() => setPmUpdatesSort(prev => prev === 'field' ? 'hop' : 'field')}
                                  className="bg-amber-200 hover:bg-amber-300 text-amber-900 text-xs px-3 py-1 rounded font-semibold">
                                  Sort by {pmUpdatesSort === 'field' ? 'Field ↑' : 'HOP ↑'}
                                </button>
                              </div>
                              <div className="overflow-x-auto">
                                <table className="w-full text-sm">
                                  <thead>
                                    <tr className="text-amber-700 text-xs">
                                      <th className="text-left p-2">Done</th>
                                      <th className="text-left p-2">From</th>
                                      <th className="text-left p-2">HOP</th>
                                      <th className="text-left p-2">Field</th>
                                      <th className="text-left p-2">Old Value</th>
                                      <th className="text-left p-2">New Value</th>
                                      <th className="text-left p-2">Logged At</th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {[...pendingUpdates]
                                      .filter(u => {
                                        if (!pmUpdatesSearch) return true
                                        const q = pmUpdatesSearch.toLowerCase()
                                        return u.hop.toLowerCase().includes(q) || u.field.toLowerCase().includes(q)
                                      })
                                      .sort((a, b) => pmUpdatesSort === 'field' ? a.field.localeCompare(b.field) : a.hop.localeCompare(b.hop))
                                      .map(u => (
                                        <tr key={`${u.source}-${u.hop}-${u.field}-${u.timestamp}`} className={`border-t border-amber-200 ${u.completed ? 'opacity-40' : ''}`}>
                                          <td className="p-2">
                                            <input type="checkbox" checked={u.completed || false}
                                              onChange={() => togglePendingUpdateCompleted(u.hop, u.field, u.timestamp)}
                                              className="w-4 h-4 cursor-pointer accent-green-600" />
                                          </td>
                                          <td className="p-2">
                                            <span className={`text-xs font-semibold px-2 py-0.5 rounded-full whitespace-nowrap ${SOURCE_BADGE_CLASSES[u.source]}`}>
                                              {SOURCE_LABELS[u.source]}
                                            </span>
                                          </td>
                                          <td className={`p-2 font-semibold ${u.completed ? 'line-through text-gray-500' : 'text-gray-900'}`}>{u.hop}</td>
                                          <td className={`p-2 ${u.completed ? 'line-through text-gray-500' : 'text-amber-800'}`}>{u.field}</td>
                                          <td className="p-2 text-gray-500">{u.oldValue || '—'}</td>
                                          <td className={`p-2 font-bold ${u.completed ? 'text-gray-500' : 'text-green-700'}`}>{u.newValue}</td>
                                          <td className="p-2 text-gray-500">{new Date(u.timestamp).toLocaleString()}</td>
                                        </tr>
                                      ))}
                                  </tbody>
                                </table>
                              </div>
                              <div className="mt-4 flex gap-3">
                                <button onClick={clearCompletedPendingUpdates} className="bg-green-700 hover:bg-green-600 text-white px-4 py-2 rounded text-sm font-semibold">
                                  ✅ Clear Completed
                                </button>
                                <button onClick={clearAllPendingUpdates} className="bg-gray-600 hover:bg-gray-500 text-white px-4 py-2 rounded text-sm">
                                  🗑 Clear All
                                </button>
                              </div>
                            </>
                          )}
                        </div>
                      )}
                    </div>

                    {focusItems.filter(item => item.value > 0).map(item => (
                      <div key={item.label}>
                        <div
                          onClick={() => {
                            setFocusModal(focusModal?.label === item.label ? null : { label: item.label, items: item.getItems() })
                            setExpandedFocusItem(expandedFocusItem === item.label ? null : item.label)
                          }}
                          className={`flex items-center justify-between bg-gray-900 border rounded-xl px-5 py-3 cursor-pointer transition-all ${item.color}`}>
                          <div className="flex items-center gap-3">
                            <span className="text-lg">{item.emoji}</span>
                            <div>
                              <span className="text-white text-sm font-semibold">{item.label}</span>
                              <span className="text-gray-500 text-xs ml-2">{item.sub}</span>
                            </div>
                          </div>
                          <div className="flex items-center gap-2">
                            <span className={`text-xl font-bold ${item.valueColor}`}>{item.value}</span>
                            <span className="text-gray-600 text-xs">{item.unit}</span>
                            <span className="text-gray-500 text-sm">{expandedFocusItem === item.label ? '▲' : '▼'}</span>
                          </div>
                        </div>

                        {/* Reshaped into a plain to-do list, 11/2026 (CJ:
                            "I don't use much in the updates in those
                            dropdowns") — dropped the per-item comment
                            input/save button neither of these two items
                            got much use out of. Open Actions checks off
                            the real hop_actions row and disappears from
                            the list immediately; Needs Attention Now stays
                            checked (durable, not a daily reset) with a
                            strikethrough instead of vanishing, since it's
                            still useful to see what you already handled
                            today without the item re-litigating itself. */}
                        {expandedFocusItem === item.label && (
                          <div className="bg-gray-900 border border-t-0 border-gray-700 rounded-b-xl p-4 space-y-2">
                            {item.label === 'Open Actions' && openActionsData.map(a => (
                              <div key={a.id} className="flex items-center gap-3 bg-gray-800 rounded-lg p-3">
                                <input type="checkbox" checked={false}
                                  onChange={() => toggleOpenAction(a.id)}
                                  className="w-4 h-4 cursor-pointer accent-green-500" />
                                <span className="text-sm font-semibold text-white flex-1">{a.hop_name}</span>
                                <span className="text-xs text-gray-500 bg-gray-700 px-2 py-0.5 rounded">{a.action_type}</span>
                                <span className="text-xs text-gray-500">{a.action_text}</span>
                              </div>
                            ))}
                            {item.label !== 'Open Actions' && item.getItems().map(h => {
                              const compositeKey = `${h.hop}-${item.type}`
                              const isChecked = !!focusChecks[compositeKey]
                              return (
                                <div key={compositeKey} className={`flex items-center gap-3 bg-gray-800 rounded-lg p-3 ${isChecked ? 'opacity-50' : ''}`}>
                                  <input type="checkbox" checked={isChecked}
                                    onChange={() => toggleFocusItem(h.hop, item.type)}
                                    className="w-4 h-4 cursor-pointer accent-green-500" />
                                  <div className="flex-1 flex items-center gap-2 flex-wrap">
                                    <span className={`text-sm font-semibold ${isChecked ? 'line-through text-gray-500' : 'text-white'}`}>{h.hop}</span>
                                    <span className="text-gray-400 text-xs">{h.gc}</span>
                                    {h.daysOut !== null && !h.inProgress && <span className={`text-xs font-bold ${h.daysOut <= 7 ? 'text-red-400' : 'text-yellow-400'}`}>{h.daysOut}d out</span>}
                                    {!h.hasNtp && <span className="bg-red-900 text-red-200 text-xs px-2 py-0.5 rounded-full">NTP ✗</span>}
                                    {!h.hasMat && <span className="bg-orange-900 text-orange-200 text-xs px-2 py-0.5 rounded-full">Mat ✗</span>}
                                    {h.ntpWaitingOn && <span className="text-gray-500 text-xs">Waiting: {h.ntpWaitingOn.slice(0,40)}</span>}
                                  </div>
                                </div>
                              )
                            })}
                          </div>
                        )}
                      </div>
                    ))}

                    {/* Missing Decom Tracking — always shown; deliberately ignores pmFilter, all Nokia PMs */}
                    <div>
                      <div
                        onClick={() => setExpandedFocusItem(expandedFocusItem === 'Missing Decom Tracking' ? null : 'Missing Decom Tracking')}
                        className={`flex items-center justify-between bg-gray-900 border rounded-xl px-5 py-3 cursor-pointer transition-all ${missingDecomSites.length > 0 ? 'border-red-800 hover:border-red-600' : 'border-gray-700 hover:border-gray-600'}`}>
                        <div className="flex items-center gap-3">
                          <span className="text-lg">⚠️</span>
                          <div>
                            <span className="text-white text-sm font-semibold">Missing Decom Tracking</span>
                            <span className="text-gray-500 text-xs ml-2">construction complete, no decom tracker entry — all PMs</span>
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <span className={`text-xl font-bold ${missingDecomSites.length > 0 ? 'text-red-400' : 'text-gray-500'}`}>{missingDecomSites.length}</span>
                          <span className="text-gray-600 text-xs">sites</span>
                          <span className="text-gray-500 text-sm">{expandedFocusItem === 'Missing Decom Tracking' ? '▲' : '▼'}</span>
                        </div>
                      </div>

                      {expandedFocusItem === 'Missing Decom Tracking' && (
                        <div className="bg-gray-900 border border-t-0 border-gray-700 rounded-b-xl p-4 space-y-2">
                          {missingDecomSites.length === 0 && (
                            <p className="text-green-400 text-sm text-center py-2">✅ All completed sites are tracked in the decom file</p>
                          )}
                          {missingDecomSites.map(m => {
                            const actionType = 'missing-decom'
                            const compositeKey = `${m.hop}-${actionType}`
                            const isChecked = !!focusChecks[compositeKey]
                            const history = focusHistory[compositeKey] || []
                            return (
                              <div key={`${m.pathId || m.hop}-${m.siteName}`} className={`bg-gray-800 rounded-lg p-3 ${isChecked ? 'opacity-50' : ''}`}>
                                <div className="flex items-center gap-2 mb-2 flex-wrap">
                                  <span className={`text-sm font-semibold ${isChecked ? 'line-through text-gray-500' : 'text-white'}`}>{m.hop}</span>
                                  <span className="text-gray-400 text-xs">{m.pathId || '—'}</span>
                                  <span className="text-gray-400 text-xs">{m.gc}</span>
                                  <span className="text-gray-400 text-xs">{m.nokiaPm}</span>
                                  <span className="text-gray-400 text-xs">CX: {fmtDecomDate(m.ms16a) || '—'}</span>
                                  <span className="bg-red-900 text-red-200 text-xs px-2 py-0.5 rounded-full font-bold">{m.daysElapsed}d since complete</span>
                                </div>
                                {history.length > 0 && (
                                  <div className="mb-2">
                                    <p className="text-gray-500 text-xs font-semibold mb-0.5">📋 History</p>
                                    {history.map((entry, i) => (
                                      <p key={i} className="text-gray-500 text-xs">{entry.date.split('/').slice(0, 2).join('/')}: {entry.text}</p>
                                    ))}
                                  </div>
                                )}
                                <div className="flex items-center gap-2 mt-1">
                                  <input type="text" placeholder="What did you do? Add note..."
                                    value={focusCommentInput[compositeKey] || ''}
                                    onChange={(e) => setFocusCommentInput(prev => ({ ...prev, [compositeKey]: e.target.value }))}
                                    onKeyDown={(e) => { if (e.key === 'Enter') saveComment(m.hop, actionType) }}
                                    className="flex-1 bg-gray-700 text-white text-xs rounded px-2 py-1 border border-gray-600 focus:outline-none focus:border-blue-500"
                                  />
                                  <button onClick={() => saveComment(m.hop, actionType)}
                                    className="bg-blue-700 hover:bg-blue-600 text-white text-xs px-3 py-1 rounded font-semibold whitespace-nowrap">
                                    💾 Save
                                  </button>
                                  <input type="checkbox" checked={isChecked}
                                    onChange={() => toggleFocusItem(m.hop, actionType)}
                                    className="w-4 h-4 cursor-pointer accent-green-500" />
                                </div>
                              </div>
                            )
                          })}
                        </div>
                      )}
                    </div>

                    {focusItems.filter(item => item.value > 0).length === 0 && (
                      <div className="bg-gray-900 border border-gray-700 rounded-xl px-5 py-4 text-center">
                        <p className="text-green-400 text-sm font-semibold">✅ Nothing urgent today — you&apos;re ahead of the program</p>
                      </div>
                    )}
                  </div>

                  {/* GR Ready to Release */}
                  {grLoaded && (
                    <div className="mt-2">
                      <div
                        onClick={() => setGrExpanded(!grExpanded)}
                        className={`flex items-center justify-between bg-gray-900 border rounded-xl px-5 py-3 cursor-pointer transition-all ${grReady.length > 0 ? 'border-orange-800 hover:border-orange-600' : 'border-gray-700 hover:border-gray-500'}`}>
                        <div className="flex items-center gap-3">
                          <span className="text-lg">💰</span>
                          <div>
                            <span className="text-white text-sm font-semibold">GR Ready to Release</span>
                            <span className="text-gray-500 text-xs ml-2">GR / Invoicing releases needing action</span>
                          </div>
                        </div>
                        <div className="flex items-center gap-2">
                          <span className={`text-xl font-bold ${grReady.length > 0 ? 'text-orange-400' : 'text-gray-500'}`}>{grReady.length}</span>
                          <span className="text-gray-600 text-xs">HOPs</span>
                          <span className="text-gray-500 text-sm">{grExpanded ? '▲' : '▼'}</span>
                        </div>
                      </div>

                      {grExpanded && (
                        <div className="bg-gray-900 border border-t-0 border-gray-700 rounded-b-xl p-4">
                          <div className="flex gap-2 mb-3">
                            {([
                              { value: 'all', label: 'Show All' },
                              { value: 'base', label: 'Base POs Only' },
                              { value: 'cr', label: 'CRs Only' },
                            ] as const).map(o => (
                              <button key={o.value} onClick={() => setGrRowTypeFilter(o.value)}
                                className={`px-3 py-1 rounded-lg text-xs font-semibold transition-all ${grRowTypeFilter === o.value ? 'bg-blue-600 text-white' : 'bg-gray-800 text-gray-300 hover:bg-gray-700'}`}>
                                {o.label}
                              </button>
                            ))}
                          </div>
                          {grReady.length === 0 ? (
                            <p className="text-gray-500 text-sm">No GR releases pending right now</p>
                          ) : (
                            <div className="overflow-x-auto">
                              <div className="flex justify-end mb-2">
                                <select value={grSortBy} onChange={(e) => setGrSortBy(e.target.value as GrSortOption)}
                                  className="bg-gray-800 border border-gray-600 text-white text-xs rounded px-2 py-1">
                                  {GR_SORT_OPTIONS.map(o => <option key={o.value} value={o.value}>Sort: {o.label}</option>)}
                                </select>
                              </div>
                              <table className="w-full text-xs">
                                <thead>
                                  <tr className="bg-gray-800 text-gray-400">
                                    <th className="text-left p-2">HOP</th>
                                    <th className="text-left p-2">GC</th>
                                    <th className="text-left p-2">SPO Number</th>
                                    <th className="text-left p-2">SOG Name</th>
                                    <th className="text-left p-2">SPO Value</th>
                                    <th className="text-left p-2">Trigger Date</th>
                                    <th className="text-left p-2">Done</th>
                                    <th className="text-left p-2">Comment</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {grReady.map(r => {
                                    const sogSlug = (r.sogName || 'CR').trim().replace(/\s+/g, '_').replace(/[^a-zA-Z0-9_]/g, '')
                                    const actionType = `gr-${sogSlug}`
                                    const compositeKey = `${r.hop}-${actionType}`
                                    const isChecked = !!focusChecks[compositeKey]
                                    const history = focusHistory[compositeKey] || []
                                    return (
                                      <tr key={compositeKey} className={`border-t border-gray-800 ${isChecked ? 'opacity-50' : ''}`}>
                                        <td className={`p-2 font-semibold whitespace-nowrap ${isChecked ? 'line-through text-gray-500' : 'text-white'}`}>{r.hopDisplay}</td>
                                        <td className="p-2 text-gray-400 whitespace-nowrap">{r.gc}</td>
                                        <td className="p-2 text-gray-400 whitespace-nowrap">{r.spoNumber || '—'}</td>
                                        <td className="p-2 text-gray-400 whitespace-nowrap">{r.sogName || 'CR'}</td>
                                        <td className="p-2 text-gray-400 whitespace-nowrap">{fmtMoney(r.spoValue)}</td>
                                        <td className="p-2 text-gray-400 whitespace-nowrap">{r.triggerDate || '—'}</td>
                                        <td className="p-2">
                                          <input type="checkbox" checked={isChecked}
                                            onChange={() => toggleFocusItem(r.hop, actionType)}
                                            className="w-4 h-4 cursor-pointer accent-green-500" />
                                        </td>
                                        <td className="p-2">
                                          {history.length > 0 && (
                                            <div className="mb-1">
                                              <p className="text-gray-500 text-xs font-semibold">📋 History</p>
                                              {history.map((entry, i) => (
                                                <p key={i} className="text-gray-500 text-xs">{entry.date.split('/').slice(0, 2).join('/')}: {entry.text}</p>
                                              ))}
                                            </div>
                                          )}
                                          <div className="flex gap-1">
                                            <input type="text" placeholder="Note..."
                                              value={focusCommentInput[compositeKey] || ''}
                                              onChange={(e) => setFocusCommentInput(prev => ({ ...prev, [compositeKey]: e.target.value }))}
                                              onKeyDown={(e) => { if (e.key === 'Enter') saveComment(r.hop, actionType) }}
                                              className="w-40 bg-gray-700 text-white text-xs rounded px-2 py-1 border border-gray-600 focus:outline-none focus:border-blue-500" />
                                            <button onClick={() => saveComment(r.hop, actionType)}
                                              className="text-xs bg-blue-700 hover:bg-blue-600 text-white px-2 py-1 rounded">💾</button>
                                          </div>
                                        </td>
                                      </tr>
                                    )
                                  })}
                                </tbody>
                              </table>
                            </div>
                          )}
                          {grAwareness.length > 0 && (
                            <p className="text-gray-600 text-xs mt-3">
                              👁 Unclassified SOG Tier: {grAwareness.length} HOPs · {fmtMoneyShort(grAwareness.reduce((s, r) => s + r.spoValue, 0))} total · awareness only
                            </p>
                          )}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}
          </main>
        </div>
      </div>

      {/* KPI Drill-Down Modal — sortable/filterable per column, see HopsModal above */}
      {showModal && (
        <HopsModal
          title={modalTitle}
          hops={modalHops}
          onClose={() => setShowModal(false)}
          footer={
            modalTitle === 'Needs SPO Requested' ? <SpoBatchForHops hopNames={modalHops.map(h => h.hop)} />
              : modalTitle === 'Material Watch' ? <MaterialWatchEmailBar hops={modalHops} trackerRawRows={trackerRawRows} />
              : modalTitle === 'NTP Urgent' ? <NtpUrgentEmailBar hops={modalHops} />
              : modalTitle === 'Vendor Conflicts' ? <VendorConflictEmailBar hops={modalHops} />
              : modalTitle === 'Pending CPO' ? <PendingCpoEmailBar hops={modalHops} trackerRawRows={trackerRawRows} />
              : modalTitle === OVERDUE_TITLE ? <OverdueMilestonesEmailBar hops={modalHops} />
              : undefined
          }
        />
      )}
    </div>
  );
}
