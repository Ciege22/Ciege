'use client'

export const dynamic = 'force-dynamic'

import { useState, useEffect, useRef, useMemo, useCallback } from 'react'
import { useIsAuthenticated } from '@azure/msal-react'
import { supabase } from '../lib/supabase'
import { parseDateAny } from '../lib/grTracker'
import { ProgramSettings, DEFAULT_PROGRAM, loadProgramSettings, crewCountForGc } from '../lib/settings'
import BackToDashboard from '../components/BackToDashboard'
import MicrosoftLogin from '../components/MicrosoftLogin'
import SharePointSourceLine from '../components/SharePointSourceLine'
import { useSharePointFile } from '../components/SharePointDataProvider'
import { PendingUpdate, SOURCE_LABELS, SOURCE_BADGE_CLASSES, loadPendingUpdates, persistPendingUpdates, upsertPendingUpdate } from '../lib/pendingUpdates'

const NAVY = '#124191'
const AMBER = '#FFF3CD'
const ALT_ROW = '#F7F8FA'
const SELECTED_ROW = '#DCEAFB'

// Virtualization tuning — fixed row height lets us compute the visible window
// from scrollTop with simple arithmetic instead of measuring the DOM.
const ROW_HEIGHT = 36

// Blockers column chips (NTP A / Material A / SPO Issued) — green ✓ done,
// red ✗ missing, amber ⏳ SPO requested but not issued yet. All three done
// collapses to a single "Ready" chip.
type ChipState = 'ok' | 'bad' | 'wait'
interface BlockersInfo { parts: string[]; ntp: ChipState; mat: ChipState; spo: ChipState }
const CHIP_STYLE: Record<ChipState, { bg: string; fg: string; icon: string }> = {
  ok:   { bg: '#DCFCE7', fg: '#166534', icon: '✓' },
  bad:  { bg: '#FEE2E2', fg: '#991B1B', icon: '✗' },
  wait: { bg: '#FEF3C7', fg: '#92400E', icon: '⏳' },
}
function BlockerChips({ info }: { info: BlockersInfo }) {
  const chip = (label: string, state: ChipState) => {
    const c = CHIP_STYLE[state]
    return (
      <span
        key={label}
        style={{ backgroundColor: c.bg, color: c.fg, display: 'inline-flex', alignItems: 'center', gap: 3, padding: '1px 7px', borderRadius: 10, fontSize: 11, fontWeight: 600, marginRight: 4 }}
      >
        <span aria-hidden="true">{c.icon}</span>{label}
      </span>
    )
  }
  if (info.ntp === 'ok' && info.mat === 'ok' && info.spo === 'ok') {
    const c = CHIP_STYLE.ok
    return <span style={{ color: c.fg, fontSize: 11, fontWeight: 600 }}>✓ Ready</span>
  }
  return <>{chip('NTP', info.ntp)}{chip('MAT', info.mat)}{chip('SPO', info.spo)}</>
}
// Header row only — taller than ROW_HEIGHT so a full column name can wrap to
// two lines instead of truncating. Independent of ROW_HEIGHT/virtualization
// math on purpose: that math is driven by scrollTop/viewportSize, not by
// this row's height, so the sticky header can be any height without
// throwing off which body rows render.
const HEADER_HEIGHT = 56
const ROW_BUFFER = 10
const COL_BUFFER = 3

// First five columns are pinned in place while the rest scroll horizontally.
// Matched against normalized header names (see normHeader).
const FROZEN_COL_NAMES = ['HOP', 'Site Name', 'Path ID', 'New CM', 'General Contractor', 'Crew', 'Blockers']
// Subtle right-edge shadow that separates the frozen columns from the
// scrolling ones underneath them.
const FROZEN_SHADOW = '2px 0 4px -1px rgba(0,0,0,0.18)'

interface TrackerRowData {
  // Unique per physical site row — a HOP can span two site rows, so HOP alone
  // can't identify one (same convention as app/lib/decom.ts's DecomRow.rowKey:
  // Path ID first, falling back to Site Name + Site Number, then a row index).
  rowKey: string
  hop: string
  cells: unknown[]
}

// Consolidated with CM View and GC Call View's pending-updates list
// (app/lib/pendingUpdates.ts) — Tracker edits carry a `source: 'tracker'`
// tag and use the same PendingUpdate shape (rowKey/user are Tracker-only
// fields on that shared type).
type TrackerChange = PendingUpdate

interface TrackerView {
  name: string
  hiddenColumns: string[]
  // Optional so older saved views (created before this existed) still load
  // fine — selectView/editView fall back to "no filter, no sort" for them.
  columnFilters?: Record<string, ColumnFilterState>
  sortOrder?: { name: string; dir: ColSort }[]
}

// Per-column ("Excel style") filter state. `sort` drives the whole grid's row
// order (only one column may hold a sort at a time). `selectedValues === null`
// means "all values pass" — i.e. no value filtering on this column.
type ColSort = 'asc' | 'desc' | null
interface ColumnFilterState {
  sort: ColSort
  selectedValues: string[] | null
}

interface GridColumn {
  // -1 for the computed Blockers/Crew columns (see isBlockers/isCrew) —
  // neither has a backing cell in row.cells, so this index must never be
  // used to read one; every access path checks isBlockers/isCrew first.
  index: number
  name: string
  isHop: boolean
  isDate: boolean
  // Computed, read-only column showing why MS15 Implementation Start A
  // (CX Start Actual) hasn't happened yet — not backed by a raw sheet
  // column, so it's excluded from editing and derived on the fly via
  // blockersText() instead of row.cells[index].
  isBlockers: boolean
  // Per-HOP crew assignment — not a sheet column at all, and not part of
  // the pending-updates staging system either. It reads/writes the same
  // `crew-assign-{hop}` Supabase rows app/gc-call/page.tsx already uses,
  // so it's a live, immediately-persisted, two-way-synced field: edit it
  // here and it's what GC Call View shows next time that page loads, and
  // vice versa.
  isCrew: boolean
  // Per-row scratch note field, spliced in immediately before the real
  // "CX Notes:" column — not a sheet column, and unlike a normal cell edit
  // it doesn't overwrite anything: it's a running log (reuses the same
  // hop_call_notes table Pipeline/Decom/SCOP call notes use, keyed
  // `tracker-cx:{rowKey}`) so a comment jotted here while reviewing the
  // grid still stages a "CX Comment" entry on the Pending Updates panel —
  // that's what makes it into the master tracker later, without silently
  // clobbering whatever's already in the real CX Notes cell.
  isCxComments: boolean
  // The real sheet-backed "CX Notes:" column — still a normal editable
  // cell (index points at its real row.cells position), but also gets a
  // click-to-expand modal (see cxNotesModalRowKey) since this is a real,
  // often multi-line notes field that a single-line truncated cell with
  // only a hover tooltip makes hard to actually read or edit well. Bug fix,
  // 11/2026: CJ reported CX Notes "not populating" — the column was never
  // dropped (Tracker parses every column verbatim, unlike SPO/CR), but
  // with no click affordance and only a native hover tooltip, real content
  // in a 130px-wide truncated cell read as empty.
  isCxNotes: boolean
  width: number
}

interface CallNote {
  id: string
  hop_name: string
  note: string
  logged_at: string
}

// Three starter views, auto-created on first load if no saved views exist yet.
// "keep" lists are matched against normalized header names — anything not in
// the list gets hidden.
// The saved view the Tracker Grid opens on (CJ, 11/2026). If it doesn't
// exist (renamed/deleted) the grid falls back to Default.
const DEFAULT_VIEW_NAME = 'Main CX'

// Where the Tracker Grid's dragged column widths are remembered.
const COL_WIDTHS_LS_KEY = 'tracker-col-widths'
const COL_WIDTHS_ROW_ID = 'tracker-col-widths'

const STARTER_VIEW_DEFS: { name: string; keep: string[] }[] = [
  {
    name: 'Decom',
    keep: ['HOP', 'Path ID', 'Site Name', 'General Contractor', 'New CM', 'MS16 Implementation Ends A', 'NTP A', 'Material Received A'],
  },
  {
    name: 'Material Watch',
    keep: ['HOP', 'General Contractor', 'Material Forecast +4ish', 'Material Received A', 'NTP A', 'MS15 Implementation Start F'],
  },
  {
    name: 'Monthly Starts',
    keep: ['HOP', 'General Contractor', 'New CM', 'Nokia PM', 'POR Start', 'MS15 Implementation Start F', 'MS15 Implementation Start A', 'NTP A', 'Material Received A'],
  },
]

// Fixed column set + order for the HOP detail card (see hopCardHop below) —
// CJ's own curated list, independent of whichever grid View is active, so
// the card always shows the same thing regardless of what the grid is
// currently filtered/hidden to.
const HOP_CARD_COLUMNS: string[] = [
  'App Path ID', 'HOP', 'Path ID', 'Site Name', 'Site Number', 'Nokia PM', 'New CM',
  'General Contractor', 'Viaero Ops Field Ops', 'Phase Buckets', 'PCN Group',
  'Hardware CPO Received', 'Hardware CPO Received Date', 'Service CPO Received', 'Service CPO Received Date',
  'CX SPO Request', 'CX SPO issued', 'CX SPO Vendor', 'Material Forecast +4ish', 'Adeel Status',
  'Material Received A', 'NTP A', 'Nokia NTP', 'NTP Action Owner', 'NTP is waiting on',
  'Hop Deployment Method', 'Steel From', 'Material Current Location',
  'GC Material Pick-up (F)', 'GC Material Pick-up (A)',
  'ITW Schedule Start', 'ITW Schedule Complete', 'Allwave Schedule Start', 'Allwave Schedule Complete',
  'Samsung Schedule Start', 'Samsung Schedule Complete',
  'MS15 Implementation Start F', 'MS15 Implementation Start A', 'MS16 Implementation Ends F', 'MS16 Implementation Ends A',
  'One and Done', 'Decom Status', 'CX Notes:', 'Latt.', 'Long.',
]

// Long free-text values (CX Notes especially) get clamped to ~2 lines with a
// Show more/less toggle instead of forcing a long scroll on a phone — this is
// the length past which 2 lines at this card's width realistically overflow.
const CARD_LONG_TEXT_THRESHOLD = 110

// Some headers carry a leading/trailing apostrophe (an Excel "force text"
// formatting artifact — see Path ID / CX Notes: elsewhere in the app) — strip
// it uniformly so column matching (views, dedup) never trips on it.
function normHeader(h: unknown): string {
  return String(h ?? '').trim().replace(/^'+|'+$/g, '')
}

const DATE_COL_REGEX = /start|end|complete|date|ntp|material|mss|power|forecast|actual|issue|request/i

// Columns confirmed against the live tracker to hold real dates but whose
// names don't contain any DATE_COL_REGEX keyword (no safe generic keyword
// fits without over-matching unrelated columns — e.g. adding "approv"/
// "submit" broadly would also catch "Pre-Con CR Submitted", which holds
// plain "pending"/"NA" status text, not a date).
const EXTRA_DATE_COLUMN_NAMES = new Set([
  'Snap 9.16.26', 'Prelim CDs', 'Final CDs F', 'Final CDs A', 'SAs  A',
  'LLD Uploaded to QB', 'LLD Aproved', 'Work Package Uploaded to QB', 'Work Package Approved in QB',
  'Eng Docs Submitted F', 'Eng Docs Submitted A', 'Eng Docs Approved F', 'Eng Docs Approved A',
  'B2B Testing F', 'Post Cage Match CR Submitted',
])

// Free-text columns that happen to contain a date-ish keyword ("ntp",
// "material", "complete") and so falsely match DATE_COL_REGEX — every other
// page in this app already classifies these as text, never dates (see
// app/page.tsx, app/gc-call/page.tsx, app/cm-view/page.tsx, etc.). Treating
// them as date columns here was a real bug: cellDisplayValue's date-parse
// fallback only catches a value that fails to parse as a date at all — a
// free-text value that happens to be date-shaped (e.g. "Oct/26" parses as
// October 26 2001, "w/o 4/20" as April 20 2001) still "succeeds" as a JS
// Date via a wrong, coincidental year/day, and got displayed as that bogus
// date instead of the real text. Confirmed live: 'Pre-Con Complete' holds
// "w/o 4/20"/"complete", 'Material F'/'Material A' hold "Nov/26"-style
// month-only forecast text (distinct columns from "Material Received A").
const NON_DATE_COLUMN_NAMES = new Set([
  'NTP Action Owner', 'NTP is waiting on', 'Material Current Location',
  'Pre-Con Complete', 'Material F', 'Material A',
])

// 'NTP F' and 'NTP A' each appear TWICE in the live tracker at different
// column positions — the first occurrence is the real, full-date column used
// throughout the rest of the app; the second is a separate POR-summary block
// further right holding "Oct/26"-style month-only text (same coincidental-
// parse risk as above). Classification is name-based everywhere else in this
// file, so this is the one place position has to matter: only the first
// occurrence of either name counts as a date.
const DUPLICATE_NAME_DATE_ONLY_FIRST = new Set(['NTP F', 'NTP A'])

function isDateColumn(name: string, index: number, headers: string[]): boolean {
  if (NON_DATE_COLUMN_NAMES.has(name)) return false
  if (EXTRA_DATE_COLUMN_NAMES.has(name)) return true
  if (DUPLICATE_NAME_DATE_ONLY_FIRST.has(name) && headers.indexOf(name) !== index) return false
  return DATE_COL_REGEX.test(name)
}

// Computed "Blockers" column — flags why MS15 Implementation Start A (CX
// Start Actual) hasn't happened yet: NTP not issued, Material not received,
// SPO not issued. Same conditions/thresholds gc-call/page.tsx's getBlockers
// uses for pull-in readiness (hasNtp requires year >= 2025, hasMat requires
// year >= 2020), kept in sync so "blocker" means the same thing everywhere
// in the app. Computed per physical site row (not merged across a HOP's two
// rows) — consistent with this grid never merging rows anywhere else.
const BLOCKERS_COL_NAME = 'Blockers'

// Same crew-badge dropdown app/gc-call/page.tsx offers ('--' plus Crew 1..N),
// N being that GC's configured crew count (crewCountForGc) — mirrored here
// exactly so a HOP's crew assignment reads the same either place.
const CREW_COL_NAME = 'Crew'

const CX_COMMENTS_COL_NAME = 'CX Comments'
const CX_COMMENTS_KEY_PREFIX = 'tracker-cx:'

// Parses the full tracker snapshot with NO column subsetting — every column
// survives — and NO dedup-by-HOP either: a HOP can span two physical site
// rows with two different Site Names, and this grid shows both rather than
// silently picking one (unlike most other pages, which collapse to a single
// representative row per HOP). Deliberately does NOT filter by Nokia PM,
// since this grid is a program-wide utility, not scoped to one PM.
// Stable shared reference for "no SharePoint data yet" — a fresh {headers:
// [], trackerRows: []} literal every render would otherwise change identity
// on every poll of useSharePointFile, invalidating every memo/callback
// downstream that depends on headers/trackerRows for no reason.
const EMPTY_PARSED_TRACKER: { headers: string[]; trackerRows: TrackerRowData[] } = { headers: [], trackerRows: [] }

function parseAllTrackerRows(rows: unknown[][]): { headers: string[]; trackerRows: TrackerRowData[] } {
  let headerRowIdx = -1
  for (let i = 0; i < 10; i++) {
    const row = rows[i] as unknown[]
    if (row && row.some(c => normHeader(c) === 'HOP')) { headerRowIdx = i; break }
  }
  if (headerRowIdx === -1) return { headers: [], trackerRows: [] }

  const headers = (rows[headerRowIdx] as unknown[]).map(normHeader)
  const hopCol = headers.findIndex(h => h === 'HOP')
  const don444Col = headers.findIndex(h => h === 'DON 444')
  const pathIdCol = headers.findIndex(h => h === 'Path ID')
  const siteNameCol = headers.findIndex(h => h === 'Site Name')
  const siteNumberCol = headers.findIndex(h => h === 'Site Number')

  const trackerRows: TrackerRowData[] = []
  let rowCounter = 0
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i] as unknown[]
    if (!row) continue
    const don = normHeader(row[don444Col]).toUpperCase()
    if (don !== 'DON 444') continue
    const hop = normHeader(row[hopCol])
    if (!hop || hop === 'undefined') continue

    const pathId = pathIdCol >= 0 ? normHeader(row[pathIdCol]) : ''
    const siteName = siteNameCol >= 0 ? normHeader(row[siteNameCol]) : ''
    const siteNumber = siteNumberCol >= 0 ? normHeader(row[siteNumberCol]) : ''
    // Path ID names a PATH (both endpoints of a hop), not a single physical
    // site — a HOP's two site rows share the identical Path ID by design
    // (confirmed against live data: HOP "CO-ABBEY-CO-HOGBACK"'s two rows,
    // Site Name "CO-HOGBACK" and "CO-ABBEY", both carry Path ID
    // "0369<>0853"). Using Path ID alone as rowKey collided for roughly half
    // the sheet, and React's key-based reconciliation genuinely breaks under
    // duplicate keys — DOM rows from a larger previous render getting left
    // on screen instead of removed after a filter/sort/search shrinks the
    // result set, which is exactly the "grid doesn't match the filter"
    // symptom this caused. Site Name/Number differ between a hop's two rows
    // whenever either is populated, so combine everything available instead
    // of leaning on Path ID alone to disambiguate them.
    const rowKey = (siteName || siteNumber)
      ? `${pathId}|${siteName}|${siteNumber}`
      : (pathId || `${hop}-row-${rowCounter}`)
    rowCounter++

    trackerRows.push({ rowKey, hop, cells: row })
  }
  trackerRows.sort((a, b) => a.hop.localeCompare(b.hop) || a.rowKey.localeCompare(b.rowKey))

  return { headers, trackerRows }
}

// A regex-matched "date" column can still hold free text on some rows (e.g.
// "NTP Action Owner" and "NTP is waiting on" both contain "ntp" but are
// people/text fields, not dates) — fall back to plain text display/editing
// per-cell rather than force an empty date picker over real data.
// A blank Excel date cell round-trips through Supabase/JSON as the literal
// "1899-12-30" epoch-zero timestamp (parseDateAny correctly rejects it via
// its year<1990 guard) — but that rejection alone isn't enough to decide
// what to SHOW: a genuinely blank cell should display as blank, not as that
// raw ISO garbage string. Distinguishing "this was date-shaped but garbage"
// from "this is a real word" (e.g. "At LSC", "N/A", "Oct/26") is what lets a
// failed date-column parse fall back to blank in the first case and the
// actual text in the second, instead of always doing one or the other.
function looksDateShaped(raw: unknown): boolean {
  if (raw instanceof Date) return true
  if (typeof raw === 'number' && raw > 25000 && raw < 60000) return true
  if (typeof raw === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(raw)) return true
  return false
}

function cellDisplayValue(raw: unknown, isDateCol: boolean): { text: string; treatAsDate: boolean } {
  if (raw === null || raw === undefined || raw === '') return { text: '', treatAsDate: isDateCol }
  if (isDateCol) {
    const d = parseDateAny(raw)
    if (d) return { text: d.toLocaleDateString('en-US'), treatAsDate: true }
    if (looksDateShaped(raw)) return { text: '', treatAsDate: true }
    return { text: String(raw).trim(), treatAsDate: false }
  }
  if (raw instanceof Date) return { text: raw.toLocaleDateString('en-US'), treatAsDate: false }
  return { text: String(raw).trim(), treatAsDate: false }
}

function toDateInputValue(display: string): string {
  if (!display) return ''
  const parts = display.split('/')
  if (parts.length !== 3) return ''
  return `${parts[2]}-${parts[0].padStart(2, '0')}-${parts[1].padStart(2, '0')}`
}
function fromDateInputValue(inputVal: string): string {
  if (!inputVal) return ''
  const parts = inputVal.split('-')
  if (parts.length !== 3) return ''
  return `${parseInt(parts[1], 10)}/${parseInt(parts[2], 10)}/${parts[0]}`
}

// EditableCell / DatePickerCell are defined at module scope (not inside the
// page component) so React never remounts them on re-render — a component
// defined inside another component's render body gets a new identity every
// render, which drops focus and local edit-buffer state on every keystroke.
interface CellProps {
  displayValue: string
  isChanged: boolean
  isEditing: boolean
  rowBg: string
  // When set, the cell is one of the frozen columns — pin it with the same
  // sticky offset used by its header so body and header stay aligned.
  stickyLeft?: number
  onStartEdit: () => void
  onCommit: (newValue: string) => void
  onCancel: () => void
  // Only wired up for the MS15 Fc Start cell (10-day build-time button, see
  // its render call site) — a one-click "also set MS16 Fc End" action shown
  // next to the picker while editing, not an always-on rule that
  // recalculates anything on its own. label is what the button reads;
  // onClick receives the currently-drafted date (so picking a new date then
  // clicking it uses that unsaved value, not whatever was already saved).
  quickFill?: { label: string; onClick: (draftValue: string) => void }
}

function frozenTdStyle(stickyLeft: number | undefined, editing: boolean): React.CSSProperties {
  if (stickyLeft === undefined) return {}
  return {
    position: 'sticky',
    left: stickyLeft,
    zIndex: editing ? 40 : 10,
    boxShadow: FROZEN_SHADOW,
  }
}

function EditableCell({ displayValue, isChanged, isEditing, rowBg, stickyLeft, onStartEdit, onCommit, onCancel }: CellProps) {
  const [draft, setDraft] = useState(displayValue)
  // Reset the edit buffer exactly when entering edit mode — adjusted during
  // render (React's documented pattern for resetting state on a prop change)
  // rather than in an effect, which would cause an extra render pass.
  const [wasEditing, setWasEditing] = useState(isEditing)
  if (isEditing !== wasEditing) {
    setWasEditing(isEditing)
    if (isEditing) setDraft(displayValue)
  }

  if (!isEditing) {
    return (
      <td
        onDoubleClick={onStartEdit}
        className="px-2 py-1 text-xs whitespace-nowrap cursor-pointer border-b border-r border-gray-200 overflow-hidden text-ellipsis"
        style={{ backgroundColor: isChanged ? AMBER : rowBg, height: ROW_HEIGHT, ...frozenTdStyle(stickyLeft, false) }}
        title={displayValue}
      >
        {displayValue || <span className="text-gray-300">—</span>}
      </td>
    )
  }

  return (
    <td className="px-1 py-0.5 border-b border-r border-gray-200 bg-white relative" style={{ zIndex: 40, ...frozenTdStyle(stickyLeft, true), backgroundColor: '#fff' }}>
      <input
        autoFocus
        type="text"
        value={draft}
        onChange={(e) => setDraft(e.target.value)}
        onFocus={(e) => e.currentTarget.select()}
        onBlur={() => onCommit(draft)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') { e.preventDefault(); e.currentTarget.blur() }
          else if (e.key === 'Escape') { e.preventDefault(); onCancel() }
        }}
        style={{ width: `${Math.max(90, draft.length * 7.5 + 28)}px` }}
        className="text-xs px-2 py-1 border-2 border-blue-500 rounded focus:outline-none"
      />
    </td>
  )
}

function DatePickerCell({ displayValue, isChanged, isEditing, rowBg, stickyLeft, onStartEdit, onCommit, onCancel, quickFill }: CellProps) {
  const [draft, setDraft] = useState(displayValue)
  const [wasEditing, setWasEditing] = useState(isEditing)
  if (isEditing !== wasEditing) {
    setWasEditing(isEditing)
    if (isEditing) setDraft(displayValue)
  }

  if (!isEditing) {
    return (
      <td
        onDoubleClick={onStartEdit}
        className="px-2 py-1 text-xs whitespace-nowrap cursor-pointer border-b border-r border-gray-200"
        style={{ backgroundColor: isChanged ? AMBER : rowBg, height: ROW_HEIGHT, ...frozenTdStyle(stickyLeft, false) }}
      >
        {displayValue || <span className="text-gray-300">—</span>}
      </td>
    )
  }

  return (
    <td className="px-1 py-0.5 border-b border-r border-gray-200 bg-white relative" style={{ zIndex: 40, ...frozenTdStyle(stickyLeft, true), backgroundColor: '#fff' }}>
      <div className="flex items-center gap-1">
        <input
          autoFocus
          type="date"
          value={toDateInputValue(draft)}
          onChange={(e) => setDraft(fromDateInputValue(e.target.value))}
          onBlur={() => onCommit(draft)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') { e.preventDefault(); e.currentTarget.blur() }
            else if (e.key === 'Escape') { e.preventDefault(); onCancel() }
          }}
          className="text-xs px-2 py-1 border-2 border-blue-500 rounded focus:outline-none"
        />
        {quickFill && draft && (
          // preventDefault on mousedown keeps the date input focused (no
          // blur-commit race) so this button's onClick is the one and only
          // thing that fires — it commits MS15F itself, not onBlur.
          <button
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => quickFill.onClick(draft)}
            title="One-click convenience — sets MS16 Fc End from this date, doesn't touch any other row"
            className="shrink-0 text-xs bg-emerald-600 hover:bg-emerald-700 text-white rounded px-2 py-1 font-semibold whitespace-nowrap"
          >
            {quickFill.label}
          </button>
        )}
      </div>
    </td>
  )
}

// Excel-style per-column filter dropdown. Module scope so it isn't remounted on
// every parent render. Holds its own working state; nothing is applied to the
// grid until "Apply" is pressed.
interface ColumnFilterPanelProps {
  panelRef: React.RefObject<HTMLDivElement | null>
  columnName: string
  isDateCol: boolean
  values: string[]
  current: ColumnFilterState | undefined
  pos: { top: number; left: number }
  onApply: (state: ColumnFilterState) => void
  onClose: () => void
}

const FILTER_CHECKLIST_LIMIT = 50
const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']

// Tri-state checkbox (checked / unchecked / indeterminate) — React has no
// JSX prop for `indeterminate`, it's only settable as a DOM property, so this
// sets it imperatively via a ref callback on mount/update.
function TriCheckbox({ state, onChange }: { state: 'all' | 'none' | 'some'; onChange: () => void }) {
  return (
    <input
      type="checkbox"
      checked={state === 'all'}
      ref={(el) => { if (el) el.indeterminate = state === 'some' }}
      onChange={onChange}
    />
  )
}

// year -> month name -> ordered list of underlying date values (the exact
// display strings used everywhere else for filtering/checked-state, e.g.
// "3/15/2026") that fall in that year+month.
type DateTree = Map<string, Map<string, string[]>>

// `blanks` is genuinely-empty cells only — always at most one entry, since
// `values` is a deduped set. `otherText` is anything non-empty that still
// failed to parse as a date (a "date"-detected column can still hold real
// text — e.g. NTP Action Owner / NTP is waiting on both match the date regex
// but hold names/comments) — those keep their own real label instead of all
// being mislabeled "(blank)" together, which is what made the checklist show
// several rows that all *looked* identical.
function buildDateTree(values: string[]): { tree: DateTree; blanks: string[]; otherText: string[] } {
  const tree: DateTree = new Map()
  const blanks: string[] = []
  const otherText: string[] = []
  for (const v of values) {
    if (v === '') { blanks.push(v); continue }
    const d = parseDateAny(v)
    if (!d) { otherText.push(v); continue }
    const year = String(d.getFullYear())
    const month = MONTH_NAMES[d.getMonth()]
    if (!tree.has(year)) tree.set(year, new Map())
    const months = tree.get(year)!
    if (!months.has(month)) months.set(month, [])
    months.get(month)!.push(v)
  }
  otherText.sort((a, b) => a.localeCompare(b))
  return { tree, blanks, otherText }
}

function groupState(vals: string[], checked: Set<string>): 'all' | 'none' | 'some' {
  const n = vals.filter(v => checked.has(v)).length
  if (n === 0) return 'none'
  if (n === vals.length) return 'all'
  return 'some'
}

function ColumnFilterPanel({ panelRef, columnName, isDateCol, values, current, pos, onApply, onClose }: ColumnFilterPanelProps) {
  const [sort, setSort] = useState<ColSort>(current?.sort ?? null)
  const [search, setSearch] = useState('')
  const [checked, setChecked] = useState<Set<string>>(
    () => (current?.selectedValues ? new Set(current.selectedValues) : new Set(values))
  )

  const { tree: dateTree, blanks: dateBlanks, otherText: dateOtherText } = useMemo(
    () => (isDateCol ? buildDateTree(values) : { tree: new Map<string, Map<string, string[]>>(), blanks: [], otherText: [] }),
    [isDateCol, values]
  )
  // Years start expanded (there are usually only a handful) — months start
  // collapsed, so the default view is a compact Year > Month list instead of
  // every individual day at once. Matches Excel's grouped date filter tree.
  const [expandedYears, setExpandedYears] = useState<Set<string>>(() => new Set(dateTree.keys()))
  const [expandedMonths, setExpandedMonths] = useState<Set<string>>(new Set())

  const q = search.trim().toLowerCase()
  const label = (v: string) => (v === '' ? '(blank)' : v)

  const toggle = (v: string) => setChecked(prev => {
    const n = new Set(prev)
    if (n.has(v)) n.delete(v)
    else n.add(v)
    return n
  })
  const toggleGroup = (vals: string[]) => setChecked(prev => {
    const n = new Set(prev)
    const allOn = vals.every(v => n.has(v))
    vals.forEach(v => (allOn ? n.delete(v) : n.add(v)))
    return n
  })

  const apply = () => {
    const allSelected = checked.size === values.length && values.every(v => checked.has(v))
    onApply({ sort, selectedValues: allSelected ? null : Array.from(checked) })
  }

  // Flat (non-date) checklist — unchanged behavior, capped at 50 shown.
  const shownFlat = (q ? values.filter(v => v.toLowerCase().includes(q)) : values).slice(0, FILTER_CHECKLIST_LIMIT)

  // Grouped date checklist — while searching, only show groups containing a
  // match, force-expanded so the match is visible without extra clicks.
  const yearEntries = Array.from(dateTree.entries()).map(([year, months]) => {
    const monthEntries = Array.from(months.entries()).map(([month, vals]) => {
      const filteredVals = q ? vals.filter(v => v.toLowerCase().includes(q)) : vals
      return { month, vals, filteredVals }
    }).filter(m => !q || m.filteredVals.length > 0)
    const yearVals = Array.from(months.values()).flat()
    return { year, monthEntries, yearVals }
  }).filter(y => !q || y.monthEntries.length > 0)
  const shownBlanks = q ? dateBlanks.filter(v => label(v).toLowerCase().includes(q)) : dateBlanks
  const shownOtherText = q ? dateOtherText.filter(v => v.toLowerCase().includes(q)) : dateOtherText

  return (
    <div
      ref={panelRef}
      data-col-filter
      style={{ position: 'fixed', top: pos.top, left: pos.left, zIndex: 60, width: 280 }}
      className="bg-white border border-gray-300 rounded-lg shadow-2xl p-3 text-xs text-gray-800"
    >
      <div className="font-bold text-gray-700 mb-2 truncate">{columnName}</div>

      <div className="flex flex-col gap-1 mb-2">
        <button
          onClick={() => setSort(sort === 'asc' ? null : 'asc')}
          className={`text-left px-2 py-1 rounded ${sort === 'asc' ? 'bg-blue-100 text-blue-800 font-semibold' : 'hover:bg-gray-100'}`}
        >
          ↑ {isDateCol ? 'Oldest to Newest' : 'A → Z'}
        </button>
        <button
          onClick={() => setSort(sort === 'desc' ? null : 'desc')}
          className={`text-left px-2 py-1 rounded ${sort === 'desc' ? 'bg-blue-100 text-blue-800 font-semibold' : 'hover:bg-gray-100'}`}
        >
          ↓ {isDateCol ? 'Newest to Oldest' : 'Z → A'}
        </button>
      </div>

      <input
        value={search}
        onChange={(e) => setSearch(e.target.value)}
        placeholder={`Search ${columnName}...`}
        className="w-full px-2 py-1 border border-gray-300 rounded mb-2 focus:outline-none focus:border-blue-500"
      />

      <div className="flex items-center gap-3 mb-1">
        <button onClick={() => setChecked(new Set(values))} className="text-blue-700 hover:underline font-semibold">Select All</button>
        <button onClick={() => setChecked(new Set())} className="text-blue-700 hover:underline font-semibold">Clear All</button>
      </div>

      {!isDateCol && (
        <div className="border border-gray-200 rounded max-h-48 overflow-y-auto mb-2">
          {shownFlat.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={checked.has(v)} onChange={() => toggle(v)} />
              <span className="truncate">{label(v)}</span>
            </label>
          ))}
          {shownFlat.length === 0 && <div className="px-2 py-2 text-gray-400">No matching values</div>}
          {!q && values.length > FILTER_CHECKLIST_LIMIT && (
            <div className="px-2 py-1 text-gray-400 italic">Showing first {FILTER_CHECKLIST_LIMIT} of {values.length}</div>
          )}
        </div>
      )}

      {isDateCol && (
        <div className="border border-gray-200 rounded max-h-56 overflow-y-auto mb-2">
          {shownOtherText.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={checked.has(v)} onChange={() => toggle(v)} />
              <span className="truncate">{v}</span>
            </label>
          ))}
          {yearEntries.map(({ year, monthEntries, yearVals }) => {
            const yearOpen = q ? true : expandedYears.has(year)
            return (
              <div key={year}>
                <div className="flex items-center gap-1 px-2 py-1 hover:bg-gray-50">
                  <button
                    onClick={() => setExpandedYears(prev => {
                      const n = new Set(prev)
                      if (n.has(year)) n.delete(year); else n.add(year)
                      return n
                    })}
                    className="w-3 text-gray-500"
                  >
                    {yearOpen ? '▾' : '▸'}
                  </button>
                  <label className="flex items-center gap-2 cursor-pointer flex-1">
                    <TriCheckbox state={groupState(yearVals, checked)} onChange={() => toggleGroup(yearVals)} />
                    <span className="font-semibold">{year}</span>
                  </label>
                </div>
                {yearOpen && monthEntries.map(({ month, vals, filteredVals }) => {
                  const monthKey = `${year}|${month}`
                  const monthOpen = q ? true : expandedMonths.has(monthKey)
                  return (
                    <div key={month}>
                      <div className="flex items-center gap-1 pl-5 pr-2 py-1 hover:bg-gray-50">
                        <button
                          onClick={() => setExpandedMonths(prev => {
                            const n = new Set(prev)
                            if (n.has(monthKey)) n.delete(monthKey); else n.add(monthKey)
                            return n
                          })}
                          className="w-3 text-gray-500"
                        >
                          {monthOpen ? '▾' : '▸'}
                        </button>
                        <label className="flex items-center gap-2 cursor-pointer flex-1">
                          <TriCheckbox state={groupState(vals, checked)} onChange={() => toggleGroup(vals)} />
                          <span>{month}</span>
                        </label>
                      </div>
                      {monthOpen && filteredVals.map(v => {
                        const d = parseDateAny(v)
                        return (
                          <label key={v} className="flex items-center gap-2 pl-9 pr-2 py-1 hover:bg-gray-50 cursor-pointer">
                            <input type="checkbox" checked={checked.has(v)} onChange={() => toggle(v)} />
                            <span className="truncate">{d ? d.getDate() : v}</span>
                          </label>
                        )
                      })}
                    </div>
                  )
                })}
              </div>
            )
          })}
          {shownBlanks.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={checked.has(v)} onChange={() => toggle(v)} />
              <span className="truncate">(blank)</span>
            </label>
          ))}
          {yearEntries.length === 0 && shownBlanks.length === 0 && shownOtherText.length === 0 && <div className="px-2 py-2 text-gray-400">No matching values</div>}
        </div>
      )}

      <div className="flex items-center justify-end gap-2">
        <button onClick={onClose} className="px-3 py-1 rounded bg-gray-200 hover:bg-gray-300 font-semibold">Cancel</button>
        <button onClick={apply} className="px-3 py-1 rounded text-white font-semibold" style={{ backgroundColor: NAVY }}>Apply</button>
      </div>
    </div>
  )
}

export default function TrackerGridPage() {
  // Tracker from the shared SharePoint provider — all columns, no dedup
  // (see parseAllTrackerRows). Derived via useMemo rather than an effect +
  // setState, since this is a pure reshape of spRows with nothing else to
  // synchronize. `loaded` keeps the same meaning it had when this read
  // loadTrackerSnapshot() directly — "the fetch attempt finished," whether
  // or not it produced data.
  const isAuthenticated = useIsAuthenticated()
  const { rows: spRows, loading: spLoading, phase: spPhase } = useSharePointFile('tracker')
  const parsedTracker = useMemo(() => (spRows ? parseAllTrackerRows(spRows) : EMPTY_PARSED_TRACKER), [spRows])
  const headers = parsedTracker.headers
  const trackerRows = parsedTracker.trackerRows
  // True the moment there's something to render (cached OR live rows) —
  // a background refresh of an already-rendered cache entry should never
  // re-block the grid behind a loading screen, only false while there's
  // truly nothing yet to show.
  const loaded = !!spRows || !spLoading

  const [views, setViews] = useState<TrackerView[]>([])
  const [viewsLoaded, setViewsLoaded] = useState(false)
  const [activeViewName, setActiveViewName] = useState('Default')

  const [editorMode, setEditorMode] = useState(false)
  const [draftHidden, setDraftHidden] = useState<Set<string>>(new Set())
  const [savePromptOpen, setSavePromptOpen] = useState(false)
  const [viewNameDraft, setViewNameDraft] = useState('')
  // When set, the column editor is editing an existing saved view (rather than
  // creating a new one) — saving overwrites it, renaming drops the old row.
  const [editingViewName, setEditingViewName] = useState<string | null>(null)

  const [pendingChanges, setPendingChanges] = useState<TrackerChange[]>([])
  // Visible "PM Updates"-style panel — same pattern as GC Call View / CM View
  // (a toggleable table of every pending edit with a Done checkbox per row,
  // instead of edits only being visible as a badge count on Copy Updates).
  const [showPendingPanel, setShowPendingPanel] = useState(false)
  const [pendingSearch, setPendingSearch] = useState('')
  const [pendingSortField, setPendingSortField] = useState<'hop' | 'field'>('hop')
  const [editingCell, setEditingCell] = useState<{ rowKey: string; field: string } | null>(null)

  // CX Comments column state — history keyed by `tracker-cx:{rowKey}` (see
  // CX_COMMENTS_KEY_PREFIX), drafts keyed by bare rowKey. Loaded once like
  // GC Call View's noteHistory; saveCxComment both appends to this history
  // (hop_call_notes, so it survives page reloads) and stages a "CX Comment"
  // pending update, same two-writes pattern saveEdit/saveCallNote use
  // elsewhere for anything meant to land in the master tracker.
  const [cxCommentHistory, setCxCommentHistory] = useState<Record<string, CallNote[]>>({})
  const [cxCommentDrafts, setCxCommentDrafts] = useState<Record<string, string>>({})
  const [cxCommentsModalRowKey, setCxCommentsModalRowKey] = useState<string | null>(null)
  // Click-to-view-and-edit modal for the REAL "CX Notes:" sheet column
  // (distinct from cxCommentsModalRowKey above, which is the separate
  // scratch-comment log) — draft text is seeded from whatever's currently
  // shown (a staged pending edit if there is one, else the raw cell) when
  // the modal opens, and Save goes through the same saveEdit() every other
  // cell edit uses.
  const [cxNotesModalRowKey, setCxNotesModalRowKey] = useState<string | null>(null)
  const [cxNotesDraft, setCxNotesDraft] = useState('')

  // HOP detail card — tapping a HOP name opens a read-only vertical
  // column:value list (the fixed HOP_CARD_COLUMNS set), combining both of
  // the HOP's physical rows into one card. Built for mobile, where the
  // grid's locked columns make horizontal scrolling impractical.
  const [hopCardHop, setHopCardHop] = useState<string | null>(null)
  // Which long-text values are currently expanded past their 2-line clamp —
  // keyed `${columnName}|${valueIndex}` so Site A/Site B can expand
  // independently. Cleared whenever a new HOP's card is opened.
  const [expandedCardValues, setExpandedCardValues] = useState<Set<string>>(new Set())

  const longPressRef = useRef<ReturnType<typeof setTimeout> | null>(null)

  // --- Smart search bar. `searchInput` is the raw box value; `searchQuery` is
  // the debounced value that actually drives filtering (300ms) so we don't
  // re-filter on every keystroke.
  const [searchInput, setSearchInput] = useState('')
  const [searchQuery, setSearchQuery] = useState('')

  // --- Per-column ("Excel style") filters. Map of columnName -> filter state.
  // Only entries that actually constrain something are kept. Sort is tracked
  // separately (see sortOrder below) — this only ever holds value filters now.
  const [columnFilters, setColumnFilters] = useState<Record<string, ColumnFilterState>>({})
  // Excel-style stacked multi-column sort. Index 0 is the primary key; each
  // later entry is a tiebreaker applied only when everything before it is
  // equal. Sorting a *new* column appends it (lowest priority) without
  // disturbing columns already sorted; re-sorting an already-sorted column
  // just flips its direction in place.
  const [sortOrder, setSortOrder] = useState<{ name: string; dir: ColSort }[]>([])
  // Which column's filter dropdown is open, and where to anchor it (viewport
  // coords — the panel is position:fixed, outside the table flow). Only one at
  // a time.
  const [filterPanel, setFilterPanel] = useState<{ col: string; top: number; left: number } | null>(null)
  const filterPanelRef = useRef<HTMLDivElement>(null)

  // --- Rendering-performance state (virtual scrolling, lazy columns, row
  // selection) — none of this touches data loading, view, or copy-updates logic.
  const scrollContainerRef = useRef<HTMLDivElement>(null)
  const scrollRafRef = useRef<number | null>(null)
  const clickDebounceRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const [scrollTop, setScrollTop] = useState(0)
  const [scrollLeft, setScrollLeft] = useState(0)
  const [viewportSize, setViewportSize] = useState({ width: 900, height: 600 })
  const [selectedRowKey, setSelectedRowKey] = useState<string | null>(null)
  // User-resized column widths, keyed by column name — overrides the default
  // width heuristic once a column's been dragged. One set of widths for the
  // whole grid (not per view), saved on mouse-up to this browser and to
  // Supabase (pm_updates_cache 'tracker-col-widths') so it survives leaving
  // the page and follows CJ across devices. Widths only — no Nokia data.
  const [columnWidths, setColumnWidths] = useState<Record<string, number>>({})
  const columnWidthsRef = useRef<Record<string, number>>({})
  useEffect(() => { columnWidthsRef.current = columnWidths }, [columnWidths])
  const colResizeRef = useRef<{ name: string; startX: number; startWidth: number } | null>(null)

  // Program roster (GC crew counts) and per-HOP crew assignments — same
  // Supabase-backed state app/gc-call/page.tsx reads/writes, so the Crew
  // column here and the crew dropdown there stay two-way in sync.
  const [program, setProgram] = useState<ProgramSettings>(DEFAULT_PROGRAM)
  const [crewAssignments, setCrewAssignments] = useState<Record<string, string>>({})

  // Load program settings (GC crew counts) and per-HOP crew assignments —
  // same source app/gc-call/page.tsx reads.
  useEffect(() => {
    loadProgramSettings().then(setProgram)
  }, [])
  useEffect(() => {
    const loadCrewAssignments = async () => {
      const { data } = await supabase.from('pm_updates_cache').select('id, updates').like('id', 'crew-assign-%')
      const map: Record<string, string> = {}
      ;(data || []).forEach(row => {
        const hop = row.id.slice('crew-assign-'.length)
        try {
          const parsed = JSON.parse(row.updates)
          if (parsed?.crew) map[hop] = parsed.crew
        } catch {}
      })
      setCrewAssignments(map)
    }
    loadCrewAssignments()
  }, [])

  // Load saved column widths: this browser's copy first (instant, no flash
  // of default widths), then Supabase (the copy that follows CJ between
  // devices). A column dragged during the load keeps its new width.
  useEffect(() => {
    const clean = (o: unknown): Record<string, number> => {
      const out: Record<string, number> = {}
      if (o && typeof o === 'object') {
        for (const [k, v] of Object.entries(o as Record<string, unknown>)) {
          if (typeof v === 'number' && isFinite(v) && v >= 60 && v <= 2000) out[k] = v
        }
      }
      return out
    }
    const loadWidths = async () => {
      try {
        const raw = localStorage.getItem(COL_WIDTHS_LS_KEY)
        if (raw) setColumnWidths(prev => ({ ...clean(JSON.parse(raw)), ...prev }))
      } catch {}
      const { data } = await supabase.from('pm_updates_cache').select('updates').eq('id', COL_WIDTHS_ROW_ID).maybeSingle()
      if (!data?.updates) return
      try {
        const remote = clean(JSON.parse(data.updates))
        setColumnWidths(prev => ({ ...remote, ...prev }))
        try { localStorage.setItem(COL_WIDTHS_LS_KEY, JSON.stringify(remote)) } catch {}
      } catch {}
    }
    loadWidths()
  }, [])

  // Load saved views.
  useEffect(() => {
    const load = async () => {
      const { data } = await supabase.from('pm_updates_cache').select('id, updates').like('id', 'tracker-view-%')
      const loadedViews: TrackerView[] = []
      ;(data || []).forEach((row: { id: string; updates: string }) => {
        try {
          const parsed = JSON.parse(row.updates) as TrackerView
          if (parsed?.name) loadedViews.push(parsed)
        } catch {}
      })
      setViews(loadedViews)
      setViewsLoaded(true)
      // Open on CJ's "Main CX" view (its hidden columns AND saved filter/
      // sort) instead of Default every time the page loads. Matched
      // case/space-insensitively; if no such view exists the grid just
      // stays on Default as before.
      const norm = (s: string) => s.trim().replace(/\s+/g, ' ').toLowerCase()
      const home = loadedViews.find(v => norm(v.name) === norm(DEFAULT_VIEW_NAME))
      if (home) {
        setActiveViewName(home.name)
        setColumnFilters(home.columnFilters ?? {})
        setSortOrder(home.sortOrder ?? [])
      }
    }
    load()
  }, [])

  // Auto-create the three starter views on first load, once both the tracker
  // headers and the saved-views list have loaded and no views exist yet.
  useEffect(() => {
    if (!loaded || !viewsLoaded) return
    if (headers.length === 0) return
    if (views.length > 0) return
    const createStarters = async () => {
      const starters: TrackerView[] = STARTER_VIEW_DEFS.map(def => ({
        name: def.name,
        hiddenColumns: headers.filter(h => !def.keep.includes(h)),
      }))
      for (const v of starters) {
        await supabase.from('pm_updates_cache').upsert({
          id: `tracker-view-${v.name}`,
          updates: JSON.stringify(v),
          updated_at: new Date().toISOString(),
        })
      }
      setViews(starters)
    }
    createStarters()
    // Intentionally reacts only to load-completion + emptiness, not to the
    // full headers/views array identity — this should fire exactly once.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [loaded, viewsLoaded, headers.length, views.length])

  // Load today's pending changes — the shared list, also written to by CM
  // View and GC Call View (app/lib/pendingUpdates.ts).
  useEffect(() => {
    loadPendingUpdates().then(setPendingChanges).catch(() => {})
  }, [])

  // Load CX Comments history — same hop_call_notes table GC Call View reads
  // unfiltered and groups client-side; here grouped by the tracker-cx:-
  // prefixed key instead of a bare HOP.
  useEffect(() => {
    const loadCxComments = async () => {
      const { data, error } = await supabase
        .from('hop_call_notes')
        .select('id, hop_name, note, logged_at')
        .like('hop_name', `${CX_COMMENTS_KEY_PREFIX}%`)
        .order('logged_at', { ascending: false })
      if (error) { console.error('Error loading CX comment history:', error); return }
      if (data) {
        const historyMap: Record<string, CallNote[]> = {}
        data.forEach((row: CallNote) => {
          if (!historyMap[row.hop_name]) historyMap[row.hop_name] = []
          historyMap[row.hop_name].push(row)
        })
        setCxCommentHistory(historyMap)
      }
    }
    loadCxComments()
  }, [])

  // Debounce the search box — 300ms after the last keystroke the query commits
  // and the memoized row filter recomputes.
  useEffect(() => {
    const t = setTimeout(() => setSearchQuery(searchInput), 300)
    return () => clearTimeout(t)
  }, [searchInput])

  // Close the column-filter dropdown on any click outside of it (and outside
  // the ▼ buttons, which toggle it themselves). Listener only mounted while a
  // panel is open; cleaned up on unmount / close.
  useEffect(() => {
    if (!filterPanel) return
    const onDown = (e: MouseEvent) => {
      const t = e.target as HTMLElement | null
      if (!t) return
      if (filterPanelRef.current?.contains(t)) return
      if (t.closest('[data-col-filter-btn]')) return
      setFilterPanel(null)
    }
    document.addEventListener('mousedown', onDown)
    return () => document.removeEventListener('mousedown', onDown)
  }, [filterPanel])

  // Measure the scroll container so the row/column virtualization windows
  // know how many cells actually fit in view. Re-measures on window resize.
  //
  // Bug fix, 11/2026 ("columns invisible until I scroll"): the scroll
  // container below only actually mounts once `isAuthenticated && loaded &&
  // headers.length > 0` are ALL true, but this effect used to re-run on
  // `loaded` alone. `loaded` is driven purely by the SharePoint file state
  // and has no dependency on auth — if it flipped true before
  // isAuthenticated did (now more likely since the SharePoint provider's
  // own msalReady gating changed the relative timing of auth vs. data
  // loading), this effect fired while scrollContainerRef.current was still
  // null, found nothing to measure, and never ran again — leaving
  // viewportSize stuck at its 900x600 default forever. Virtualization then
  // only ever rendered a ~900px-wide slice of columns regardless of the
  // real window size, with everything past that reading as blank until a
  // scroll shifted which (still ~900px-wide) slice was rendered. Now
  // re-runs on the exact same condition that gates the container's mount.
  useEffect(() => {
    if (!isAuthenticated || !loaded || headers.length === 0) return
    const measure = () => {
      const el = scrollContainerRef.current
      if (el) setViewportSize({ width: el.clientWidth, height: el.clientHeight })
    }
    measure()
    window.addEventListener('resize', measure)
    return () => window.removeEventListener('resize', measure)
  }, [isAuthenticated, loaded, headers.length])

  // Scroll position drives which rows/columns are rendered — rAF-throttled so
  // a fast scroll gesture only triggers at most one state update per frame
  // instead of one per native scroll event.
  const handleGridScroll = useCallback(() => {
    if (scrollRafRef.current !== null) return
    scrollRafRef.current = requestAnimationFrame(() => {
      const el = scrollContainerRef.current
      if (el) {
        setScrollTop(el.scrollTop)
        setScrollLeft(el.scrollLeft)
      }
      scrollRafRef.current = null
    })
  }, [])

  // Snap back to top whenever the ROW set changes shape — search, a column
  // value filter, or the sort. The real scrollbar doesn't move on its own
  // when the row set shrinks or reorders, so without this the grid can sit
  // scrolled past content that no longer exists there and show nothing.
  // Matches Excel, which also jumps to the top of a freshly filtered/sorted
  // range. Split from the horizontal (column-layout) reset below — a filter
  // or sort never changes which columns exist or their order, so there's no
  // reason it should also throw away how far right you'd scrolled to reach
  // whatever column you were filtering/sorting on in the first place.
  const rowResetKey = `${activeViewName}|${editorMode}|${searchQuery}|${JSON.stringify(columnFilters)}|${JSON.stringify(sortOrder)}`
  const [prevRowResetKey, setPrevRowResetKey] = useState(rowResetKey)
  if (rowResetKey !== prevRowResetKey) {
    setPrevRowResetKey(rowResetKey)
    setScrollTop(0)
  }
  useEffect(() => {
    const el = scrollContainerRef.current
    if (el) el.scrollTop = 0
  }, [rowResetKey])

  // Snap back to the far-left column only when the actual column LAYOUT
  // changes — switching views (a different view can hide/show/reorder
  // columns) or toggling the column editor. This is the only case where the
  // horizontal scroll position could legitimately be pointing at a column
  // that's no longer there.
  const columnResetKey = `${activeViewName}|${editorMode}`
  const [prevColumnResetKey, setPrevColumnResetKey] = useState(columnResetKey)
  if (columnResetKey !== prevColumnResetKey) {
    setPrevColumnResetKey(columnResetKey)
    setScrollLeft(0)
  }
  useEffect(() => {
    const el = scrollContainerRef.current
    if (el) el.scrollLeft = 0
  }, [columnResetKey])

  // Debounced row selection (single click) — collapses rapid repeated clicks
  // into a single state update instead of one per click.
  const handleRowClick = useCallback((rowKey: string) => {
    if (clickDebounceRef.current) clearTimeout(clickDebounceRef.current)
    clickDebounceRef.current = setTimeout(() => setSelectedRowKey(rowKey), 150)
  }, [])

  // Drag-to-resize a column header's right edge. Global mousemove/mouseup
  // listeners (not React handlers) so the drag keeps tracking even if the
  // cursor leaves the narrow handle itself mid-drag.
  const startColumnResize = useCallback((name: string, startWidth: number, e: React.MouseEvent) => {
    e.preventDefault()
    e.stopPropagation()
    colResizeRef.current = { name, startX: e.clientX, startWidth }
    let moved = false
    const handleMouseMove = (ev: MouseEvent) => {
      const state = colResizeRef.current
      if (!state) return
      moved = true
      const newWidth = Math.max(60, state.startWidth + (ev.clientX - state.startX))
      setColumnWidths(prev => ({ ...prev, [state.name]: newWidth }))
    }
    const handleMouseUp = () => {
      colResizeRef.current = null
      window.removeEventListener('mousemove', handleMouseMove)
      window.removeEventListener('mouseup', handleMouseUp)
      // Save once the drag ends (not on every pixel of the drag). The ref
      // holds the latest widths from the last mousemove render. A bare click
      // on the handle (no drag) saves nothing, so it can never wipe the
      // saved widths with an empty set.
      if (!moved) return
      const widths = { ...columnWidthsRef.current }
      try { localStorage.setItem(COL_WIDTHS_LS_KEY, JSON.stringify(widths)) } catch {}
      supabase.from('pm_updates_cache').upsert({
        id: COL_WIDTHS_ROW_ID,
        updates: JSON.stringify(widths),
        updated_at: new Date().toISOString(),
      }).then(({ error }) => { if (error) console.error('[col-widths] save failed:', error) })
    }
    window.addEventListener('mousemove', handleMouseMove)
    window.addEventListener('mouseup', handleMouseUp)
  }, [])

  // Crew assignment is a live, immediately-persisted field — not staged
  // through pendingChanges/persistChanges like a sheet-cell edit — exactly
  // mirroring app/gc-call/page.tsx's setCrewForHop against the same
  // `crew-assign-{hop}` rows, so either page's edit is what the other shows
  // on its next load.
  const setCrewForHop = async (hop: string, crew: string) => {
    setCrewAssignments(prev => {
      const next = { ...prev }
      if (crew) next[hop] = crew
      else delete next[hop]
      return next
    })
    if (crew) {
      const { error } = await supabase.from('pm_updates_cache').upsert({
        id: `crew-assign-${hop}`,
        updates: JSON.stringify({ crew }),
        updated_at: new Date().toISOString(),
      })
      if (error) console.error('[crew-assign] upsert failed:', error)
    } else {
      const { error } = await supabase.from('pm_updates_cache').delete().eq('id', `crew-assign-${hop}`)
      if (error) console.error('[crew-assign] delete failed:', error)
    }
  }

  // Persisted to the shared pending-updates row (app/lib/pendingUpdates.ts) —
  // same list CM View and GC Call View read/write, so an edit made here
  // shows up on their "Pending Updates" panel too, and vice versa.
  const persistChanges = persistPendingUpdates

  // A HOP spans two physical site rows that always start/finish together —
  // editing one of these four milestone-date columns on either row mirrors
  // onto the other row automatically, so it never has to be entered twice.
  // Scoped to just these four; every other column (SPO, GC, notes, etc.)
  // still only ever edits the row actually touched.
  const HOP_MIRROR_FIELDS = new Set([
    'MS15 Implementation Start F', 'MS15 Implementation Start A',
    'MS16 Implementation Ends F', 'MS16 Implementation Ends A',
  ])

  const saveEdit = (rowKey: string, hop: string, field: string, originalValue: string, newValue: string) => {
    setEditingCell(null)
    if (newValue === originalValue) return

    setPendingChanges(prev => {
      let next = upsertPendingUpdate(prev, {
        source: 'tracker', rowKey, hop, field, oldValue: originalValue, newValue,
        timestamp: new Date().toISOString(), user: 'CJ',
      })

      if (HOP_MIRROR_FIELDS.has(field)) {
        const fieldIdx = headers.findIndex(h => h === field)
        const isDateCol = isDateColumn(field, fieldIdx, headers)
        trackerRows
          .filter(r => r.hop === hop && r.rowKey !== rowKey)
          .forEach(sibling => {
            // Honor whatever's already staged for the sibling this session
            // (e.g. two quick edits in a row) rather than the raw sheet
            // value, same as every other "what does this cell currently
            // show" lookup in this file.
            const siblingChange = next.find(c => c.rowKey === sibling.rowKey && c.field === field)
            const siblingOriginal = siblingChange
              ? siblingChange.newValue
              : (fieldIdx !== -1 ? cellDisplayValue(sibling.cells[fieldIdx], isDateCol).text : '')
            if (siblingOriginal === newValue) return
            next = upsertPendingUpdate(next, {
              source: 'tracker', rowKey: sibling.rowKey, hop: sibling.hop, field,
              oldValue: siblingOriginal, newValue,
              timestamp: new Date().toISOString(), user: 'CJ',
            })
          })
      }

      persistChanges(next)
      return next
    })
  }

  const clearChanges = () => {
    setPendingChanges([])
    persistChanges([])
    setShowPendingPanel(false)
  }

  // Saves a CX Comments draft: appends to hop_call_notes (the running
  // history, keyed tracker-cx:{rowKey}) AND stages a "CX Comment" pending
  // update via the same upsertPendingUpdate/rowKey+field dedup saveEdit
  // uses — a second comment on the same row today replaces the pending
  // entry rather than stacking a duplicate, same as every other call-note
  // feature in this app. Field is 'CX Comment' (not 'CX Notes:') so it
  // never collides with an actual edit to the real CX Notes cell.
  const saveCxComment = async (row: TrackerRowData) => {
    const note = cxCommentDrafts[row.rowKey]
    if (!note?.trim()) return
    const key = `${CX_COMMENTS_KEY_PREFIX}${row.rowKey}`
    const logged_at = new Date().toISOString()
    const { data, error } = await supabase
      .from('hop_call_notes')
      .insert({ hop_name: key, note: note.trim(), logged_at })
      .select()
      .single()
    if (error) { console.error('Error saving CX comment:', error); return }
    if (data) {
      setCxCommentHistory(h => ({ ...h, [key]: [data as CallNote, ...(h[key] || [])] }))
      setCxCommentDrafts(s => ({ ...s, [row.rowKey]: '' }))
    }
    const change: Omit<TrackerChange, 'completed'> = {
      source: 'tracker', rowKey: row.rowKey, hop: row.hop, field: 'CX Comment',
      oldValue: '—', newValue: note.trim(), timestamp: logged_at, user: 'CJ',
    }
    setPendingChanges(prev => {
      const next = upsertPendingUpdate(prev, change)
      persistChanges(next)
      return next
    })
  }

  // Matches on hop (not rowKey) — same convention as CM/GC view's
  // toggleUpdateCompleted, since this list now also holds their entries,
  // which have no rowKey.
  const toggleChangeCompleted = (hop: string, field: string, timestamp: string) => {
    setPendingChanges(prev => {
      const next = prev.map(c => (c.hop === hop && c.field === field && c.timestamp === timestamp ? { ...c, completed: !c.completed } : c))
      persistChanges(next)
      return next
    })
  }

  const clearCompletedChanges = () => {
    setPendingChanges(prev => {
      const next = prev.filter(c => !c.completed)
      persistChanges(next)
      if (next.length === 0) setShowPendingPanel(false)
      return next
    })
  }

  // Switching views resets the search box, but applies whatever filter/sort
  // was saved WITH the view (empty for Default and for older views saved
  // before this existed) — that's what makes clicking a view jump straight
  // to its filtered/sorted state instead of just changing which columns
  // show. A half-typed search survives ordinary re-renders (it lives in
  // state) since it isn't part of a saved view.
  const selectView = (name: string) => {
    const view = views.find(v => v.name === name)
    setActiveViewName(name)
    setEditorMode(false)
    setEditingViewName(null)
    setSearchInput('')
    setSearchQuery('')
    setColumnFilters(view?.columnFilters ?? {})
    setSortOrder(view?.sortOrder ?? [])
    setFilterPanel(null)
  }

  const enterEditorMode = () => {
    setEditingViewName(null)
    setDraftHidden(new Set())
    setSavePromptOpen(false)
    setViewNameDraft('')
    setFilterPanel(null)
    setEditorMode(true)
  }

  // Enter the column editor pre-populated with an existing view's hidden
  // columns AND its saved filter/sort — same UI as Create View, but Save
  // overwrites the view. Loading the saved filter/sort onto the live grid
  // lets you see and adjust it (via the normal column ▼ menus) in context
  // before re-saving, instead of editing it blind.
  const editView = (v: TrackerView) => {
    setEditingViewName(v.name)
    setDraftHidden(new Set(v.hiddenColumns))
    setColumnFilters(v.columnFilters ?? {})
    setSortOrder(v.sortOrder ?? [])
    setSavePromptOpen(false)
    setViewNameDraft(v.name)
    setFilterPanel(null)
    setEditorMode(true)
  }

  // Same starting point as editView — loads v's hidden columns + filter/sort
  // into the editor — but leaves editingViewName unset, so Save creates a
  // brand-new view under whatever name is typed instead of overwriting or
  // renaming v. v itself is never touched.
  const duplicateView = (v: TrackerView) => {
    setEditingViewName(null)
    setDraftHidden(new Set(v.hiddenColumns))
    setColumnFilters(v.columnFilters ?? {})
    setSortOrder(v.sortOrder ?? [])
    setSavePromptOpen(false)
    setViewNameDraft(`${v.name} copy`)
    setFilterPanel(null)
    setEditorMode(true)
  }

  const cancelEditorMode = () => {
    setEditorMode(false)
    setSavePromptOpen(false)
    setViewNameDraft('')
    setEditingViewName(null)
    setDraftHidden(new Set())
    // Editing a view loads ITS saved filter/sort onto the grid (see
    // editView) so it can be tweaked in context — cancelling without saving
    // should snap that back to whatever the currently ACTIVE view actually
    // has, the same way hidden columns already do via effectiveHidden,
    // rather than leaving the edited-but-unsaved view's filter/sort applied.
    const av = views.find(v => v.name === activeViewName)
    setColumnFilters(av?.columnFilters ?? {})
    setSortOrder(av?.sortOrder ?? [])
  }

  const toggleDraftHidden = (name: string) => {
    setDraftHidden(prev => new Set(prev).add(name))
  }

  const restoreDraftHidden = (name: string) => {
    setDraftHidden(prev => {
      const next = new Set(prev)
      next.delete(name)
      return next
    })
  }

  const confirmSaveView = async () => {
    const name = viewNameDraft.trim()
    if (!name) return
    // Captures whatever filter/sort is currently active on the grid — set
    // via the normal column ▼ menus before (or while) creating/editing this
    // view — so selecting it later reapplies the exact same filtered/sorted
    // state instead of just restoring which columns are visible.
    const view: TrackerView = { name, hiddenColumns: Array.from(draftHidden), columnFilters, sortOrder }
    await supabase.from('pm_updates_cache').upsert({
      id: `tracker-view-${name}`,
      updates: JSON.stringify(view),
      updated_at: new Date().toISOString(),
    })
    // Editing an existing view under a new name — drop the old row so we don't
    // leave a stale duplicate behind.
    if (editingViewName && editingViewName !== name) {
      await supabase.from('pm_updates_cache').delete().eq('id', `tracker-view-${editingViewName}`)
    }
    setViews(prev => [...prev.filter(v => v.name !== name && v.name !== editingViewName), view])
    setActiveViewName(name)
    setFilterPanel(null)
    // Close the editor UI directly instead of calling cancelEditorMode() —
    // that also reverts columnFilters/sortOrder to match the (still stale,
    // pre-update) activeViewName/views closure, which would immediately
    // wipe the filter/sort just saved above before the next render catches up.
    setEditorMode(false)
    setSavePromptOpen(false)
    setViewNameDraft('')
    setEditingViewName(null)
    setDraftHidden(new Set())
  }

  const deleteView = async (name: string) => {
    if (!confirm(`Delete view "${name}"?`)) return
    await supabase.from('pm_updates_cache').delete().eq('id', `tracker-view-${name}`)
    setViews(prev => prev.filter(v => v.name !== name))
    if (activeViewName === name) {
      setActiveViewName('Default')
      setColumnFilters({})
      setSortOrder([])
      setFilterPanel(null)
      setSearchInput('')
      setSearchQuery('')
    }
  }

  const handleTouchStart = (name: string) => {
    longPressRef.current = setTimeout(() => deleteView(name), 600)
  }
  const handleTouchEnd = () => {
    if (longPressRef.current) { clearTimeout(longPressRef.current); longPressRef.current = null }
  }

  const activeView = views.find(v => v.name === activeViewName) || null
  const effectiveHidden: Set<string> = useMemo(
    () => (editorMode ? draftHidden : new Set(activeView?.hiddenColumns || [])),
    [editorMode, draftHidden, activeView]
  )

  // Full column list — memoized so it's only recomputed when the tracker's
  // header row actually changes, not on every render (e.g. every keystroke
  // while editing a cell). The computed Blockers column is spliced in right
  // after HOP — it has no real header index, so it's built separately from
  // the real, sheet-backed columns.
  const allColumns = useMemo<GridColumn[]>(() => {
    const hopColIdx = headers.findIndex(h => h === 'HOP')
    const orderedIndexes = headers.length > 0
      ? [hopColIdx, ...headers.map((_, i) => i).filter(i => i !== hopColIdx)]
      : []
    const real = orderedIndexes.map(i => {
      const name = headers[i] || `Column ${i + 1}`
      const isHop = i === hopColIdx
      const isDate = isDateColumn(name, i, headers)
      const defaultWidth = isHop ? 220 : (isDate ? 150 : (name === 'CX Notes:' ? 220 : 130))
      return { index: i, name, isHop, isDate, isBlockers: false, isCrew: false, isCxComments: false, isCxNotes: name === 'CX Notes:', width: columnWidths[name] ?? defaultWidth }
    })
    if (real.length === 0) return real
    const crewCol: GridColumn = {
      index: -1, name: CREW_COL_NAME, isHop: false, isDate: false, isBlockers: false, isCrew: true, isCxComments: false, isCxNotes: false,
      width: columnWidths[CREW_COL_NAME] ?? 110,
    }
    const blockersCol: GridColumn = {
      index: -1, name: BLOCKERS_COL_NAME, isHop: false, isDate: false, isBlockers: true, isCrew: false, isCxComments: false, isCxNotes: false,
      width: columnWidths[BLOCKERS_COL_NAME] ?? 180,
    }
    const withComputed = [real[0], crewCol, blockersCol, ...real.slice(1)]

    // CX Comments — spliced in right before the real "CX Notes:" column so
    // it reads as "here's a draft comment for what should go in CX Notes".
    // Skipped entirely if this tracker export doesn't have a CX Notes
    // column at all (nothing to sit in front of).
    const cxNotesIdx = withComputed.findIndex(c => c.name === 'CX Notes:')
    if (cxNotesIdx === -1) return withComputed
    const cxCommentsCol: GridColumn = {
      index: -1, name: CX_COMMENTS_COL_NAME, isHop: false, isDate: false, isBlockers: false, isCrew: false, isCxComments: true, isCxNotes: false,
      width: columnWidths[CX_COMMENTS_COL_NAME] ?? 220,
    }
    return [...withComputed.slice(0, cxNotesIdx), cxCommentsCol, ...withComputed.slice(cxNotesIdx)]
  }, [headers, columnWidths])

  // Resolves the raw-sheet columns Blockers reads from — done once per
  // header change rather than re-scanning `headers` on every row.
  const blockerSourceCols = useMemo(() => {
    const ntpA = headers.findIndex(h => h === 'NTP A')
    const ntpWaiting = headers.findIndex(h => h === 'NTP is waiting on')
    const matA = headers.findIndex(h => h.replace(/\s+/g, ' ').startsWith('Material Received A'))
    const matForecast = headers.findIndex(h => h === 'Material Forecast +4ish')
    const spo = headers.findIndex(h => h.toLowerCase() === 'cx spo issued')
    const spoRequest = headers.findIndex(h => h.toLowerCase() === 'cx spo request')
    return { ntpA, ntpWaiting, matA, matForecast, spo, spoRequest }
  }, [headers])

  // General Contractor's own column index — Crew's dropdown option count
  // (crewCountForGc) is scoped per row's own GC, since this grid (unlike
  // gc-call's per-GC tab) shows every GC's HOPs at once.
  const gcColIdx = useMemo(() => headers.findIndex(h => h === 'General Contractor'), [headers])

  const filteredColumns = useMemo(
    () => allColumns.filter(c => c.isHop || !effectiveHidden.has(c.name)),
    [allColumns, effectiveHidden]
  )

  // The first five columns (HOP, Site Name, Path ID, New CM, General
  // Contractor) are pinned. They're pulled out of horizontal virtualization
  // entirely and always rendered as position:sticky cells with incrementing
  // left offsets so they stack.
  const frozenColumns = useMemo<GridColumn[]>(() => {
    const out: GridColumn[] = []
    for (const name of FROZEN_COL_NAMES) {
      const c = filteredColumns.find(col => col.name === name)
      if (c) out.push(c)
    }
    return out
  }, [filteredColumns])

  const { frozenLeft, frozenTotalWidth } = useMemo(() => {
    const left: number[] = []
    let acc = 0
    for (const c of frozenColumns) { left.push(acc); acc += c.width }
    return { frozenLeft: left, frozenTotalWidth: acc }
  }, [frozenColumns])

  // Everything that isn't frozen — this is what gets lazy-loaded + horizontally
  // virtualized.
  const scrollableColumns = useMemo(() => {
    const fset = new Set(frozenColumns.map(c => c.name))
    return filteredColumns.filter(c => !fset.has(c.name))
  }, [filteredColumns, frozenColumns])

  // name -> column, for filter lookups (covers frozen + scrollable).
  const colMap = useMemo(() => new Map(filteredColumns.map(c => [c.name, c])), [filteredColumns])

  // Every scrollable column is always "loaded" — horizontal virtualization
  // below already caps what actually reaches the DOM to whatever's in the
  // scroll viewport, so there's no separate need to artificially truncate the
  // pool of columns you can scroll to. (A prior lazy-load cap did that
  // truncation and required a "Show More Columns" click to see the rest of a
  // view — removed since it just meant a saved view's columns didn't all show
  // up right away, without actually saving any rendering cost.)
  const loadedColumns = scrollableColumns

  // Horizontal virtualization over whatever's currently loaded — cumulative
  // left-edge offsets, then a scroll-position scan to find the visible slice.
  const colOffsets = useMemo(() => {
    const offsets: number[] = []
    let acc = 0
    loadedColumns.forEach(c => { offsets.push(acc); acc += c.width })
    return { offsets, total: acc }
  }, [loadedColumns])

  // Horizontal virtualization window, in the scrollable columns' own offset
  // space (0 = first scrollable column). The frozen block is sticky and always
  // covers the leftmost `frozenTotalWidth` px of the viewport, so the visible
  // slice of scrolling columns runs from `scrollLeft` to
  // `scrollLeft + (viewportWidth - frozenTotalWidth)`.
  const { renderedColumns, leftSpacerWidth, rightSpacerWidth } = useMemo(() => {
    const { offsets, total } = colOffsets
    const windowLeft = scrollLeft
    const windowRight = scrollLeft + Math.max(0, viewportSize.width - frozenTotalWidth)
    let start = 0
    while (start < loadedColumns.length && offsets[start] + loadedColumns[start].width < windowLeft) start++
    start = Math.max(0, start - COL_BUFFER)
    let end = start
    let accWidth = start > 0 ? offsets[start] : 0
    while (end < loadedColumns.length && accWidth < windowRight) {
      accWidth += loadedColumns[end].width
      end++
    }
    end = Math.min(loadedColumns.length, end + COL_BUFFER)
    const rendered = loadedColumns.slice(start, end)
    const left = start > 0 ? offsets[start] : 0
    const right = total - (end < loadedColumns.length ? offsets[end] : total)
    return { renderedColumns: rendered, leftSpacerWidth: left, rightSpacerWidth: right }
  }, [loadedColumns, colOffsets, scrollLeft, viewportSize.width, frozenTotalWidth])

  const changeMap = useMemo(() => {
    const map = new Map<string, TrackerChange>()
    pendingChanges.forEach(c => map.set(`${c.rowKey}|${c.field}`, c))
    return map
  }, [pendingChanges])

  // Convenience for the MS15 Fc Start cell's "+10d → Fc End" button (see
  // CellProps.quickFill and its render call site below) — NOT an always-on
  // rule: it only runs when that button is clicked, and only touches MS16
  // Fc End on that one row, never recalculating anything else. Reads MS16
  // Fc End's current value (honoring any pending edit already staged this
  // session) the same way the normal cell-render path does, so what shows
  // up on the Pending Updates panel is an accurate before/after diff.
  const BUILD_TIME_DAYS = 10
  const applyTenDayBuildTime = (row: TrackerRowData, ms15fDisplayValue: string, ms15fDraftValue: string) => {
    saveEdit(row.rowKey, row.hop, 'MS15 Implementation Start F', ms15fDisplayValue, ms15fDraftValue)
    const ms16fCol = colMap.get('MS16 Implementation Ends F')
    if (!ms16fCol) return
    const base = new Date(ms15fDraftValue)
    if (isNaN(base.getTime())) return
    base.setDate(base.getDate() + BUILD_TIME_DAYS)
    const newMs16f = base.toLocaleDateString('en-US')
    const raw16 = row.cells[ms16fCol.index]
    const { text: ms16fDisplay } = cellDisplayValue(raw16, ms16fCol.isDate)
    const change16 = changeMap.get(`${row.rowKey}|${ms16fCol.name}`)
    const orig16 = change16 ? change16.newValue : ms16fDisplay
    saveEdit(row.rowKey, row.hop, ms16fCol.name, orig16, newMs16f)
  }

  // Computed Blockers text for one row — reads NTP A / NTP is waiting on /
  // Material Received A / Material Forecast +4ish / CX SPO Issued, honoring
  // any pending in-grid edit to those same source columns (same changeMap
  // lookup cellText uses) rather than only the original sheet value.
  // One pass over the same rules for both the chips and the text: `parts` is
  // the hover/search/filter/export text, `ntp`/`mat`/`spo` drive the chips.
  // SPO is 'wait' (amber) when a request is in but the SPO isn't issued yet.
  const blockersInfo = useCallback((row: TrackerRowData): BlockersInfo => {
    const { ntpA, ntpWaiting, matA, matForecast, spo, spoRequest } = blockerSourceCols
    const rawFor = (idx: number) => {
      if (idx < 0) return undefined
      const change = changeMap.get(`${row.rowKey}|${headers[idx]}`)
      return change ? change.newValue : row.cells[idx]
    }
    const parts: string[] = []
    let ntp: ChipState = 'ok'
    let mat: ChipState = 'ok'
    let spoState: ChipState = 'ok'

    const ntpDate = ntpA >= 0 ? parseDateAny(rawFor(ntpA)) : null
    const hasNtp = !!(ntpDate && ntpDate.getFullYear() >= 2025)
    if (!hasNtp) {
      ntp = 'bad'
      const waitingOn = ntpWaiting >= 0 ? String(rawFor(ntpWaiting) ?? '').trim() : ''
      parts.push(waitingOn ? `🔴 NTP pending — ${waitingOn}` : '🔴 NTP pending')
    }

    const matDate = matA >= 0 ? parseDateAny(rawFor(matA)) : null
    const hasMat = !!(matDate && matDate.getFullYear() >= 2020)
    if (!hasMat) {
      mat = 'bad'
      const forecast = matForecast >= 0 ? cellDisplayValue(rawFor(matForecast), true).text : ''
      parts.push(forecast ? `🔴 Material not received — forecast ${forecast}` : '🔴 Material not received')
    }

    const spoDate = spo >= 0 ? parseDateAny(rawFor(spo)) : null
    if (!spoDate) {
      const spoRequestDate = spoRequest >= 0 ? parseDateAny(rawFor(spoRequest)) : null
      if (spoRequestDate) {
        spoState = 'wait'
        parts.push('📨 SPO requested — pending creation')
      } else {
        spoState = 'bad'
        parts.push('🔴 SPO not requested')
      }
    }

    return { parts, ntp, mat, spo: spoState }
  }, [blockerSourceCols, changeMap, headers])

  const blockersText = useCallback(
    (row: TrackerRowData): string => blockersInfo(row).parts.join(' | ') || '✅ No blockers',
    [blockersInfo]
  )

  // Row's own General Contractor value (honoring a pending edit to that
  // column, same as every other lookup here) — Crew's dropdown option count
  // is scoped to this row's GC via crewCountForGc.
  const rowGc = useCallback((row: TrackerRowData): string => {
    if (gcColIdx < 0) return ''
    const change = changeMap.get(`${row.rowKey}|General Contractor`)
    return String((change ? change.newValue : row.cells[gcColIdx]) ?? '').trim()
  }, [gcColIdx, changeMap])

  const crewMaxFor = useCallback((row: TrackerRowData): number => crewCountForGc(program, rowGc(row)), [program, rowGc])

  // Display text for a cell, honoring an in-flight edit override. Shared by
  // search, the per-column checklists, and the column-filter pass so all three
  // agree on what a cell "contains".
  const cellText = useCallback((row: TrackerRowData, col: GridColumn): string => {
    if (col.isBlockers) return blockersText(row)
    if (col.isCrew) return crewAssignments[row.hop] || ''
    if (col.isCxComments) return (cxCommentHistory[`${CX_COMMENTS_KEY_PREFIX}${row.rowKey}`] || [])[0]?.note || ''
    const change = changeMap.get(`${row.rowKey}|${col.name}`)
    if (change) return change.newValue ?? ''
    if (col.isHop) return row.hop
    return cellDisplayValue(row.cells[col.index], col.isDate).text
  }, [changeMap, blockersText, crewAssignments, cxCommentHistory])

  // --- Search filter. Scoped to every column in the sheet — NOT filteredColumns
  // (the current view's visible set) — so search behaves the same regardless
  // of which view you're on, matching what the placeholder text promises
  // ("Search all columns — HOP, GC, Path ID, PO number..."). Scoping this to
  // the visible columns instead used to mean a search term sitting in a
  // column the active view hides (true for every view except Default) just
  // silently never matched, with no visible reason why — exactly the "search
  // doesn't line up with what's on screen" symptom.
  const searchedRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase()
    if (!q) return trackerRows
    return trackerRows.filter(row =>
      allColumns.some(col => cellText(row, col).toLowerCase().includes(q))
    )
  }, [trackerRows, searchQuery, allColumns, cellText])

  const activeFilterCol = filterPanel ? colMap.get(filterPanel.col) : undefined

  // Rows a column's own checklist should be built from: search applied, plus
  // every OTHER column's active value filter (never this column's own — you're
  // in the middle of changing that one). Without this, filtering column A
  // then opening column B's dropdown showed every value B ever has anywhere
  // in the sheet, including combinations that can't coexist with A's filter —
  // pick one of those and you'd get zero rows with no visible reason why,
  // which reads exactly like "filters don't line up with what's on screen."
  const rowsForActiveChecklist = useMemo(() => {
    if (!activeFilterCol) return searchedRows
    const otherSpecs = Object.entries(columnFilters)
      .filter(([name, f]) => name !== activeFilterCol.name && f.selectedValues !== null)
      .map(([name, f]) => ({ col: colMap.get(name), allowed: new Set(f.selectedValues as string[]) }))
      .filter((s): s is { col: GridColumn; allowed: Set<string> } => !!s.col)
    if (otherSpecs.length === 0) return searchedRows
    return searchedRows.filter(row => otherSpecs.every(s => s.allowed.has(cellText(row, s.col))))
  }, [activeFilterCol, searchedRows, columnFilters, colMap, cellText])

  // Unique values for the filter checklist — computed for only the column
  // whose dropdown is actually open, not every visible column. This used to
  // scan every column x every row (up to 100+ columns in the Default view)
  // on every render where the row or column set changed, including every
  // view switch — an O(columns x rows) pass that was the main source of the
  // sluggishness switching views, worse now that a HOP's two site rows both
  // show (roughly doubling row count). A filter dropdown only ever needs one
  // column's values at a time, so there's no reason to compute the rest.
  const activeColumnValues = useMemo(() => {
    if (!activeFilterCol) return []
    const set = new Set<string>()
    for (const row of rowsForActiveChecklist) set.add(cellText(row, activeFilterCol))
    // Blank always sorts last, independent of the value sort below — same
    // "blanks at the bottom" rule the grid's own column sort follows (see
    // compareRowsOnColumn/isBlankOnColumn).
    const hasBlank = set.delete('')
    const arr = Array.from(set)
    if (activeFilterCol.isDate) {
      arr.sort((a, b) => (parseDateAny(a)?.getTime() ?? -Infinity) - (parseDateAny(b)?.getTime() ?? -Infinity))
    } else {
      arr.sort((a, b) => a.localeCompare(b))
    }
    if (hasBlank) arr.push('')
    return arr
  }, [activeFilterCol, rowsForActiveChecklist, cellText])

  // --- Column filters applied on top of the search filter. Single pass across
  // every active column filter simultaneously (never a sequential loop), then
  // one optional sort by whichever column currently holds a sort.
  // Date sort compares the raw cell value's parsed epoch directly, not the
  // already-formatted display string re-parsed a second time — going
  // Date -> "3/15/2026" -> Date again is lossy (a fresh Date parsed from a
  // locale string picks it up at local midnight, which can land on a
  // different calendar day than the original UTC value depending on the
  // viewer's timezone) and was corrupting sort order for populated dates.
  const dateSortValue = useCallback((row: TrackerRowData, col: GridColumn): number | null => {
    const change = changeMap.get(`${row.rowKey}|${col.name}`)
    const raw = change ? change.newValue : row.cells[col.index]
    const d = parseDateAny(raw)
    return d ? d.getTime() : null
  }, [changeMap])

  const compareRowsOnColumn = useCallback((a: TrackerRowData, b: TrackerRowData, col: GridColumn): number => {
    if (col.isDate) {
      const da = dateSortValue(a, col)
      const db = dateSortValue(b, col)
      return (da ?? -Infinity) - (db ?? -Infinity)
    }
    return cellText(a, col).localeCompare(cellText(b, col))
  }, [dateSortValue, cellText])

  // Blank always sorts to the bottom of the grid on this column, whichever
  // direction the sort runs — checked ahead of compareRowsOnColumn (below)
  // instead of folded into it, since flipping the sign for a descending sort
  // would otherwise flip blank-last into blank-first too.
  const isBlankOnColumn = useCallback((row: TrackerRowData, col: GridColumn): boolean => {
    if (col.isDate) return dateSortValue(row, col) === null
    return cellText(row, col) === ''
  }, [dateSortValue, cellText])

  const displayRows = useMemo(() => {
    const valueSpecs = Object.entries(columnFilters)
      .filter(([, f]) => f.selectedValues !== null)
      .map(([name, f]) => ({ col: colMap.get(name), allowed: new Set(f.selectedValues as string[]) }))
      .filter((s): s is { col: GridColumn; allowed: Set<string> } => !!s.col)

    let rows = searchedRows
    if (valueSpecs.length > 0) {
      rows = rows.filter(row => valueSpecs.every(s => s.allowed.has(cellText(row, s.col))))
    }

    // Excel-style stacked sort — sortOrder[0] is the primary key, each
    // subsequent entry only breaks ties left by the ones before it.
    const levels = sortOrder
      .map(s => ({ col: colMap.get(s.name), dir: s.dir }))
      .filter((l): l is { col: GridColumn; dir: ColSort } => !!l.col)
    if (levels.length > 0) {
      rows = [...rows].sort((a, b) => {
        for (const { col, dir } of levels) {
          if (col.isDate) {
            // A date column can also hold words ("Delivered", "at LSC",
            // "SDS requested"). Order: real dates, then those words grouped
            // together A-Z, then truly blank cells — in either direction.
            // (Words used to count as blank, so every row holding a word was
            // left unsorted at the bottom.)
            const tier = (r: TrackerRowData) =>
              dateSortValue(r, col) !== null ? 0 : (cellText(r, col) !== '' ? 1 : 2)
            const ta = tier(a), tb = tier(b)
            if (ta !== tb) return ta - tb
            if (ta === 2) continue // both blank — fall through to the next sort key
            const c = ta === 0 ? compareRowsOnColumn(a, b, col) : cellText(a, col).localeCompare(cellText(b, col))
            if (c !== 0) return dir === 'asc' ? c : -c
            continue
          }
          const blankA = isBlankOnColumn(a, col)
          const blankB = isBlankOnColumn(b, col)
          if (blankA && blankB) continue // tie on this level — fall through to the next sort key
          if (blankA) return 1
          if (blankB) return -1
          const cmp = compareRowsOnColumn(a, b, col)
          if (cmp !== 0) return dir === 'asc' ? cmp : -cmp
        }
        return 0
      })
    }
    return rows
  }, [searchedRows, columnFilters, sortOrder, colMap, cellText, dateSortValue, compareRowsOnColumn, isBlankOnColumn])

  // Vertical virtualization — same idea, over the filtered/sorted HOP row list.
  const { visibleRows, topSpacerHeight, bottomSpacerHeight } = useMemo(() => {
    const totalRows = displayRows.length
    const visibleSlots = Math.ceil(viewportSize.height / ROW_HEIGHT) + ROW_BUFFER * 2
    // scrollTop reflects wherever the container was scrolled to under the
    // *previous* (possibly much longer) row set — a search/filter that
    // shrinks the result set doesn't move the real scrollbar, so without
    // clamping, `start` could land past the new, shorter `totalRows`. That
    // made `.slice(start, end)` come back empty (start > end) with a huge
    // top spacer — the grid would render nothing and just look frozen, even
    // though the "Showing N of M" count above it was already correct.
    const rawStart = Math.floor(scrollTop / ROW_HEIGHT) - ROW_BUFFER
    const start = Math.max(0, Math.min(rawStart, totalRows))
    const end = Math.min(totalRows, start + visibleSlots)
    return {
      visibleRows: displayRows.slice(start, end).map((row, i) => ({ row, rowIndex: start + i })),
      topSpacerHeight: start * ROW_HEIGHT,
      bottomSpacerHeight: (totalRows - end) * ROW_HEIGHT,
    }
  }, [displayRows, scrollTop, viewportSize.height])

  const spacerColCount = frozenColumns.length + 2 + renderedColumns.length
  const tableWidth = frozenTotalWidth + colOffsets.total

  const isColFilterActive = (name: string) => !!columnFilters[name] || sortOrder.some(s => s.name === name)
  // 1-based priority + direction arrow for a column currently part of the
  // stacked sort — e.g. "1↑" for the primary key, "2↓" for the next tiebreaker.
  const sortBadge = (name: string): string | null => {
    const idx = sortOrder.findIndex(s => s.name === name)
    if (idx === -1) return null
    return `${idx + 1}${sortOrder[idx].dir === 'asc' ? '↑' : '↓'}`
  }

  // Master "clear everything" — every value filter and every level of the
  // stacked sort, same as Excel's Data > Clear (search stays untouched, same
  // as Excel not treating its separate Find box as part of the filter state).
  const clearAllSortsAndFilters = () => {
    setColumnFilters({})
    setSortOrder([])
    setFilterPanel(null)
  }

  // Clears just this one column's value filter and sort level, leaving every
  // other column's filter/sort untouched — the per-column counterpart to
  // clearAllSortsAndFilters, so removing one filter doesn't require wiping
  // the whole grid's filter/sort state.
  const clearColumnFilter = (name: string, e: React.MouseEvent) => {
    e.stopPropagation()
    setColumnFilters(prev => {
      if (!(name in prev)) return prev
      const next = { ...prev }
      delete next[name]
      return next
    })
    setSortOrder(prev => prev.filter(s => s.name !== name))
  }

  const openColumnFilter = (name: string, e: React.MouseEvent) => {
    e.stopPropagation()
    if (filterPanel?.col === name) { setFilterPanel(null); return }
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect()
    setFilterPanel({
      col: name,
      top: Math.min(r.bottom + 4, window.innerHeight - 380),
      left: Math.max(8, Math.min(r.left, window.innerWidth - 272)),
    })
  }

  // Header contents (label + editor ✕ + filter ▼ + resize handle) — shared by
  // frozen and scrolling header cells so both render identically. The resize
  // handle is a thin absolutely-positioned strip on the right edge — the
  // parent <th> is position:sticky, which (like position:relative) is a valid
  // containing block for it.
  const headerContent = (col: GridColumn) => {
    const badge = sortBadge(col.name)
    return (
    <>
      <div className="flex items-start justify-between gap-1">
        <span className="whitespace-normal break-words leading-tight line-clamp-2" title={col.name}>{col.name}</span>
        <div className="flex items-center gap-1 flex-shrink-0 pt-0.5">
          {badge && (
            <span
              title="Sort priority — click the ▼ menu to change or clear it"
              className="text-xs font-bold px-1 rounded"
              style={{ backgroundColor: '#FFD166', color: NAVY }}
            >
              {badge}
            </span>
          )}
          {editorMode && !col.isHop && (
            <button
              onClick={() => toggleDraftHidden(col.name)}
              className="text-red-300 hover:text-red-100 font-bold text-xs"
              title="Hide column"
            >
              ✕
            </button>
          )}
          {isColFilterActive(col.name) && (
            <button
              onClick={(e) => clearColumnFilter(col.name, e)}
              title="Clear this column's filter/sort"
              className="leading-none font-bold hover:brightness-125"
              style={{ fontSize: 10, color: '#FFD166' }}
            >
              ✕
            </button>
          )}
          <button
            data-col-filter-btn
            onClick={(e) => openColumnFilter(col.name, e)}
            title="Filter / sort column"
            className="leading-none"
            // Headers are navy, so an active filter reads as a bright filled
            // marker rather than "navy on navy".
            style={{ fontSize: 10, color: isColFilterActive(col.name) ? '#FFD166' : 'rgba(255,255,255,0.5)' }}
          >
            ▼
          </button>
        </div>
      </div>
      <div
        onMouseDown={(e) => startColumnResize(col.name, col.width, e)}
        onClick={(e) => e.stopPropagation()}
        title="Drag to resize column"
        style={{ position: 'absolute', top: 0, right: 0, bottom: 0, width: 6, cursor: 'col-resize', zIndex: 5 }}
        className="hover:bg-blue-300/60"
      />
    </>
    )
  }

  const viewBtnClass = (name: string) =>
    `px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${activeViewName === name && !editorMode ? 'text-white' : 'bg-gray-200 text-gray-700 hover:bg-gray-300'}`

  return (
    <div className="min-h-screen bg-gray-100 text-gray-900 p-4">
      <BackToDashboard />

      <style>{`
        .tracker-scroll::-webkit-scrollbar { width: 12px; height: 12px; }
        .tracker-scroll::-webkit-scrollbar-track { background: #f1f2f4; border-radius: 6px; }
        .tracker-scroll::-webkit-scrollbar-thumb { background: #b8bcc4; border-radius: 6px; border: 3px solid #f1f2f4; }
        .tracker-scroll::-webkit-scrollbar-thumb:hover { background: #8b9099; }
        .tracker-scroll::-webkit-scrollbar-corner { background: #f1f2f4; }
        .tracker-scroll { scrollbar-width: thin; scrollbar-color: #b8bcc4 #f1f2f4; }
      `}</style>

      <div className="flex items-center justify-between mb-3 flex-wrap gap-3">
        <h1 className="text-xl font-bold">📊 Tracker Grid</h1>

        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() => selectView('Default')}
            style={activeViewName === 'Default' && !editorMode ? { backgroundColor: NAVY } : undefined}
            className={viewBtnClass('Default')}
          >
            Default
          </button>
          {views.map(v => (
            <span key={v.name} className="inline-flex items-center gap-0.5">
              <button
                onClick={() => selectView(v.name)}
                onContextMenu={(e) => { e.preventDefault(); deleteView(v.name) }}
                onTouchStart={() => handleTouchStart(v.name)}
                onTouchEnd={handleTouchEnd}
                style={activeViewName === v.name && !editorMode ? { backgroundColor: NAVY } : undefined}
                className={viewBtnClass(v.name)}
                title="Right-click or long-press to delete"
              >
                {v.name}
              </button>
              <button
                onClick={() => editView(v)}
                className="px-1 text-xs text-gray-500 hover:text-gray-900"
                title={`Edit "${v.name}"`}
              >
                ✏️
              </button>
              <button
                onClick={() => duplicateView(v)}
                className="px-1 text-xs text-gray-500 hover:text-gray-900"
                title={`Duplicate "${v.name}" — build a new view starting from its columns and filter/sort`}
              >
                ⧉
              </button>
              <button
                onClick={() => deleteView(v.name)}
                className="px-1 text-xs text-gray-500 hover:text-red-600"
                title={`Delete "${v.name}"`}
              >
                🗑️
              </button>
            </span>
          ))}
          <button
            onClick={enterEditorMode}
            className="px-3 py-1.5 rounded-lg text-xs font-semibold border border-dashed border-gray-400 text-gray-600 hover:bg-gray-200"
          >
            + Create View
          </button>
        </div>

        <div className="flex items-center gap-2">
          {pendingChanges.length > 0 && (
            <button
              onClick={() => setShowPendingPanel(s => !s)}
              className="bg-amber-500 hover:bg-amber-600 text-white px-4 py-2 rounded-lg text-sm font-semibold"
            >
              📋 Pending Updates ({pendingChanges.length})
            </button>
          )}
          <button
            onClick={clearChanges}
            disabled={pendingChanges.length === 0}
            className="bg-gray-600 hover:bg-gray-700 disabled:opacity-40 disabled:cursor-not-allowed text-white px-4 py-2 rounded-lg text-sm font-semibold"
          >
            🗑 Clear Changes
          </button>
        </div>
      </div>

      {/* Pending Updates panel — same shape as GC/CM view's PM Updates panel:
          a searchable, sortable table with a Done checkbox per row, persisted
          to Supabase on every change (via toggleChangeCompleted/persistChanges). */}
      {showPendingPanel && pendingChanges.length > 0 && (
        <div className="mb-4 bg-amber-50 border border-amber-300 rounded-xl p-4">
          <div className="flex items-center justify-between mb-3 flex-wrap gap-2">
            <h2 className="text-amber-900 font-bold text-base">📋 Pending Updates — All Views Combined</h2>
            <div className="flex gap-2 items-center flex-wrap">
              <input
                type="text"
                placeholder="Search HOP or field..."
                value={pendingSearch}
                onChange={(e) => setPendingSearch(e.target.value)}
                className="bg-white border border-amber-300 text-amber-900 text-xs rounded px-2 py-1 w-44 focus:outline-none focus:border-amber-500"
              />
              <button
                onClick={() => setPendingSortField(prev => prev === 'field' ? 'hop' : 'field')}
                className="bg-amber-200 hover:bg-amber-300 text-amber-900 text-xs px-3 py-1 rounded font-semibold"
              >
                Sort by {pendingSortField === 'field' ? 'Field ↑' : 'HOP ↑'}
              </button>
            </div>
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
                {[...pendingChanges]
                  .filter(c => {
                    if (!pendingSearch) return true
                    const q = pendingSearch.toLowerCase()
                    return c.hop.toLowerCase().includes(q) || c.field.toLowerCase().includes(q)
                  })
                  .sort((a, b) => pendingSortField === 'field' ? a.field.localeCompare(b.field) : a.hop.localeCompare(b.hop))
                  .map(c => (
                    <tr key={`${c.source}-${c.hop}-${c.field}-${c.timestamp}`} className={`border-t border-amber-200 ${c.completed ? 'opacity-40' : ''}`}>
                      <td className="p-2">
                        <input
                          type="checkbox"
                          checked={c.completed || false}
                          onChange={() => toggleChangeCompleted(c.hop, c.field, c.timestamp)}
                          className="w-4 h-4 cursor-pointer accent-green-600"
                        />
                      </td>
                      <td className="p-2">
                        <span className={`text-xs font-semibold px-2 py-0.5 rounded-full whitespace-nowrap ${SOURCE_BADGE_CLASSES[c.source]}`}>
                          {SOURCE_LABELS[c.source]}
                        </span>
                      </td>
                      <td className={`p-2 font-semibold ${c.completed ? 'line-through text-gray-500' : 'text-gray-900'}`}>{c.hop}</td>
                      <td className={`p-2 ${c.completed ? 'line-through text-gray-500' : 'text-amber-800'}`}>{c.field}</td>
                      <td className="p-2 text-gray-500">{c.oldValue || '—'}</td>
                      <td className={`p-2 font-bold ${c.completed ? 'text-gray-500' : 'text-green-700'}`}>{c.newValue}</td>
                      <td className="p-2 text-gray-500">{new Date(c.timestamp).toLocaleString()}</td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
          <div className="mt-4 flex gap-3">
            <button onClick={clearCompletedChanges} className="bg-green-700 hover:bg-green-600 text-white px-4 py-2 rounded text-sm font-semibold">
              ✅ Clear Completed
            </button>
            <button onClick={clearChanges} className="bg-gray-600 hover:bg-gray-500 text-white px-4 py-2 rounded text-sm">
              🗑 Clear All
            </button>
          </div>
        </div>
      )}

      {editorMode && (
        <div className="mb-3 bg-blue-50 border border-blue-300 rounded-lg p-3">
          <div className="flex items-center justify-between flex-wrap gap-2 mb-2">
            <p className="text-sm text-blue-900 font-semibold">
              {editingViewName
                ? `Editing view "${editingViewName}" — click ✕ on any column to hide it`
                : 'Column Editor Mode — click ✕ on any column to hide it from this view'}
              <span className="font-normal text-blue-700"> · whatever filter/sort is set on the grid right now (via each column ▼ menu) saves with this view too</span>
            </p>
            <div className="flex items-center gap-2">
              {!savePromptOpen ? (
                <>
                  <button onClick={() => setSavePromptOpen(true)} className="bg-blue-600 hover:bg-blue-700 text-white text-xs px-3 py-1.5 rounded font-semibold">
                    Save View
                  </button>
                  <button onClick={cancelEditorMode} className="bg-gray-300 hover:bg-gray-400 text-gray-800 text-xs px-3 py-1.5 rounded font-semibold">
                    Cancel
                  </button>
                </>
              ) : (
                <>
                  <input
                    autoFocus
                    type="text"
                    value={viewNameDraft}
                    onChange={(e) => setViewNameDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') confirmSaveView()
                      else if (e.key === 'Escape') setSavePromptOpen(false)
                    }}
                    placeholder="View name..."
                    className="text-xs px-2 py-1 border border-blue-400 rounded focus:outline-none"
                  />
                  <button onClick={confirmSaveView} className="bg-green-600 hover:bg-green-700 text-white text-xs px-3 py-1.5 rounded font-semibold">
                    ✓ Save
                  </button>
                  <button onClick={cancelEditorMode} className="bg-gray-300 hover:bg-gray-400 text-gray-800 text-xs px-3 py-1.5 rounded font-semibold">
                    Cancel
                  </button>
                </>
              )}
            </div>
          </div>
          {draftHidden.size > 0 && (
            <div>
              <p className="text-xs text-gray-500 mb-1">Hidden Columns</p>
              <div className="flex flex-wrap gap-1">
                {Array.from(draftHidden).map(name => (
                  <span key={name} className="inline-flex items-center gap-1 bg-gray-300 text-gray-700 text-xs px-2 py-1 rounded-full">
                    {name}
                    <button onClick={() => restoreDraftHidden(name)} className="font-bold text-green-700 hover:text-green-900" title="Restore column">+</button>
                  </span>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {!isAuthenticated && (
        <div className="bg-white border border-gray-300 rounded-lg px-4 py-8 text-center text-gray-500">
          <p className="mb-3">Sign in with your Nokia account to load the tracker from SharePoint.</p>
          <div className="flex justify-center"><MicrosoftLogin /></div>
        </div>
      )}
      {isAuthenticated && !loaded && (
        <div className="bg-white border border-gray-300 rounded-lg px-4 py-8 text-center text-gray-500">
          {spPhase === 'parsing' ? 'Parsing tracker…' : spPhase === 'building' ? 'Building view…' : 'Downloading tracker from SharePoint…'}
        </div>
      )}
      {isAuthenticated && loaded && headers.length === 0 && (
        <div className="bg-white border border-gray-300 rounded-lg px-4 py-8 text-center text-gray-500">
          Could not read the tracker from SharePoint — no HOP header row found.
        </div>
      )}

      {isAuthenticated && loaded && headers.length > 0 && (
        <div className="mb-2">
          <SharePointSourceLine fileKey="tracker" />
        </div>
      )}

      {isAuthenticated && loaded && headers.length > 0 && (
        <div className="mb-3 flex items-center gap-3 flex-wrap">
          <div className="relative flex-1 min-w-[280px] max-w-2xl">
            <input
              type="text"
              value={searchInput}
              onChange={(e) => setSearchInput(e.target.value)}
              placeholder="Search all columns — HOP, GC, Path ID, PO number..."
              className="w-full pl-3 pr-8 py-2 text-sm border border-gray-300 rounded-lg focus:outline-none focus:border-blue-500"
            />
            {searchInput && (
              <button
                onClick={() => setSearchInput('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-gray-400 hover:text-gray-700 text-lg leading-none"
                title="Clear search"
              >
                ×
              </button>
            )}
          </div>
          <span className="text-xs font-semibold text-gray-600">
            Showing {displayRows.length} of {trackerRows.length} HOPs
          </span>
          {(Object.keys(columnFilters).length > 0 || sortOrder.length > 0) && (
            <button
              onClick={clearAllSortsAndFilters}
              className="text-xs font-semibold text-red-600 hover:text-red-800 underline"
              title="Remove every column filter and every level of the sort"
            >
              ✕ Clear All Filters & Sorts
            </button>
          )}
        </div>
      )}

      {isAuthenticated && loaded && headers.length > 0 && (
        <div
          ref={scrollContainerRef}
          onScroll={handleGridScroll}
          className="border border-gray-300 rounded-lg bg-white tracker-scroll"
          style={{ overflowX: 'scroll', overflowY: 'auto', height: 'calc(100vh - 300px)' }}
        >
          <table style={{ tableLayout: 'fixed', borderCollapse: 'collapse', width: tableWidth }}>
            <colgroup>
              {frozenColumns.map(c => <col key={c.name} style={{ width: c.width }} />)}
              <col style={{ width: leftSpacerWidth }} />
              {renderedColumns.map(c => <col key={c.name} style={{ width: c.width }} />)}
              <col style={{ width: rightSpacerWidth }} />
            </colgroup>
            <thead>
              <tr>
                {frozenColumns.map((col, i) => (
                  <th
                    key={col.name}
                    style={{
                      position: 'sticky',
                      top: 0,
                      left: frozenLeft[i],
                      // Above the scrolling headers (z 20) so the corner stays clean.
                      zIndex: 30,
                      backgroundColor: NAVY,
                      height: HEADER_HEIGHT,
                      boxShadow: FROZEN_SHADOW,
                    }}
                    className="text-white text-xs font-bold px-2 py-2 text-left border-r border-b border-blue-900"
                  >
                    {headerContent(col)}
                  </th>
                ))}
                <th style={{ position: 'sticky', top: 0, zIndex: 20, backgroundColor: NAVY }} />
                {renderedColumns.map(col => (
                  <th
                    key={col.name}
                    style={{ position: 'sticky', top: 0, zIndex: 20, backgroundColor: NAVY, height: HEADER_HEIGHT }}
                    className="text-white text-xs font-bold px-2 py-2 text-left border-r border-b border-blue-900"
                  >
                    {headerContent(col)}
                  </th>
                ))}
                <th style={{ position: 'sticky', top: 0, zIndex: 20, backgroundColor: NAVY }} />
              </tr>
            </thead>
            <tbody>
              {topSpacerHeight > 0 && (
                <tr style={{ height: topSpacerHeight }}>
                  <td colSpan={spacerColCount} style={{ padding: 0, border: 'none' }} />
                </tr>
              )}
              {visibleRows.map(({ row, rowIndex }) => {
                const isSelected = row.rowKey === selectedRowKey
                // rowBg is always one of three fully-opaque colors (white / zebra
                // gray / selected blue) — safe to reuse on the frozen (sticky)
                // columns too, so scrolling cells still never show through
                // underneath them, but the zebra striping matches across the
                // frozen/scrolling boundary instead of the frozen side always
                // reading solid white.
                const rowBg = isSelected ? SELECTED_ROW : (rowIndex % 2 === 1 ? ALT_ROW : '#FFFFFF')
                return (
                  <tr key={row.rowKey} onClick={() => handleRowClick(row.rowKey)} style={{ height: ROW_HEIGHT, cursor: 'pointer' }}>
                    {frozenColumns.map((col, i) => {
                      if (col.isHop) {
                        return (
                          <td
                            key={col.name}
                            style={{
                              position: 'sticky',
                              left: frozenLeft[i],
                              zIndex: 10,
                              backgroundColor: rowBg,
                              color: NAVY,
                              height: ROW_HEIGHT,
                              boxShadow: FROZEN_SHADOW,
                            }}
                            className="px-2 py-1 text-xs font-bold whitespace-nowrap border-r border-b border-gray-200"
                          >
                            <button
                              onClick={(e) => { e.stopPropagation(); setExpandedCardValues(new Set()); setHopCardHop(row.hop) }}
                              className="underline decoration-dotted hover:text-blue-700 hover:decoration-solid text-left"
                              title="View HOP detail card"
                            >
                              {row.hop}
                            </button>
                          </td>
                        )
                      }
                      if (col.isCrew) {
                        const crew = crewAssignments[row.hop] || ''
                        const max = crewMaxFor(row)
                        return (
                          <td
                            key={col.name}
                            style={{
                              position: 'sticky',
                              left: frozenLeft[i],
                              zIndex: 10,
                              backgroundColor: rowBg,
                              height: ROW_HEIGHT,
                              boxShadow: FROZEN_SHADOW,
                            }}
                            className="px-1 py-1 border-r border-b border-gray-200"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <select
                              value={crew}
                              onChange={(e) => setCrewForHop(row.hop, e.target.value)}
                              className="w-full bg-white text-gray-800 text-xs rounded px-1 py-1 border border-gray-300 focus:outline-none focus:border-blue-500"
                            >
                              <option value="">--</option>
                              {Array.from({ length: max }, (_, idx) => `Crew ${idx + 1}`).map(c => (
                                <option key={c} value={c}>{c}</option>
                              ))}
                            </select>
                          </td>
                        )
                      }
                      if (col.isBlockers) {
                        const text = blockersText(row)
                        return (
                          <td
                            key={col.name}
                            style={{
                              position: 'sticky',
                              left: frozenLeft[i],
                              zIndex: 10,
                              backgroundColor: rowBg,
                              height: ROW_HEIGHT,
                              boxShadow: FROZEN_SHADOW,
                            }}
                            className="px-2 py-1 text-xs whitespace-nowrap border-r border-b border-gray-200 overflow-hidden text-ellipsis"
                            title={text}
                          >
                            <BlockerChips info={blockersInfo(row)} />
                          </td>
                        )
                      }
                      const raw = row.cells[col.index]
                      const { text: displayValue, treatAsDate } = cellDisplayValue(raw, col.isDate)
                      const change = changeMap.get(`${row.rowKey}|${col.name}`)
                      const shown = change ? change.newValue : displayValue
                      const isEditing = editingCell?.rowKey === row.rowKey && editingCell?.field === col.name
                      const cellProps: CellProps = {
                        displayValue: shown,
                        isChanged: !!change,
                        isEditing,
                        rowBg,
                        stickyLeft: frozenLeft[i],
                        onStartEdit: () => setEditingCell({ rowKey: row.rowKey, field: col.name }),
                        onCommit: (newValue: string) => saveEdit(row.rowKey, row.hop, col.name, displayValue, newValue),
                        onCancel: () => setEditingCell(null),
                      }
                      return treatAsDate
                        ? <DatePickerCell key={col.name} {...cellProps} />
                        : <EditableCell key={col.name} {...cellProps} />
                    })}
                    <td style={{ backgroundColor: rowBg, height: ROW_HEIGHT }} />
                    {renderedColumns.map(col => {
                      if (col.isHop) {
                        return (
                          <td
                            key={col.name}
                            style={{ backgroundColor: rowBg, color: NAVY, height: ROW_HEIGHT }}
                            className="px-2 py-1 text-xs font-bold whitespace-nowrap border-r border-b border-gray-200"
                          >
                            {row.hop}
                          </td>
                        )
                      }
                      if (col.isBlockers) {
                        const text = blockersText(row)
                        return (
                          <td
                            key={col.name}
                            style={{ backgroundColor: rowBg, height: ROW_HEIGHT }}
                            className="px-2 py-1 text-xs whitespace-nowrap border-r border-b border-gray-200 overflow-hidden text-ellipsis"
                            title={text}
                          >
                            <BlockerChips info={blockersInfo(row)} />
                          </td>
                        )
                      }
                      if (col.isCxComments) {
                        const key = `${CX_COMMENTS_KEY_PREFIX}${row.rowKey}`
                        const history = cxCommentHistory[key] || []
                        return (
                          <td
                            key={col.name}
                            style={{ backgroundColor: rowBg, height: ROW_HEIGHT }}
                            className="px-1 py-1 border-r border-b border-gray-200"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <div className="flex items-center gap-1">
                              <input
                                type="text"
                                placeholder="Add comment…"
                                value={cxCommentDrafts[row.rowKey] || ''}
                                onChange={(e) => setCxCommentDrafts(prev => ({ ...prev, [row.rowKey]: e.target.value }))}
                                onKeyDown={(e) => { if (e.key === 'Enter') saveCxComment(row) }}
                                className="w-full text-xs rounded px-1.5 py-1 border border-gray-300 focus:outline-none focus:border-blue-500"
                              />
                              <button
                                onClick={() => saveCxComment(row)}
                                title="Save comment"
                                className="shrink-0 text-xs bg-blue-600 hover:bg-blue-700 text-white rounded px-1.5 py-1 font-semibold"
                              >
                                💾
                              </button>
                              {history.length > 0 && (
                                <button
                                  onClick={() => setCxCommentsModalRowKey(row.rowKey)}
                                  title="View comment history"
                                  className="shrink-0 text-xs bg-gray-200 hover:bg-gray-300 text-gray-700 rounded px-1.5 py-1 font-semibold"
                                >
                                  💬{history.length}
                                </button>
                              )}
                            </div>
                          </td>
                        )
                      }
                      if (col.isCxNotes) {
                        const raw = row.cells[col.index]
                        const { text: rawDisplay } = cellDisplayValue(raw, false)
                        const change = changeMap.get(`${row.rowKey}|${col.name}`)
                        const shown = change ? change.newValue : rawDisplay
                        return (
                          <td
                            key={col.name}
                            style={{ backgroundColor: change ? AMBER : rowBg, height: ROW_HEIGHT }}
                            className="px-1 py-1 border-r border-b border-gray-200"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <button
                              onClick={() => { setCxNotesDraft(shown); setCxNotesModalRowKey(row.rowKey) }}
                              title={shown || 'No CX Notes yet — click to add'}
                              className="w-full text-left text-xs px-1.5 py-1 rounded hover:bg-blue-50 whitespace-nowrap overflow-hidden text-ellipsis flex items-center gap-1"
                            >
                              <span className="shrink-0">📝</span>
                              {shown
                                ? <span className="truncate">{shown}</span>
                                : <span className="text-gray-300">—</span>}
                            </button>
                          </td>
                        )
                      }
                      const raw = row.cells[col.index]
                      const { text: displayValue, treatAsDate } = cellDisplayValue(raw, col.isDate)
                      const change = changeMap.get(`${row.rowKey}|${col.name}`)
                      const shown = change ? change.newValue : displayValue
                      const isEditing = editingCell?.rowKey === row.rowKey && editingCell?.field === col.name
                      const cellProps: CellProps = {
                        displayValue: shown,
                        isChanged: !!change,
                        isEditing,
                        rowBg,
                        onStartEdit: () => setEditingCell({ rowKey: row.rowKey, field: col.name }),
                        onCommit: (newValue: string) => saveEdit(row.rowKey, row.hop, col.name, displayValue, newValue),
                        onCancel: () => setEditingCell(null),
                        ...(col.name === 'MS15 Implementation Start F' ? {
                          quickFill: {
                            label: `+${BUILD_TIME_DAYS}d → Fc End`,
                            onClick: (draftValue: string) => applyTenDayBuildTime(row, displayValue, draftValue),
                          },
                        } : {}),
                      }
                      return treatAsDate
                        ? <DatePickerCell key={col.name} {...cellProps} />
                        : <EditableCell key={col.name} {...cellProps} />
                    })}
                    <td style={{ backgroundColor: rowBg, height: ROW_HEIGHT }} />
                  </tr>
                )
              })}
              {bottomSpacerHeight > 0 && (
                <tr style={{ height: bottomSpacerHeight }}>
                  <td colSpan={spacerColCount} style={{ padding: 0, border: 'none' }} />
                </tr>
              )}
            </tbody>
          </table>
        </div>
      )}

      {filterPanel && activeFilterCol && (
        <ColumnFilterPanel
          key={filterPanel.col}
          panelRef={filterPanelRef}
          columnName={activeFilterCol.name}
          isDateCol={activeFilterCol.isDate}
          values={activeColumnValues}
          current={{
            sort: sortOrder.find(s => s.name === activeFilterCol.name)?.dir ?? null,
            selectedValues: columnFilters[activeFilterCol.name]?.selectedValues ?? null,
          }}
          pos={{ top: filterPanel.top, left: filterPanel.left }}
          onClose={() => setFilterPanel(null)}
          onApply={(state) => {
            const name = activeFilterCol.name

            // Sort is tracked separately from value filters (see sortOrder).
            // Behaves like Excel's successive sorts: the column you sort NOW
            // becomes the primary key, and columns sorted earlier stay behind
            // it as tiebreakers (previously a newly sorted column was appended
            // as the LOWEST priority, so an earlier sort kept deciding the row
            // order and the new sort only touched rows that tied on it —
            // 12/2026 "only the first ~20 rows sort"). Applying a column's
            // panel without changing its sort (filter-only) leaves the order
            // of levels alone; clearing a column's sort removes only that level.
            setSortOrder(prev => {
              const idx = prev.findIndex(s => s.name === name)
              if (!state.sort) return prev.filter(s => s.name !== name)
              if (idx !== -1 && prev[idx].dir === state.sort) return prev
              return [{ name, dir: state.sort }, ...prev.filter(s => s.name !== name)]
            })

            setColumnFilters(prev => {
              const next = { ...prev }
              if (state.selectedValues === null) delete next[name]
              else next[name] = { sort: null, selectedValues: state.selectedValues }
              return next
            })
            setFilterPanel(null)
          }}
        />
      )}

      {cxCommentsModalRowKey && (() => {
        const modalRow = trackerRows.find(r => r.rowKey === cxCommentsModalRowKey)
        if (!modalRow) return null
        const key = `${CX_COMMENTS_KEY_PREFIX}${cxCommentsModalRowKey}`
        const history = cxCommentHistory[key] || []
        return (
          <div className="fixed inset-0 bg-black bg-opacity-40 z-50 flex items-start justify-center pt-20 px-4"
            onClick={() => setCxCommentsModalRowKey(null)}>
            <div className="bg-white rounded-xl border border-gray-300 w-full max-w-lg max-h-96 overflow-hidden shadow-2xl"
              onClick={(e) => e.stopPropagation()}>
              <div className="flex items-center justify-between p-4 border-b border-gray-200" style={{ backgroundColor: NAVY }}>
                <h2 className="text-base font-bold text-white">💬 CX Comments — {modalRow.hop}</h2>
                <button onClick={() => setCxCommentsModalRowKey(null)} className="text-white hover:text-gray-200 text-xl font-bold">✕</button>
              </div>
              <div className="p-4 overflow-y-auto max-h-64">
                {history.length === 0
                  ? <p className="text-sm text-gray-400">No comments yet</p>
                  : history.map((n, i) => (
                    <div key={n.id} className={`text-sm py-2 ${i > 0 ? 'border-t border-gray-200' : ''}`}>
                      <span className="text-gray-400 text-xs">{new Date(n.logged_at).toLocaleString()}</span>
                      <p className="text-gray-800">{n.note}</p>
                    </div>
                  ))
                }
              </div>
              <div className="flex items-center gap-2 p-3 border-t border-gray-200 bg-gray-50">
                <input
                  type="text"
                  placeholder="Add comment…"
                  value={cxCommentDrafts[modalRow.rowKey] || ''}
                  onChange={(e) => setCxCommentDrafts(prev => ({ ...prev, [modalRow.rowKey]: e.target.value }))}
                  onKeyDown={(e) => { if (e.key === 'Enter') saveCxComment(modalRow) }}
                  className="flex-1 text-sm rounded px-2 py-1.5 border border-gray-300 focus:outline-none focus:border-blue-500"
                />
                <button
                  onClick={() => saveCxComment(modalRow)}
                  className="text-sm bg-blue-600 hover:bg-blue-700 text-white rounded px-3 py-1.5 font-semibold"
                >
                  Save
                </button>
              </div>
            </div>
          </div>
        )
      })()}

      {cxNotesModalRowKey && (() => {
        const modalRow = trackerRows.find(r => r.rowKey === cxNotesModalRowKey)
        if (!modalRow) return null
        const cxNotesCol = allColumns.find(c => c.isCxNotes)
        if (!cxNotesCol) return null
        const raw = modalRow.cells[cxNotesCol.index]
        const { text: rawDisplay } = cellDisplayValue(raw, false)
        const change = changeMap.get(`${modalRow.rowKey}|${cxNotesCol.name}`)
        const originalValue = change ? change.newValue : rawDisplay
        const close = () => setCxNotesModalRowKey(null)
        const save = () => {
          saveEdit(modalRow.rowKey, modalRow.hop, cxNotesCol.name, originalValue, cxNotesDraft)
          close()
        }
        return (
          <div className="fixed inset-0 bg-black bg-opacity-40 z-50 flex items-start justify-center pt-20 px-4" onClick={close}>
            <div className="bg-white rounded-xl border border-gray-300 w-full max-w-lg max-h-[32rem] overflow-hidden shadow-2xl flex flex-col" onClick={(e) => e.stopPropagation()}>
              <div className="flex items-center justify-between p-4 border-b border-gray-200" style={{ backgroundColor: NAVY }}>
                <h2 className="text-base font-bold text-white">📝 CX Notes — {modalRow.hop}</h2>
                <button onClick={close} className="text-white hover:text-gray-200 text-xl font-bold">✕</button>
              </div>
              <div className="p-4 flex-1 overflow-y-auto">
                <textarea
                  autoFocus
                  value={cxNotesDraft}
                  onChange={(e) => setCxNotesDraft(e.target.value)}
                  placeholder="No CX Notes yet — add one below"
                  rows={10}
                  className="w-full text-sm rounded px-3 py-2 border border-gray-300 focus:outline-none focus:border-blue-500 resize-y"
                />
              </div>
              <div className="flex items-center justify-end gap-2 p-3 border-t border-gray-200 bg-gray-50">
                <button onClick={close} className="text-sm bg-gray-200 hover:bg-gray-300 text-gray-700 rounded px-3 py-1.5 font-semibold">Cancel</button>
                <button onClick={save} className="text-sm bg-blue-600 hover:bg-blue-700 text-white rounded px-3 py-1.5 font-semibold">Save</button>
              </div>
            </div>
          </div>
        )
      })()}

      {hopCardHop && (() => {
        const hopRows = trackerRows.filter(r => r.hop === hopCardHop)
        if (hopRows.length === 0) return null
        const cardColumns = HOP_CARD_COLUMNS
          .map(name => allColumns.find(c => c.name === name))
          .filter((c): c is GridColumn => !!c)

        const renderValue = (text: string, valueKey: string) => {
          const isLong = text.length > CARD_LONG_TEXT_THRESHOLD
          const expanded = expandedCardValues.has(valueKey)
          return (
            <div className="text-sm text-gray-800 break-words">
              <span className={!isLong || expanded ? '' : 'line-clamp-2'}>{text || '—'}</span>
              {isLong && (
                <button
                  onClick={() => setExpandedCardValues(prev => {
                    const next = new Set(prev)
                    if (next.has(valueKey)) next.delete(valueKey); else next.add(valueKey)
                    return next
                  })}
                  className="text-xs font-semibold text-blue-700 hover:underline mt-0.5 block"
                >
                  {expanded ? 'Show less' : 'Show more'}
                </button>
              )}
            </div>
          )
        }

        return (
          <div className="fixed inset-0 bg-black bg-opacity-40 z-50 flex items-end sm:items-center justify-center sm:p-4"
            onClick={() => setHopCardHop(null)}>
            <div className="bg-white w-full h-[90vh] rounded-t-2xl sm:h-auto sm:max-h-[85vh] sm:max-w-lg sm:rounded-xl border border-gray-300 overflow-hidden shadow-2xl flex flex-col"
              onClick={(e) => e.stopPropagation()}>
              <div className="flex items-center justify-between p-4 border-b border-gray-200 shrink-0" style={{ backgroundColor: NAVY }}>
                <h2 className="text-base font-bold text-white truncate pr-2">{hopCardHop}</h2>
                <button onClick={() => setHopCardHop(null)} className="text-white hover:text-gray-200 text-xl font-bold shrink-0">✕</button>
              </div>
              <div className="overflow-y-auto flex-1 divide-y divide-gray-100">
                {cardColumns.map(col => {
                  const values = hopRows.map(r => cellText(r, col))
                  const allSame = values.every(v => v.trim() === values[0].trim())
                  return (
                    <div key={col.name} className="px-4 py-2.5">
                      <div className="text-[11px] font-semibold uppercase tracking-wide text-gray-400">{col.name}</div>
                      {allSame ? (
                        <div className="mt-0.5">{renderValue(values[0], `${col.name}|0`)}</div>
                      ) : (
                        <div className="mt-0.5 space-y-1.5">
                          {values.map((v, i) => (
                            <div key={i}>
                              <span className="text-xs text-gray-400 mr-1.5">{hopRows.length > 1 ? `Site ${String.fromCharCode(65 + i)}:` : ''}</span>
                              {renderValue(v, `${col.name}|${i}`)}
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  )
                })}
              </div>
            </div>
          </div>
        )
      })()}
    </div>
  )
}
