'use client'

import { useState, useMemo } from 'react'
import { parseDateAny } from '../lib/grTracker'
import { foldKey, compareCellText } from '../lib/trackerSort'

const NAVY = '#124191'

export type ColSort = 'asc' | 'desc' | null
// `selectedValues === null` means "all values pass" — no value filtering.
// Values are matched case-insensitively (see foldKey), like Excel.
export interface ColumnFilterState {
  sort: ColSort
  selectedValues: string[] | null
}

// Excel-style per-column filter dropdown. Module scope so it isn't remounted on
// every parent render. Holds its own working state; nothing is applied to the
// grid until "Apply" is pressed.
//
// Excel behaviours mirrored here:
//  - the list shows EVERY value (scrollable), no cap;
//  - typing in the search box selects exactly the matching values, so Apply
//    filters to the matches; clearing the search restores the earlier selection;
//  - "Select All" while searching selects only the matches;
//  - "Delivered" and "delivered" are one entry;
//  - date columns list Year > Month > Day, then any words, then (blank).
export interface ColumnFilterPanelProps {
  panelRef: React.RefObject<HTMLDivElement | null>
  columnName: string
  isDateCol: boolean
  values: string[]
  current: ColumnFilterState | undefined
  pos: { top: number; left: number }
  onApply: (state: ColumnFilterState) => void
  onClose: () => void
}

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
// text) — those keep their own real label instead of all being mislabeled
// "(blank)" together.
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
  otherText.sort(compareCellText)
  return { tree, blanks, otherText }
}

function groupState(vals: string[], checked: Set<string>): 'all' | 'none' | 'some' {
  const n = vals.filter(v => checked.has(foldKey(v))).length
  if (n === 0) return 'none'
  if (n === vals.length) return 'all'
  return 'some'
}

export default function ColumnFilterPanel({ panelRef, columnName, isDateCol, values, current, pos, onApply, onClose }: ColumnFilterPanelProps) {
  const [sort, setSort] = useState<ColSort>(current?.sort ?? null)
  const [search, setSearch] = useState('')
  // `checked` holds case-folded keys (see foldKey) so case variants are one entry.
  const [checked, setChecked] = useState<Set<string>>(
    () => new Set((current?.selectedValues ?? values).map(foldKey))
  )
  // The selection from before a search started — restored if the search box is cleared.
  const [preSearch, setPreSearch] = useState<Set<string> | null>(null)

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
  const matches = (v: string, nq: string) => label(v).toLowerCase().includes(nq)
  const isOn = (v: string) => checked.has(foldKey(v))

  const toggle = (v: string) => setChecked(prev => {
    const n = new Set(prev)
    const k = foldKey(v)
    if (n.has(k)) n.delete(k)
    else n.add(k)
    return n
  })
  const toggleGroup = (vals: string[]) => setChecked(prev => {
    const n = new Set(prev)
    const keys = vals.map(foldKey)
    const allOn = keys.every(k => n.has(k))
    keys.forEach(k => (allOn ? n.delete(k) : n.add(k)))
    return n
  })

  const onSearch = (text: string) => {
    const nq = text.trim().toLowerCase()
    setSearch(text)
    if (nq) {
      if (!q) setPreSearch(checked)
      setChecked(new Set(values.filter(v => matches(v, nq)).map(foldKey)))
    } else if (q) {
      if (preSearch) setChecked(preSearch)
      setPreSearch(null)
    }
  }
  const selectAll = () => setChecked(new Set((q ? values.filter(v => matches(v, q)) : values).map(foldKey)))

  const valueKeys = useMemo(() => new Set(values.map(foldKey)), [values])
  const apply = () => {
    const allSelected = checked.size === valueKeys.size && Array.from(valueKeys).every(k => checked.has(k))
    onApply({ sort, selectedValues: allSelected ? null : Array.from(checked) })
  }
  const nothingMatches = q !== '' && !values.some(v => matches(v, q))

  // Flat (non-date) checklist — every value, scrollable.
  const shownFlat = q ? values.filter(v => matches(v, q)) : values

  // Grouped date checklist — while searching, only show groups containing a
  // match, force-expanded so the match is visible without extra clicks.
  const yearEntries = Array.from(dateTree.entries()).map(([year, months]) => {
    const monthEntries = Array.from(months.entries()).map(([month, vals]) => {
      const filteredVals = q ? vals.filter(v => matches(v, q)) : vals
      return { month, vals, filteredVals }
    }).filter(m => !q || m.filteredVals.length > 0)
    const yearVals = Array.from(months.values()).flat()
    return { year, monthEntries, yearVals }
  }).filter(y => !q || y.monthEntries.length > 0)
  const shownBlanks = q ? dateBlanks.filter(v => matches(v, q)) : dateBlanks
  const shownOtherText = q ? dateOtherText.filter(v => matches(v, q)) : dateOtherText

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
        onChange={(e) => onSearch(e.target.value)}
        placeholder={`Search ${columnName}...`}
        className="w-full px-2 py-1 border border-gray-300 rounded mb-2 focus:outline-none focus:border-blue-500"
      />

      <div className="flex items-center gap-3 mb-1">
        <button onClick={selectAll} className="text-blue-700 hover:underline font-semibold">
          {q ? 'Select All Results' : 'Select All'}
        </button>
        <button onClick={() => setChecked(new Set())} className="text-blue-700 hover:underline font-semibold">Clear All</button>
      </div>
      {q && !nothingMatches && (
        <div className="mb-1 text-gray-500">Apply shows only rows matching these results.</div>
      )}

      {!isDateCol && (
        <div className="border border-gray-200 rounded max-h-48 overflow-y-auto mb-2">
          {shownFlat.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={isOn(v)} onChange={() => toggle(v)} />
              <span className="truncate">{label(v)}</span>
            </label>
          ))}
          {shownFlat.length === 0 && <div className="px-2 py-2 text-gray-400">No matching values</div>}
        </div>
      )}

      {isDateCol && (
        <div className="border border-gray-200 rounded max-h-56 overflow-y-auto mb-2">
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
                            <input type="checkbox" checked={isOn(v)} onChange={() => toggle(v)} />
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
          {shownOtherText.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={isOn(v)} onChange={() => toggle(v)} />
              <span className="truncate">{v}</span>
            </label>
          ))}
          {shownBlanks.map(v => (
            <label key={v} className="flex items-center gap-2 px-2 py-1 hover:bg-gray-50 cursor-pointer">
              <input type="checkbox" checked={isOn(v)} onChange={() => toggle(v)} />
              <span className="truncate">(blank)</span>
            </label>
          ))}
          {yearEntries.length === 0 && shownBlanks.length === 0 && shownOtherText.length === 0 && <div className="px-2 py-2 text-gray-400">No matching values</div>}
        </div>
      )}

      <div className="flex items-center justify-end gap-2">
        <button onClick={onClose} className="px-3 py-1 rounded bg-gray-200 hover:bg-gray-300 font-semibold">Cancel</button>
        <button onClick={apply} disabled={nothingMatches}
          className="px-3 py-1 rounded text-white font-semibold disabled:opacity-40" style={{ backgroundColor: NAVY }}>Apply</button>
      </div>
    </div>
  )
}
