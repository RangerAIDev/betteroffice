import { memo, useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { CSSProperties, SyntheticEvent } from 'react';
import { cellRect, WORKBOOK_FILTER_OPERATORS } from '@betteroffice/xlsx';
import type { FilterRegion, GridMeta, WorkbookFilterCriterion, WorkbookFilterOperator } from '@betteroffice/xlsx';
import { columnLetter } from '../columnLetter';

/** Side length of a filter button in unzoomed pixels. */
export const FILTER_BUTTON_SIZE = 16;
const INSET = 2;

export type FilterSortOrder = 'asc' | 'desc';
/** A value order, or the fill colour whose rows go first. */
export type FilterSortKey = FilterSortOrder | { color: string };

export interface FilterButtonPlacement {
  col: number;
  left: number;
  top: number;
  size: number;
}

/** Where each painted header cell of `filter` gets its button, in overlay pixels. */
export function filterButtonPlacements(
  grid: GridMeta | undefined, filter: FilterRegion | undefined, zoom: number
): FilterButtonPlacement[] {
  const placements: FilterButtonPlacement[] = [];
  if (!grid || !filter) return placements;
  for (let col = filter.left; col <= filter.right; col++) {
    const rect = cellRect(grid, filter.top, col);
    if (!rect) continue;
    const size = Math.min(FILTER_BUTTON_SIZE, rect.h - INSET * 2, rect.w - INSET * 2) * zoom;
    if (size < 8) continue;
    placements.push({
      col, size,
      left: (rect.x + rect.w - INSET) * zoom - size,
      top: (rect.y + rect.h - INSET) * zoom - size,
    });
  }
  return placements;
}

/** A column's distinct display texts ('' is blank), whether each is showing, and the fill colours its rows show. */
export interface FilterColumnData {
  values: readonly { text: string; shown: boolean }[];
  colors: readonly string[];
  /** Values kept by this column that another column's filter hides. */
  unlisted?: readonly string[];
  /** Whether some row shows no fill. */
  noFill?: boolean;
}

export interface FilterLabels {
  menu: string;
  ascending: string;
  descending: string;
  byColor: string;
  filterByColor: string;
  filterByCondition: string;
  clear: string;
  noFill: string;
  selectAll: string;
  search: string;
  blanks: string;
  value: string;
  ok: string;
  cancel: string;
  operators: Record<WorkbookFilterOperator, string>;
}

export interface FilterButtonsProps {
  grid: GridMeta | undefined;
  filter: FilterRegion | undefined;
  zoom: number;
  /** Called with the filter the button belongs to, the chosen column and the sort key. */
  onSort(filter: FilterRegion, column: number, key: FilterSortKey): void;
  /** Called with what the column keeps, or null to show all of it; without it the panel only sorts. */
  onFilter?(filter: FilterRegion, column: number, criterion: WorkbookFilterCriterion | null): void;
  /** Reads a column's values and colours when its panel opens. */
  load?(filter: FilterRegion, column: number): Promise<FilterColumnData>;
  /** The filter's current criteria; their columns' buttons show as active. */
  criteria?: readonly WorkbookFilterCriterion[];
  /** Translated accessible name of a column's button. */
  buttonLabel(column: string): string;
  labels: FilterLabels;
}

const stop = (event: SyntheticEvent) => event.stopPropagation();
const PANEL_WIDTH = 248;
const MAX_LISTED = 500;
const ROW: CSSProperties = { display: 'flex', alignItems: 'center', gap: 8, width: '100%', minHeight: 26, padding: '2px 8px',
  boxSizing: 'border-box', border: 0, background: 'transparent', color: 'inherit', font: 'inherit', textAlign: 'left', cursor: 'pointer' };
const ACTION: CSSProperties = { minWidth: 64, height: 28, padding: '0 12px', border: '1px solid #b7b7b7', borderRadius: 3,
  background: '#ffffff', color: 'inherit', font: 'inherit', cursor: 'pointer' };
const FIELD: CSSProperties = { width: '100%', height: 26, padding: '0 6px', boxSizing: 'border-box', border: '1px solid #b7b7b7',
  borderRadius: 3, background: '#ffffff', color: 'inherit', font: 'inherit' };

type Section = 'sortColor' | 'filterColor' | 'condition';

function Swatches({ colors, testId, active, noFill, onPick }: {
  colors: readonly string[]; testId: string; active?: string; noFill: string; onPick(color: string): void;
}) {
  return <div style={{ padding: '0 8px 4px 20px' }}>
    {colors.map((color) => (
      <button key={color} type="button" data-testid={testId} data-color={color} aria-pressed={active === undefined ? undefined : active === color}
        style={ROW} onClick={() => onPick(color)}>
        <span aria-hidden style={{ flex: 'none', width: 14, height: 14, borderRadius: 2, border: '1px solid #b7b7b7',
          background: color === 'none' ? 'linear-gradient(to top right, #ffffff 46%, #d93025 46%, #d93025 54%, #ffffff 54%)' : color }} />
        <span style={{ flex: 1 }}>{color === 'none' ? noFill : color.toUpperCase()}</span>
        {active === color && <span aria-hidden>{'\u2713'}</span>}
      </button>
    ))}
  </div>;
}

interface FilterPanelProps {
  point: { x: number; y: number };
  keyboard: boolean;
  data: FilterColumnData | null;
  criterion: WorkbookFilterCriterion | undefined;
  canFilter: boolean;
  labels: FilterLabels;
  onSort(key: FilterSortKey): void;
  onFilter(criterion: { kind: 'values'; values: string[] } | { kind: 'color'; color: string } |
    { kind: 'condition'; operator: WorkbookFilterOperator; value: string } | null): void;
  onClose(): void;
}

function FilterPanel({ point, keyboard, data, criterion, canFilter, labels, onSort, onFilter, onClose }: FilterPanelProps) {
  const panel = useRef<HTMLDivElement>(null);
  const [section, setSection] = useState<Section | null>(criterion?.kind === 'condition' ? 'condition' : null);
  const [search, setSearch] = useState('');
  const [checked, setChecked] = useState<ReadonlySet<string> | null>(null);
  const [edited, setEdited] = useState<'values' | 'condition' | null>(null);
  const [operator, setOperator] = useState<WorkbookFilterOperator>(criterion?.kind === 'condition' ? criterion.operator : 'equals');
  const [value, setValue] = useState(criterion?.kind === 'condition' ? criterion.value : '');
  const selected = checked ?? new Set(data?.values.filter((entry) => entry.shown).map((entry) => entry.text));
  const listed = useMemo(() => {
    const wanted = search.trim().toLowerCase();
    return (data?.values ?? []).filter((entry) => !wanted || entry.text.toLowerCase().includes(wanted));
  }, [data, search]);
  const allListed = listed.length > 0 && listed.every((entry) => selected.has(entry.text));
  const someListed = listed.some((entry) => selected.has(entry.text));

  useEffect(() => {
    const first = panel.current?.querySelector<HTMLElement>('button');
    (keyboard ? first : panel.current)?.focus();
  }, [keyboard]);

  const setAll = (on: boolean) => {
    const next = new Set(selected);
    for (const entry of listed) { if (on) next.add(entry.text); else next.delete(entry.text); }
    setChecked(next); setEdited('values');
  };
  const toggle = (text: string) => {
    const next = new Set(selected);
    if (!next.delete(text)) next.add(text);
    setChecked(next); setEdited('values');
  };
  const apply = () => {
    if (edited === 'condition' && value.trim()) onFilter({ kind: 'condition', operator, value: value.trim() });
    else if (edited === 'values' && data) {
      onFilter(data.values.every((entry) => selected.has(entry.text)) ? null : { kind: 'values',
        values: [...data.values.filter((entry) => selected.has(entry.text)).map((entry) => entry.text), ...data.unlisted ?? []] });
    }
    onClose();
  };
  const heading = (id: Section, label: string) => (
    <button type="button" data-testid={`xlsx-filter-${id}`} aria-expanded={section === id} style={ROW}
      onClick={() => setSection(section === id ? null : id)}>
      <span style={{ flex: 1 }}>{label}</span>
      <span aria-hidden>{section === id ? '\u25BE' : '\u25B8'}</span>
    </button>
  );
  const colors = data?.colors.length && data.noFill ? [...data.colors, 'none'] : data?.colors ?? [];
  const activeColor = criterion?.kind === 'color' ? criterion.color.toLowerCase() : '';
  const filtered = Boolean(criterion) || (data?.values.some((entry) => !entry.shown) ?? false);
  const left = Math.max(4, Math.min(point.x, window.innerWidth - PANEL_WIDTH - 4));
  const top = Math.max(4, Math.min(point.y, window.innerHeight - 380));

  return <div ref={panel} role="dialog" aria-label={labels.menu} data-testid="xlsx-filter-menu" tabIndex={-1}
    onKeyDown={(event) => {
      event.stopPropagation();
      if (event.key === 'Escape') onClose();
      else if (event.key === 'Enter' && event.target instanceof HTMLInputElement && event.target.type !== 'checkbox') apply();
    }}
    style={{ position: 'fixed', left, top, width: PANEL_WIDTH, maxHeight: `calc(100vh - ${top + 4}px)`, overflowY: 'auto',
      zIndex: 1000, padding: '4px 0 8px', boxSizing: 'border-box', background: '#ffffff', color: '#202124',
      border: '1px solid #c4c7c5', borderRadius: 4, boxShadow: '0 2px 10px rgba(0, 0, 0, 0.2)', outline: 'none',
      font: '13px system-ui, sans-serif', pointerEvents: 'auto' }}>
    <button type="button" data-testid="xlsx-filter-sort-asc" style={ROW} onClick={() => { onSort('asc'); onClose(); }}>{labels.ascending}</button>
    <button type="button" data-testid="xlsx-filter-sort-desc" style={ROW} onClick={() => { onSort('desc'); onClose(); }}>{labels.descending}</button>
    {colors.length > 0 && <>
      {heading('sortColor', labels.byColor)}
      {section === 'sortColor' && <Swatches colors={colors} testId="xlsx-filter-sort-color" noFill={labels.noFill}
        onPick={(color) => { onSort({ color }); onClose(); }} />}
    </>}
    {canFilter && <>
      <div role="separator" style={{ height: 1, margin: '4px 0', background: '#e0e0e0' }} />
      <button type="button" data-testid="xlsx-filter-clear" disabled={!filtered}
        style={{ ...ROW, ...(filtered ? {} : { color: '#9aa0a6', cursor: 'default' }) }}
        onClick={() => { onFilter(null); onClose(); }}>{labels.clear}</button>
      {colors.length > 0 && <>
        {heading('filterColor', labels.filterByColor)}
        {section === 'filterColor' && <Swatches colors={colors} testId="xlsx-filter-color" active={activeColor} noFill={labels.noFill}
          onPick={(color) => { onFilter(color === activeColor ? null : { kind: 'color', color }); onClose(); }} />}
      </>}
      {heading('condition', labels.filterByCondition)}
      {section === 'condition' && <div style={{ display: 'grid', gap: 6, padding: '2px 8px 6px 20px' }}>
        <select aria-label={labels.filterByCondition} data-testid="xlsx-filter-operator" value={operator} style={FIELD}
          onChange={(event) => { setOperator(event.target.value as WorkbookFilterOperator); setEdited('condition'); }}>
          {WORKBOOK_FILTER_OPERATORS.map((id) => <option key={id} value={id}>{labels.operators[id]}</option>)}
        </select>
        <input type="text" aria-label={labels.value} placeholder={labels.value} data-testid="xlsx-filter-value" value={value}
          style={FIELD} onChange={(event) => { setValue(event.target.value); setEdited('condition'); }} />
      </div>}
      <div role="separator" style={{ height: 1, margin: '4px 0', background: '#e0e0e0' }} />
      <label style={{ ...ROW, cursor: 'default' }}>
        <input type="checkbox" data-testid="xlsx-filter-all" checked={allListed} disabled={!listed.length}
          ref={(element) => { if (element) element.indeterminate = someListed && !allListed; }}
          onChange={(event) => setAll(event.target.checked)} />
        {labels.selectAll}
      </label>
      <div style={{ padding: '2px 8px 6px' }}>
        <input type="search" aria-label={labels.search} placeholder={labels.search} data-testid="xlsx-filter-search" value={search}
          style={FIELD} onChange={(event) => setSearch(event.target.value)} />
      </div>
      <div role="group" aria-label={labels.menu} data-testid="xlsx-filter-values"
        style={{ margin: '0 8px', height: 132, overflowY: 'auto', border: '1px solid #c4c7c5' }}>
        {listed.slice(0, MAX_LISTED).map((entry) => (
          <label key={entry.text} style={{ ...ROW, cursor: 'default' }}>
            <input type="checkbox" checked={selected.has(entry.text)} onChange={() => toggle(entry.text)} />
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{entry.text || labels.blanks}</span>
          </label>
        ))}
      </div>
      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '8px 8px 0' }}>
        <button type="button" data-testid="xlsx-filter-cancel" style={ACTION} onClick={onClose}>{labels.cancel}</button>
        <button type="button" data-testid="xlsx-filter-ok" style={ACTION} onClick={apply}>{labels.ok}</button>
      </div>
    </>}
  </div>;
}

/** Dropdown buttons on an auto filter's header cells; each opens a sort and filter panel. */
export const FilterButtons = memo(function FilterButtons({
  grid, filter, zoom, onSort, onFilter, load, criteria, buttonLabel, labels,
}: FilterButtonsProps) {
  const [open, setOpen] = useState<{ col: number; x: number; y: number; keyboard: boolean } | null>(null);
  const openRef = useRef(open);
  openRef.current = open;
  const pressedOpen = useRef<number | null>(null);
  const opener = useRef<HTMLElement | null>(null);
  const [loaded, setLoaded] = useState<{ col: number; bounds: string | undefined; data: FilterColumnData } | null>(null);
  const openCol = open?.col;
  const filterRef = useRef(filter);
  filterRef.current = filter;
  const bounds = filter && `${filter.top}:${filter.left}:${filter.bottom}:${filter.right}`;
  useEffect(() => {
    const region = filterRef.current;
    if (openCol === undefined || !region || !load) return;
    let current = true;
    load(region, openCol).then((data) => { if (current) setLoaded({ col: openCol, bounds, data }); }, () => {});
    return () => { current = false; };
  }, [openCol, bounds, load]);
  useEffect(() => {
    if (openCol === undefined) return;
    const outside = (event: PointerEvent) => {
      const target = event.target as Element | null;
      if (!target?.closest?.('[data-testid="xlsx-filter-menu"], [data-testid="xlsx-filter-button"]')) setOpen(null);
    };
    document.addEventListener('pointerdown', outside, true);
    return () => document.removeEventListener('pointerdown', outside, true);
  }, [openCol]);
  if (!filter) return null;
  const close = () => { setOpen(null); opener.current?.focus(); };
  const data = open && loaded?.col === open.col && loaded.bounds === bounds ? loaded.data : null;
  return <>
    {filterButtonPlacements(grid, filter, zoom).map(({ col, left, top, size }) => {
      const active = criteria?.some((criterion) => criterion.column === col) ?? false;
      return <button key={col} type="button" data-testid="xlsx-filter-button" data-col={col} data-active={active || undefined}
        aria-label={buttonLabel(columnLetter(col))} aria-haspopup="dialog" aria-expanded={open?.col === col}
        onPointerDown={(event) => { pressedOpen.current = openRef.current?.col ?? null; event.stopPropagation(); }}
        onMouseDown={(event) => { event.preventDefault(); event.stopPropagation(); }}
        onDoubleClick={stop} onContextMenu={stop} onKeyDown={stop}
        onClick={(event) => {
          event.stopPropagation();
          const wasOpen = pressedOpen.current === col;
          pressedOpen.current = null;
          if (wasOpen) { setOpen(null); return; }
          opener.current = event.currentTarget;
          const box = event.currentTarget.getBoundingClientRect();
          setOpen({ col, x: box.left, y: box.bottom + 2, keyboard: event.detail === 0 });
        }}
        style={{ position: 'absolute', left, top, width: size, height: size, padding: 0, boxSizing: 'border-box',
          display: 'flex', alignItems: 'center', justifyContent: 'center', pointerEvents: 'auto', cursor: 'pointer',
          border: `1px solid ${active ? '#188038' : '#b7b7b7'}`, borderRadius: 2,
          background: open?.col === col || active ? '#e2efe7' : '#ffffff', color: active ? '#188038' : '#3c4043' }}>
        <svg width={size * 0.55} height={size * 0.55} viewBox="0 0 10 10" aria-hidden focusable="false">
          {active
            ? <path d="M1 1.5h8L6 5.2V9L4 8V5.2z" fill="currentColor" />
            : <path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" strokeWidth="1.5"
              strokeLinecap="round" strokeLinejoin="round" />}
        </svg>
      </button>;
    })}
    {open && createPortal(<div style={{ pointerEvents: 'auto' }} onMouseDown={stop} onMouseMove={stop} onClick={stop}
      onDoubleClick={stop} onContextMenu={stop} onKeyDown={stop} onPointerDown={stop} onWheel={stop}>
      <FilterPanel key={open.col} point={open} keyboard={open.keyboard} data={data} canFilter={Boolean(onFilter && load)}
        criterion={criteria?.find((criterion) => criterion.column === open.col)} labels={labels}
        onSort={(key) => onSort(filter, open.col, key)}
        onFilter={(criterion) => onFilter?.(filter, open.col, criterion && { ...criterion, column: open.col })}
        onClose={close} />
    </div>, document.body)}
  </>;
});
