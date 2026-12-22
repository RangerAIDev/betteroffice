import { memo, useEffect, useRef, useState } from 'react';
import type { SyntheticEvent } from 'react';
import { cellRect } from '@betteroffice/xlsx';
import type { FilterRegion, GridMeta } from '@betteroffice/xlsx';
import { ContextMenu } from '../../../../shared/react-toolbar/ContextMenu';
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

export interface FilterButtonsProps {
  grid: GridMeta | undefined;
  filter: FilterRegion | undefined;
  zoom: number;
  /** Called with the filter the button belongs to, the chosen column and the sort key. */
  onSort(filter: FilterRegion, column: number, key: FilterSortKey): void;
  /** The distinct fill colours a column's rows show; they fill the colour submenu. */
  colors?(filter: FilterRegion, column: number): Promise<readonly string[]>;
  /** Translated accessible name of a column's button. */
  buttonLabel(column: string): string;
  labels: { menu: string; ascending: string; descending: string; byColor: string };
}

const stop = (event: SyntheticEvent) => event.stopPropagation();

/** Dropdown buttons on an auto filter's header cells; each opens a sort menu. */
export const FilterButtons = memo(function FilterButtons({ grid, filter, zoom, onSort, colors, buttonLabel, labels }: FilterButtonsProps) {
  const [open, setOpen] = useState<{ col: number; x: number; y: number; keyboard: boolean } | null>(null);
  const openRef = useRef(open);
  openRef.current = open;
  const pressedOpen = useRef<number | null>(null);
  const [shown, setShown] = useState<{ col: number; bounds: string | undefined; colors: readonly string[] } | null>(null);
  const openCol = open?.col;
  const filterRef = useRef(filter);
  filterRef.current = filter;
  const bounds = filter && `${filter.top}:${filter.left}:${filter.bottom}:${filter.right}`;
  useEffect(() => {
    const region = filterRef.current;
    if (openCol === undefined || !region || !colors) return;
    let current = true;
    colors(region, openCol).then((found) => { if (current) setShown({ col: openCol, bounds, colors: found }); }, () => {});
    return () => { current = false; };
  }, [openCol, bounds, colors]);
  if (!filter) return null;
  return <>
    {filterButtonPlacements(grid, filter, zoom).map(({ col, left, top, size }) => (
      <button key={col} type="button" data-testid="xlsx-filter-button" data-col={col}
        aria-label={buttonLabel(columnLetter(col))} aria-haspopup="menu" aria-expanded={open?.col === col}
        onPointerDown={(event) => { pressedOpen.current = openRef.current?.col ?? null; event.stopPropagation(); }}
        onMouseDown={(event) => { event.preventDefault(); event.stopPropagation(); }}
        onDoubleClick={stop} onContextMenu={stop} onKeyDown={stop}
        onClick={(event) => {
          event.stopPropagation();
          const wasOpen = pressedOpen.current === col;
          pressedOpen.current = null;
          if (wasOpen) { setOpen(null); return; }
          const box = event.currentTarget.getBoundingClientRect();
          setOpen({ col, x: box.left, y: box.bottom + 2, keyboard: event.detail === 0 });
        }}
        style={{ position: 'absolute', left, top, width: size, height: size, padding: 0, boxSizing: 'border-box',
          display: 'flex', alignItems: 'center', justifyContent: 'center', pointerEvents: 'auto', cursor: 'pointer',
          border: '1px solid #b7b7b7', borderRadius: 2, background: open?.col === col ? '#e2efe7' : '#ffffff',
          color: '#3c4043' }}>
        <svg width={size * 0.55} height={size * 0.55} viewBox="0 0 10 10" aria-hidden focusable="false">
          <path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" strokeWidth="1.5"
            strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      </button>
    ))}
    {open && <div style={{ pointerEvents: 'auto' }} onMouseDown={stop} onMouseMove={stop} onClick={stop}
      onDoubleClick={stop} onContextMenu={stop} onKeyDown={stop}>
      <ContextMenu label={labels.menu} testId="xlsx-filter-menu" point={open}
        modality={open.keyboard ? 'keyboard' : 'pointer'} onClose={() => setOpen(null)}
        entries={[
          { kind: 'item', id: 'sort-asc', label: labels.ascending, onSelect: () => onSort(filter, open.col, 'asc') },
          { kind: 'item', id: 'sort-desc', label: labels.descending, onSelect: () => onSort(filter, open.col, 'desc') },
          ...(shown?.col === open.col && shown.bounds === bounds && shown.colors.length ? [
            { kind: 'separator' as const, id: 'sort-color-separator' },
            { kind: 'submenu' as const, id: 'sort-color', label: labels.byColor, entries: shown.colors.map((color) => ({
              kind: 'item' as const, id: `sort-color-${color}`, label: color.toUpperCase(),
              icon: <span aria-hidden style={{ display: 'inline-block', width: 14, height: 14, borderRadius: 2,
                border: '1px solid #b7b7b7', background: color }} />,
              onSelect: () => onSort(filter, open.col, { color }),
            })) },
          ] : []),
        ]} />
    </div>}
  </>;
});
