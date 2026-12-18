import { memo, useCallback, useEffect, useRef, useState } from 'react';
import type { CSSProperties, KeyboardEvent, PointerEvent as ReactPointerEvent, ReactElement } from 'react';
import type { GridMeta } from '@betteroffice/xlsx';

/** Header strip height in unzoomed pixels. */
export const COLUMN_HEADER_HEIGHT = 20;
/** Narrowest width a drag or key press leaves a column, in unzoomed pixels. */
export const MIN_COLUMN_WIDTH = 5;
const HANDLE_WIDTH = 7;
const KEY_STEP = 8;
const BRAND = '#217346';

/** Zero-based column index as its A1 letters. */
export function columnName(col: number): string {
  let out = '';
  for (let n = col; n >= 0; n = Math.floor(n / 26) - 1) out = String.fromCharCode(65 + (n % 26)) + out;
  return out;
}

export interface ColumnTrack {
  col: number;
  /** Left edge and width in unzoomed frame pixels. */
  x: number;
  w: number;
}

/** The painted columns of a frame that have pixels inside `width`. */
export function columnTracks(grid: GridMeta | undefined, width: number): ColumnTrack[] {
  const tracks: ColumnTrack[] = [];
  if (!grid) return tracks;
  for (let local = 0; local < grid.colOffsets.length - 1; local++) {
    const x = grid.colOffsets[local];
    const w = grid.colOffsets[local + 1] - x;
    if (!(w > 0) || x >= width) continue;
    tracks.push({ col: grid.colIndices?.[local] ?? grid.startCol + local, x, w });
  }
  return tracks;
}

export interface ColumnHeadersProps {
  grid: GridMeta | undefined;
  /** Painted frame size in unzoomed pixels. */
  width: number;
  height: number;
  zoom: number;
  /** Selected column span, highlighted in the strip. */
  selected?: { left: number; right: number } | null;
  /** Column whose handle is the strip's tab stop. */
  activeCol?: number;
  /** False hides the resize handles. */
  resizable: boolean;
  /** Called once per gesture or key press with the new width in unzoomed pixels. */
  onResize(col: number, pixels: number): void;
  /** Translated accessible name of a column's handle. */
  resizeLabel(column: string): string;
  style?: CSSProperties;
}

interface ResizeDrag {
  pointerId: number;
  col: number;
  left: number;
  startX: number;
  startWidth: number;
  width: number;
}

/**
 * The A, B, C… strip above the grid, placed from the painted frame's column offsets so frozen,
 * hidden and resized columns line up with the canvas. Each column's right edge is a handle:
 * dragging it previews the new edge with a guide over the grid and commits one resize on release,
 * Escape abandons the drag, and arrow keys resize a focused handle.
 */
export const ColumnHeaders = memo(function ColumnHeaders({
  grid, width, height, zoom, selected, activeCol, resizable, onResize, resizeLabel, style,
}: ColumnHeadersProps) {
  const [drag, setDrag] = useState<ResizeDrag | null>(null);
  const dragRef = useRef<ResizeDrag | null>(null);
  dragRef.current = drag;
  const [focused, setFocused] = useState<number | null>(null);

  const cancel = useCallback(() => {
    dragRef.current = null;
    setDrag(null);
  }, []);
  const dragging = drag !== null;
  useEffect(() => {
    if (!dragging) return;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      event.stopPropagation();
      cancel();
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [dragging, cancel]);
  useEffect(() => { if (!resizable) cancel(); }, [resizable, cancel]);

  const tracks = columnTracks(grid, width);
  const stop = tracks.some((track) => track.col === activeCol) ? activeCol : tracks[0]?.col;
  const minimum = MIN_COLUMN_WIDTH * zoom;

  const dragged = (current: ResizeDrag, clientX: number): ResizeDrag =>
    ({ ...current, width: Math.max(minimum, current.startWidth + clientX - current.startX) });

  const onPointerDown = (track: ColumnTrack) => (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    try {
      event.currentTarget.setPointerCapture?.(event.pointerId);
    } catch {
      // pointer capture is best effort; bubbling pointer events still work.
    }
    const next = { pointerId: event.pointerId, col: track.col, left: track.x * zoom, startX: event.clientX,
      startWidth: track.w * zoom, width: track.w * zoom };
    dragRef.current = next;
    setDrag(next);
  };
  const onPointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const current = dragRef.current;
    if (!current || event.pointerId !== current.pointerId) return;
    event.preventDefault();
    const next = dragged(current, event.clientX);
    dragRef.current = next;
    setDrag(next);
  };
  const onPointerUp = (event: ReactPointerEvent<HTMLDivElement>) => {
    const current = dragRef.current;
    if (!current || event.pointerId !== current.pointerId) return;
    event.preventDefault();
    const final = dragged(current, event.clientX);
    cancel();
    try {
      event.currentTarget.releasePointerCapture?.(event.pointerId);
    } catch {
      // the pointer may already be gone.
    }
    const pixels = Math.round(final.width / zoom);
    if (pixels !== Math.round(final.startWidth / zoom)) onResize(final.col, pixels);
  };
  const onPointerCancel = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (dragRef.current && event.pointerId === dragRef.current.pointerId) cancel();
  };
  const onKeyDown = (track: ColumnTrack) => (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    event.preventDefault();
    event.stopPropagation();
    const step = (event.shiftKey ? 1 : KEY_STEP) * (event.key === 'ArrowLeft' ? -1 : 1);
    const pixels = Math.max(MIN_COLUMN_WIDTH, Math.round(track.w) + step);
    if (pixels !== Math.round(track.w)) onResize(track.col, pixels);
  };

  const stripHeight = COLUMN_HEADER_HEIGHT * zoom;
  const labels: ReactElement[] = [];
  const handles: ReactElement[] = [];
  for (const track of tracks) {
    const active = selected != null && track.col >= selected.left && track.col <= selected.right;
    const name = columnName(track.col);
    labels.push(
      <div key={track.col} data-col={track.col} data-selected={active || undefined}
        style={{ position: 'absolute', top: 0, left: track.x * zoom, width: track.w * zoom, height: stripHeight,
          boxSizing: 'border-box', borderRight: '1px solid #e0e0e0', overflow: 'hidden', textAlign: 'center',
          lineHeight: `${stripHeight}px`, fontSize: 11 * zoom, userSelect: 'none',
          color: active ? BRAND : '#5f6368', fontWeight: active ? 600 : 400,
          background: active ? '#e2efe8' : 'transparent' }}>
        {name}
      </div>
    );
    if (!resizable) continue;
    const edge = (track.x + track.w) * zoom;
    const live = drag?.col === track.col;
    handles.push(
      <div key={track.col} role="separator" aria-orientation="vertical" aria-label={resizeLabel(name)}
        aria-valuenow={Math.round(track.w)} aria-valuemin={MIN_COLUMN_WIDTH} tabIndex={track.col === stop ? 0 : -1}
        data-testid="xlsx-column-resize" data-col={track.col}
        onPointerDown={onPointerDown(track)} onPointerMove={onPointerMove} onPointerUp={onPointerUp}
        onPointerCancel={onPointerCancel} onKeyDown={onKeyDown(track)}
        onFocus={() => setFocused(track.col)} onBlur={() => setFocused((col) => col === track.col ? null : col)}
        style={{ position: 'absolute', top: 0, left: edge - (HANDLE_WIDTH + 1) / 2, width: HANDLE_WIDTH,
          height: stripHeight, boxSizing: 'border-box', cursor: 'col-resize', touchAction: 'none',
          outline: focused === track.col ? `2px solid ${BRAND}` : 'none', outlineOffset: -2,
          background: live ? BRAND : 'transparent' }} />
    );
  }

  return (
    <div data-testid="xlsx-column-headers"
      style={{ position: 'relative', flex: 'none', height: stripHeight, zIndex: 1, ...style }}>
      <div aria-hidden style={{ position: 'absolute', inset: 0, overflow: 'hidden', boxSizing: 'border-box',
        borderBottom: '1px solid #e0e0e0', background: '#f8f9fa' }}>
        {labels}
      </div>
      <div style={{ position: 'absolute', top: 0, left: 0, width: width * zoom, height: stripHeight, overflow: 'hidden' }}>
        {handles}
      </div>
      {drag && (
        <div data-testid="xlsx-column-resize-guide" aria-hidden
          style={{ position: 'absolute', top: 0, left: drag.left + drag.width - 1, width: 1,
            height: stripHeight + height * zoom, background: BRAND, pointerEvents: 'none' }} />
      )}
    </div>
  );
});
