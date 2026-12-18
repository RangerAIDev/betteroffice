import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, it, mock } from 'bun:test';
import type { GridMeta } from '@betteroffice/xlsx';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
// testing-library must load after happy-dom installs its globals.
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
const { ColumnHeaders, MIN_COLUMN_WIDTH, columnName, columnTracks } = await import('./ColumnHeaders');

const GRID: GridMeta = { startRow: 0, startCol: 0, rowOffsets: [0, 20], colOffsets: [0, 64, 64, 164, 400],
  colIndices: [0, 1, 2, 27] };

function mount(props: { zoom?: number; resizable?: boolean } = {}) {
  const onResize = mock((_col: number, _pixels: number) => {});
  const view = render(
    <ColumnHeaders grid={GRID} width={300} height={200} zoom={props.zoom ?? 1} selected={{ left: 2, right: 2 }}
      activeCol={2} resizable={props.resizable ?? true} onResize={onResize}
      resizeLabel={(column) => `Resize column ${column}`} />
  );
  const handle = (col: number) => view.container.querySelector<HTMLElement>(`[role="separator"][data-col="${col}"]`)!;
  return { view, onResize, handle };
}

afterEach(async () => {
  await act(async () => { cleanup(); });
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

describe('column tracks', () => {
  it('names columns as A1 letters', () => {
    expect([0, 25, 26, 701, 702, 16_383].map(columnName)).toEqual(['A', 'Z', 'AA', 'ZZ', 'AAA', 'XFD']);
  });

  it('skips zero-width columns and columns past the frame', () => {
    expect(columnTracks(GRID, 300)).toEqual([{ col: 0, x: 0, w: 64 }, { col: 2, x: 64, w: 100 },
      { col: 27, x: 164, w: 236 }]);
    expect(columnTracks(GRID, 164).map((track) => track.col)).toEqual([0, 2]);
    expect(columnTracks(undefined, 300)).toEqual([]);
  });
});

describe('ColumnHeaders', () => {
  it('labels painted columns and marks the selected one', () => {
    const { view } = mount();
    const labels = [...view.container.querySelectorAll<HTMLElement>('[aria-hidden] > [data-col]')];
    expect(labels.map((label) => label.textContent)).toEqual(['A', 'C', 'AB']);
    expect(labels.map((label) => label.dataset.selected)).toEqual([undefined, 'true', undefined]);
  });

  it('commits one resize on release and previews it with a guide', () => {
    const { view, onResize, handle } = mount();
    fireEvent.pointerDown(handle(2), { button: 0, pointerId: 1, clientX: 164 });
    fireEvent.pointerMove(handle(2), { pointerId: 1, clientX: 200 });
    expect(view.getByTestId('xlsx-column-resize-guide').style.left).toBe('199px');
    expect(onResize).not.toHaveBeenCalled();
    fireEvent.pointerUp(handle(2), { pointerId: 1, clientX: 214 });
    expect(onResize.mock.calls).toEqual([[2, 150]]);
    expect(view.queryByTestId('xlsx-column-resize-guide')).toBeNull();
  });

  it('reports unzoomed pixels and never narrower than the minimum', () => {
    const { onResize, handle } = mount({ zoom: 2 });
    fireEvent.pointerDown(handle(2), { button: 0, pointerId: 1, clientX: 328 });
    fireEvent.pointerUp(handle(2), { pointerId: 1, clientX: 368 });
    fireEvent.pointerDown(handle(0), { button: 0, pointerId: 2, clientX: 128 });
    fireEvent.pointerUp(handle(0), { pointerId: 2, clientX: -500 });
    expect(onResize.mock.calls).toEqual([[2, 120], [0, MIN_COLUMN_WIDTH]]);
  });

  it('ignores a press that does not move, a secondary button and an escaped drag', () => {
    const { view, onResize, handle } = mount();
    fireEvent.pointerDown(handle(2), { button: 0, pointerId: 1, clientX: 164 });
    fireEvent.pointerUp(handle(2), { pointerId: 1, clientX: 164 });
    fireEvent.pointerDown(handle(2), { button: 2, pointerId: 2, clientX: 164 });
    fireEvent.pointerUp(handle(2), { pointerId: 2, clientX: 220 });
    fireEvent.pointerDown(handle(2), { button: 0, pointerId: 3, clientX: 164 });
    fireEvent.pointerMove(handle(2), { pointerId: 3, clientX: 220 });
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(view.queryByTestId('xlsx-column-resize-guide')).toBeNull();
    fireEvent.pointerUp(handle(2), { pointerId: 3, clientX: 220 });
    expect(onResize).not.toHaveBeenCalled();
  });

  it('resizes a focused handle with the arrow keys', () => {
    const { onResize, handle } = mount();
    expect(handle(2).tabIndex).toBe(0);
    expect(handle(0).tabIndex).toBe(-1);
    expect(handle(2).getAttribute('aria-label')).toBe('Resize column C');
    expect(handle(2).getAttribute('aria-valuenow')).toBe('100');
    fireEvent.keyDown(handle(2), { key: 'ArrowRight' });
    fireEvent.keyDown(handle(2), { key: 'ArrowLeft', shiftKey: true });
    fireEvent.keyDown(handle(2), { key: 'ArrowDown' });
    expect(onResize.mock.calls).toEqual([[2, 108], [2, 99]]);
    fireEvent.focus(handle(2));
    expect(handle(2).style.outline).toContain('2px');
  });

  it('shows no handles when not resizable', () => {
    const { view } = mount({ resizable: false });
    expect(view.container.querySelectorAll('[role="separator"]').length).toBe(0);
    expect(view.container.querySelectorAll('[aria-hidden] > [data-col]').length).toBe(3);
  });
});
