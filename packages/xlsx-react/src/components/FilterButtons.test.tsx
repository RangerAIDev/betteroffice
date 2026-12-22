import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, it, mock } from 'bun:test';
import type { FilterRegion, GridMeta } from '@betteroffice/xlsx';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
// testing-library must load after happy-dom installs its globals.
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
const { FilterButtons, filterButtonPlacements } = await import('./FilterButtons');
const { loadMenuList } = await import('../../../../shared/react-toolbar/menuListLoader');

const GRID: GridMeta = { startRow: 0, startCol: 0, rowOffsets: [0, 20, 40], colOffsets: [0, 64, 164, 170, 270],
  colIndices: [0, 1, 2, 5] };
const FILTER: FilterRegion = { top: 0, left: 0, bottom: 9, right: 3 };

function mount(colors?: (filter: FilterRegion, column: number) => Promise<readonly string[]>) {
  const onSort = mock((_filter: FilterRegion, _column: number, _key: 'asc' | 'desc' | { color: string }) => {});
  const view = render(
    <FilterButtons grid={GRID} filter={FILTER} zoom={1} onSort={onSort} colors={colors}
      buttonLabel={(column) => `Sort options for column ${column}`}
      labels={{ menu: 'Sort menu', ascending: 'Sort A to Z', descending: 'Sort Z to A', byColor: 'Sort by color' }} />
  );
  return { view, onSort, button: (col: number) => view.container.querySelector<HTMLElement>(`button[data-col="${col}"]`)! };
}

afterEach(async () => {
  await act(async () => { cleanup(); });
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

describe('filter button placements', () => {
  it('sits in the bottom-right of each painted header cell wide enough to hold it', () => {
    expect(filterButtonPlacements(GRID, FILTER, 1)).toEqual([
      { col: 0, size: 16, left: 46, top: 2 },
      { col: 1, size: 16, left: 146, top: 2 },
    ]);
    expect(filterButtonPlacements(GRID, FILTER, 2)[0]).toEqual({ col: 0, size: 32, left: 92, top: 4 });
  });

  it('places nothing without a filter or when its header row is not painted', () => {
    expect(filterButtonPlacements(GRID, undefined, 1)).toEqual([]);
    expect(filterButtonPlacements(undefined, FILTER, 1)).toEqual([]);
    expect(filterButtonPlacements(GRID, { ...FILTER, top: 7 }, 1)).toEqual([]);
  });
});

describe('FilterButtons', () => {
  it('names each button by its column', () => {
    const { button } = mount();
    expect(button(1).getAttribute('aria-label')).toBe('Sort options for column B');
    expect(button(1).getAttribute('aria-expanded')).toBe('false');
  });

  it('sorts the chosen column from its menu', async () => {
    await loadMenuList();
    const { view, onSort, button } = mount();
    fireEvent.click(button(1), { detail: 1 });
    expect(button(1).getAttribute('aria-expanded')).toBe('true');
    const item = await waitFor(() => view.getByText('Sort Z to A'));
    fireEvent.click(item);
    expect(onSort.mock.calls).toEqual([[FILTER, 1, 'desc']]);
    expect(view.queryByText('Sort Z to A')).toBeNull();
  });

  it('offers the colours a column shows and sorts by the chosen one', async () => {
    await loadMenuList();
    const colors = mock(async (_filter: FilterRegion, _column: number) => ['#fff3cd', '#d7f2e3']);
    const { view, onSort, button } = mount(colors);
    fireEvent.click(button(1), { detail: 1 });
    const submenu = await waitFor(() => view.getByText('Sort by color'));
    expect(colors.mock.calls).toEqual([[FILTER, 1]]);
    fireEvent.keyDown(submenu, { key: 'ArrowRight' });
    fireEvent.click(await waitFor(() => view.getByText('#D7F2E3')));
    expect(onSort.mock.calls).toEqual([[FILTER, 1, { color: '#d7f2e3' }]]);
  });

  it('leaves the colour submenu out when the column shows no colour', async () => {
    await loadMenuList();
    const { view, button } = mount(async () => []);
    fireEvent.click(button(0), { detail: 1 });
    await waitFor(() => view.getByText('Sort A to Z'));
    await act(async () => {});
    expect(view.queryByText('Sort by color')).toBeNull();
  });

  it('keeps presses on its buttons and menu away from the grid, inside a layer that ignores the pointer', async () => {
    await loadMenuList();
    const onGrid = mock(() => {});
    const view = render(<div style={{ pointerEvents: 'none' }} onMouseDown={onGrid} onClick={onGrid}
      onDoubleClick={onGrid} onKeyDown={onGrid}>
      <FilterButtons grid={GRID} filter={FILTER} zoom={1} onSort={() => {}} buttonLabel={(column) => column}
        labels={{ menu: 'Sort menu', ascending: 'Up', descending: 'Down', byColor: 'Color' }} />
    </div>);
    const target = view.container.querySelector('button')!;
    fireEvent.mouseDown(target);
    fireEvent.click(target, { detail: 1 });
    fireEvent.doubleClick(target);
    const item = await waitFor(() => view.getByText('Up'));
    expect(item.closest<HTMLElement>('[style*="pointer-events: auto"]')).not.toBeNull();
    fireEvent.mouseDown(item);
    fireEvent.keyDown(item, { key: 'ArrowDown' });
    fireEvent.click(item);
    expect(onGrid).not.toHaveBeenCalled();
  });
});
