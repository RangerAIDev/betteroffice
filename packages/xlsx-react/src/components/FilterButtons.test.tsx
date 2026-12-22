import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, it, mock } from 'bun:test';
import type { FilterRegion, GridMeta, WorkbookFilterCriterion } from '@betteroffice/xlsx';
import type { FilterColumnData } from './FilterButtons';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
// testing-library must load after happy-dom installs its globals.
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
const { FilterButtons, filterButtonPlacements } = await import('./FilterButtons');

const GRID: GridMeta = { startRow: 0, startCol: 0, rowOffsets: [0, 20, 40], colOffsets: [0, 64, 164, 170, 270],
  colIndices: [0, 1, 2, 5] };
const FILTER: FilterRegion = { top: 0, left: 0, bottom: 9, right: 3 };

const LABELS = { menu: 'Sort and filter', ascending: 'Sort A to Z', descending: 'Sort Z to A', byColor: 'Sort by color',
  filterByColor: 'Filter by color', filterByCondition: 'Filter by condition', clear: 'Clear filter', noFill: 'No fill', selectAll: 'Select all', search: 'Search',
  blanks: '(Blanks)', value: 'Value', ok: 'OK', cancel: 'Cancel',
  operators: { equals: 'Equals', notEquals: 'Does not equal', contains: 'Contains', notContains: 'Does not contain',
    beginsWith: 'Begins with', endsWith: 'Ends with', greaterThan: 'Greater than', lessThan: 'Less than' } };
const DATA: FilterColumnData = {
  values: [{ text: 'Live', shown: true }, { text: 'Next up', shown: true }, { text: '', shown: true }],
  colors: ['#fff3cd', '#d7f2e3'], noFill: true,
};

function mount(data: FilterColumnData | null = DATA, criteria: WorkbookFilterCriterion[] = []) {
  const onSort = mock((_filter: FilterRegion, _column: number, _key: 'asc' | 'desc' | { color: string }) => {});
  const onFilter = mock((_filter: FilterRegion, _column: number, _criterion: WorkbookFilterCriterion | null) => {});
  const load = mock(async (_filter: FilterRegion, _column: number) => data!);
  const view = render(
    <FilterButtons grid={GRID} filter={FILTER} zoom={1} onSort={onSort} criteria={criteria}
      {...(data ? { onFilter, load } : {})}
      buttonLabel={(column) => `Sort options for column ${column}`} labels={LABELS} />
  );
  const button = (col: number) => view.container.querySelector<HTMLElement>(`button[data-col="${col}"]`)!;
  const open = async (col: number) => {
    fireEvent.click(button(col), { detail: 1 });
    await act(async () => {});
    return view.getByTestId('xlsx-filter-menu');
  };
  return { view, onSort, onFilter, load, button, open };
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
  it('names each button by its column and marks the filtered ones', () => {
    const { button } = mount(DATA, [{ column: 1, kind: 'color', color: '#fff3cd' }]);
    expect(button(1).getAttribute('aria-label')).toBe('Sort options for column B');
    expect(button(1).getAttribute('aria-expanded')).toBe('false');
    expect(button(1).dataset.active).toBe('true');
    expect(button(0).dataset.active).toBeUndefined();
  });

  it('sorts the chosen column by value or by a colour it shows, then closes', async () => {
    const { view, onSort, load, button, open } = mount();
    await open(1);
    expect(button(1).getAttribute('aria-expanded')).toBe('true');
    expect(load.mock.calls).toEqual([[FILTER, 1]]);
    fireEvent.click(view.getByText('Sort Z to A'));
    expect(view.queryByTestId('xlsx-filter-menu')).toBeNull();
    await open(1);
    fireEvent.click(view.getByText('Sort by color'));
    fireEvent.click(view.getAllByTestId('xlsx-filter-sort-color')[1]);
    expect(onSort.mock.calls).toEqual([[FILTER, 1, 'desc'], [FILTER, 1, { color: '#d7f2e3' }]]);
  });

  it('only sorts when it is given no way to filter', async () => {
    const { view, open } = mount(null);
    await open(0);
    expect(view.getByText('Sort A to Z')).not.toBeNull();
    expect(view.queryByText('Filter by condition')).toBeNull();
    expect(view.queryByTestId('xlsx-filter-ok')).toBeNull();
  });

  it('keeps the checked values, and shows everything again when all are checked', async () => {
    const { view, onFilter, open } = mount();
    const panel = await open(0);
    const boxes = () => [...panel.querySelectorAll<HTMLInputElement>('[data-testid="xlsx-filter-values"] input')];
    expect(panel.textContent).toContain('(Blanks)');
    expect(boxes().map((box) => box.checked)).toEqual([true, true, true]);
    fireEvent.click(boxes()[1]);
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    expect(onFilter.mock.calls).toEqual([[FILTER, 0, { column: 0, kind: 'values', values: ['Live', ''] }]]);

    const again = await open(0);
    fireEvent.click(again.querySelector<HTMLInputElement>('[data-testid="xlsx-filter-all"]')!);
    fireEvent.click(again.querySelector<HTMLInputElement>('[data-testid="xlsx-filter-all"]')!);
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    expect(onFilter.mock.calls[1]).toEqual([FILTER, 0, null]);
  });

  it('narrows the list by search and applies nothing on Cancel or an untouched OK', async () => {
    const { view, onFilter, open } = mount();
    const panel = await open(0);
    fireEvent.change(view.getByTestId('xlsx-filter-search'), { target: { value: 'next' } });
    expect(panel.querySelectorAll('[data-testid="xlsx-filter-values"] input').length).toBe(1);
    fireEvent.click(view.getByTestId('xlsx-filter-cancel'));
    expect(view.queryByTestId('xlsx-filter-menu')).toBeNull();
    await open(0);
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    expect(onFilter).not.toHaveBeenCalled();
  });

  it('filters by a colour and by a condition', async () => {
    const { view, onFilter, open } = mount();
    await open(1);
    fireEvent.click(view.getByText('Filter by color'));
    fireEvent.click(view.getAllByTestId('xlsx-filter-color')[0]);
    await open(1);
    fireEvent.click(view.getByText('Filter by condition'));
    fireEvent.change(view.getByTestId('xlsx-filter-operator'), { target: { value: 'contains' } });
    fireEvent.change(view.getByTestId('xlsx-filter-value'), { target: { value: ' live ' } });
    fireEvent.keyDown(view.getByTestId('xlsx-filter-value'), { key: 'Enter' });
    expect(onFilter.mock.calls).toEqual([
      [FILTER, 1, { column: 1, kind: 'color', color: '#fff3cd' }],
      [FILTER, 1, { column: 1, kind: 'condition', operator: 'contains', value: 'live' }],
    ]);
  });

  it('applies a checklist change over an existing condition and keeps values another column hides', async () => {
    const data = { ...DATA, unlisted: ['Parked'] };
    const { view, onFilter, open } = mount(data, [{ column: 0, kind: 'condition', operator: 'contains', value: 'e' }]);
    const panel = await open(0);
    fireEvent.click(panel.querySelectorAll<HTMLInputElement>('[data-testid="xlsx-filter-values"] input')[1]);
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    await open(0);
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    await open(0);
    fireEvent.change(view.getByTestId('xlsx-filter-value'), { target: { value: 'up' } });
    fireEvent.click(view.getByTestId('xlsx-filter-ok'));
    expect(onFilter.mock.calls).toEqual([
      [FILTER, 0, { column: 0, kind: 'values', values: ['Live', '', 'Parked'] }],
      [FILTER, 0, { column: 0, kind: 'condition', operator: 'contains', value: 'up' }],
    ]);
  });

  it('clears a column\'s filter from the panel or by picking its colour again', async () => {
    const { view, onFilter, open } = mount(DATA, [{ column: 1, kind: 'color', color: '#FFF3CD' }]);
    await open(0);
    expect((view.getByTestId('xlsx-filter-clear') as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(view.getByTestId('xlsx-filter-cancel'));
    await open(1);
    fireEvent.click(view.getByTestId('xlsx-filter-clear'));
    await open(1);
    fireEvent.click(view.getByText('Filter by color'));
    const active = view.getAllByTestId('xlsx-filter-color')[0];
    expect(active.getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(active);
    await open(1);
    fireEvent.click(view.getByText('Filter by color'));
    fireEvent.click(view.getByText('No fill'));
    expect(onFilter.mock.calls).toEqual([[FILTER, 1, null], [FILTER, 1, null], [FILTER, 1, { column: 1, kind: 'color', color: 'none' }]]);
  });

  it('closes on Escape and keeps presses on its buttons and panel away from the grid', async () => {
    const onGrid = mock(() => {});
    const view = render(<div style={{ pointerEvents: 'none' }} onMouseDown={onGrid} onClick={onGrid}
      onDoubleClick={onGrid} onKeyDown={onGrid}>
      <FilterButtons grid={GRID} filter={FILTER} zoom={1} onSort={() => {}} buttonLabel={(column) => column} labels={LABELS} />
    </div>);
    const target = view.container.querySelector('button')!;
    fireEvent.mouseDown(target);
    fireEvent.click(target, { detail: 1 });
    fireEvent.doubleClick(target);
    const item = view.getByText('Sort A to Z');
    fireEvent.mouseDown(item);
    fireEvent.keyDown(item, { key: 'ArrowDown' });
    fireEvent.keyDown(item, { key: 'Escape' });
    expect(view.queryByTestId('xlsx-filter-menu')).toBeNull();
    expect(onGrid).not.toHaveBeenCalled();
  });
});
