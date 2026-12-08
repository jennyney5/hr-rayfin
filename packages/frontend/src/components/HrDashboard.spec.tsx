import { fireEvent, render, screen, within } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { ThemeContext } from '@/hooks/theme.context';
import type { ReportState } from '@/queries/hr';
import { HrDashboard } from './HrDashboard';

const observed: { mode: string; calls: { sheet: string; state: ReportState }[] } =
  vi.hoisted(() => ({ mode: 'loading', calls: [] }));

vi.mock('@/hooks/use-query-factory-target', () => ({
  useQueryFactoryTarget: (_id: string, _factory: unknown, params: { sheet: string; state: ReportState }) => {
    observed.calls.push(params);
    if (observed.mode === 'error') return { status: 'error', error: new Error('Model access failed') };
    if (observed.mode === 'empty') return { status: 'success', data: { columns: [], rows: [] } };
    return { status: 'loading' };
  },
}));

function dashboard() {
  return render(<ThemeContext.Provider value={{ isDark: false, toggleTheme: vi.fn() }}>
    <HrDashboard />
  </ThemeContext.Provider>);
}

describe('HR source page and parameter boundaries', () => {
  afterEach(() => { observed.mode = 'loading'; observed.calls = []; });

  it('passes changed source parameters to every page and resets saved defaults explicitly', () => {
    dashboard();
    fireEvent.change(screen.getByRole('combobox', { name: 'Year' }), { target: { value: '2022' } });
    const navigation = () => within(screen.getByRole('navigation', { name: 'HR dashboard pages' }));
    fireEvent.click(navigation().getByRole('button', { name: 'Salary' }));
    fireEvent.change(screen.getByRole('combobox', { name: 'Salary metric' }), { target: { value: 'Department' } });
    expect(observed.calls.at(-1)?.state).toMatchObject({ year: 2022, salaryMetric: 'Department' });
    expect(observed.calls.some(call => call.sheet === 'EmplSalary')).toBe(true);
    fireEvent.click(navigation().getByRole('button', { name: 'New' }));
    expect(screen.queryByRole('combobox', { name: 'Salary metric' })).toBeNull();
    expect(observed.calls.some(call => call.sheet === 'EmplNewTab')).toBe(true);
    fireEvent.click(navigation().getByRole('button', { name: 'Terminated' }));
    expect(observed.calls.some(call => call.sheet === 'TermTimelineT')).toBe(true);
    fireEvent.click(screen.getByRole('button', { name: 'Reset to saved defaults' }));
    expect(observed.calls.at(-1)?.state).toMatchObject({ year: 2023, month: 12, salaryMetric: 'Business Travel' });
  });

  it('shows model failures rather than success-shaped summary values', () => {
    observed.mode = 'error';
    dashboard();
    expect(screen.getAllByRole('alert').length).toBeGreaterThan(0);
    expect(screen.queryByRole('button', { name: 'Open new employee analysis' })).toBeNull();
    expect(screen.queryByText('Loading live data...')).toBeNull();
  });

  it('keeps empty business regions explicit instead of synthesizing zero cards', () => {
    observed.mode = 'empty';
    dashboard();
    expect(screen.getAllByText('No data for this selection.').length).toBeGreaterThan(0);
    expect(screen.queryByRole('button', { name: 'Open new employee analysis' })).toBeNull();
  });
});
