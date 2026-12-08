import { useState } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import { Moon, RotateCcw, Sun, UserRound, UsersRound, BriefcaseBusiness, Target } from 'lucide-react';
import { InteractionManager } from '@microsoft/fabric-interaction-manager';
import type { InteractionComponent, InteractionConfiguration, InteractionField } from '@microsoft/fabric-interaction-manager';
import { InteractionManagerProvider, useInteractionManager, useManagedInteractionSource } from '@microsoft/fabric-interaction-manager/react';
import type { DataTable } from '@microsoft/fabric-visuals-core';
import { VegaVisual, useCssTheme } from '@microsoft/fabric-visuals';
import { useTheme } from '@/hooks/theme.context';
import { useQueryFactoryTarget } from '@/hooks/use-query-factory-target';
import type { QueryFactoryTargetState } from '@/hooks/use-query-factory-target';
import {
  catalog, comparisonFields, formatValue, modelId, monthNames, records, resolvedDimensions,
  salaryFields, satisfactionFields, savedDefault, visualCapabilities, visualConfig, worksheetQuery,
} from '@/queries/hr';
import type { Page, ReportState, Worksheet } from '@/queries/hr';

const pages: { id: Page; label: string; description: string; background: string; icon: string }[] = [
  { id: 'HR_Dashboard', label: 'Overview', description: 'HR Department Summary Employees Overview', background: 'Background.png', icon: 'Asset 14@4x.png' },
  { id: 'Salary', label: 'Salary', description: 'Salary and Income Overview', background: 'Background_Sal.png', icon: 'Asset 1@4x.png' },
  { id: 'NEW', label: 'New', description: 'New Employees Analysis', background: 'Background_New.png', icon: 'Asset 12@4x.png' },
  { id: 'TERMINATED', label: 'Terminated', description: 'Terminated Employees Attrition Analysis', background: 'Background_Term.png', icon: 'Asset 11@4x.png' },
];
const worksheetTitles: Partial<Record<Worksheet, string>> = {
  Age: 'AGE GROUP', Dep: 'DEPARTMENTS', DepN: 'DEPARTMENTS', Slab: 'SALARY SLAB', SlabN: 'SALARY SLAB',
  JobN: 'Job Role', JobT: 'Job Role', Worked_Companies: 'Worked Companies', Rate_Hike: 'Rate Hike',
  Term_Reas: 'Termination Reasons', 'Hike Salary Rate': 'Salary Hike',
};
const numericFields = new Set([
  'PercentSalaryHike', 'PerformanceRating', 'NumCompaniesWorked', 'JobLevel', 'StockOptionLevel',
  'JobSatisfaction', 'EnvironmentSatisfaction', 'RelationshipSatisfaction', 'JobInvolvement', 'Education',
]);
type LoadState = QueryFactoryTargetState<DataTable>;

function Region({ state, children }: { state: LoadState; children: (table: DataTable) => ReactNode }) {
  if (state.status === 'loading') return <p className="hr-status" role="status">Loading live data...</p>;
  if (state.status === 'error') return <p className="hr-status hr-error" role="alert">HR data could not load. Check model access, then reload.</p>;
  return <>
    {state.status === 'refreshing' && <p className="hr-refresh" role="status">Updating...</p>}
    {state.status === 'refresh-error' && <p className="hr-refresh hr-error" role="alert">Refresh failed. Displayed data is stale; reload to retry.</p>}
    {state.data.rows.length ? children(state.data) : <p className="hr-status">No data for this selection.</p>}
  </>;
}

function configuration(page: Page, state: ReportState): InteractionConfiguration {
  const actionSources: readonly string[] = catalog.actionSources[page];
  const fields: Record<string, InteractionField> = {};
  const components: Record<string, InteractionComponent> = {};
  for (const zone of catalog.layouts[page]) {
    const sheet = zone.sheet as Worksheet;
    const dimensions = resolvedDimensions(sheet, state);
    for (const field of dimensions.filter(name => name !== 'SelectedMonthTerm')) fields[field] = {
      table: 'Employee Months', column: field,
      dataType: numericFields.has(field) || ['StartMonth', 'SnapshotMonth', 'MonthlyIncome'].includes(field)
        ? 'number' : field.endsWith('Date') ? 'date' : 'string',
    };
    components[sheet] = {
      kind: 'custom', selectableFields: actionSources.includes(sheet) ? dimensions : [],
      sourceEffect: 'filter', canFilter: true, canHighlight: false,
    };
  }
  return { semanticModelId: modelId, fields, components };
}

function dateLabel(value: unknown): string {
  if (typeof value !== 'string') return '';
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
  return match ? `${Number(match[2])}/${Number(match[3])}/${match[1]}` : value;
}

function EmployeeList({ table, sheet }: { table: DataTable; sheet: Worksheet }) {
  const terminated = sheet === 'EmplTerTab';
  const newEmployees = sheet === 'EmplNewTab';
  const rows = records(table);
  if (sheet !== 'EmplSalary') rows.sort((a, b) =>
    String(a.EmpID).localeCompare(String(b.EmpID), 'en-US', { numeric: true }));
  return <div className="hr-employee-list" tabIndex={0} aria-label={terminated ? 'Terminated employee details' : 'Employee details'}>
    {rows.map(row => <article className="hr-employee" key={String(row.EmpID)}>
      <div><strong>{String(row.EmpID)}</strong><span>{String(row.JobRole)}</span><span>{String(row.Department)}</span></div>
      <div><i title={sheet === 'EmplSalary' ? 'Source End label is bound to Start Date.' : undefined}>
        {newEmployees ? 'Start' : 'End'}: {dateLabel(terminated ? row.EndDate : row.StartDate)}</i>
        <span>{String(row.Gender)}</span>
        <span title={String(terminated ? row.TerminationReason : newEmployees ? row.MaritalStatus : row.Department)}>
          {String(terminated ? row.TerminationReason : newEmployees ? row.MaritalStatus : row.Department)}
        </span>
        <span>Salary: <b>{formatValue(row.Value, 'currency')}</b></span>
      </div>
    </article>)}
  </div>;
}

function Sheet({ sheet, state, onNavigate }: { sheet: Worksheet; state: ReportState; onNavigate: (page: Page) => void }) {
  const load = useQueryFactoryTarget(sheet, worksheetQuery, { sheet, state });
  const source = useManagedInteractionSource(sheet);
  const theme = useCssTheme();
  const definition = catalog.worksheets[sheet];
  const [dimension] = resolvedDimensions(sheet, state);
  const title = worksheetTitles[sheet];
  const selectRow = (value: unknown) => {
    if (!source.selectableFields.length) return;
    if (typeof value !== 'string' && typeof value !== 'number' && typeof value !== 'boolean') {
      throw new Error('Unsupported HR source selection value.');
    }
    const selected = source.selections.some(selection => selection.predicates.some(predicate =>
      predicate.type === 'set' && predicate.fieldId === dimension &&
      predicate.values.some(item => item.kind === 'value' && item.value === value)));
    source.onInteraction(selected ? [{ action: 'clear' }] : [{
      action: 'select', selections: [{ predicates: [{ type: 'set', fieldId: dimension, values: [{ kind: 'value', value }] }] }],
    }]);
  };
  return <div className={`hr-sheet hr-kind-${definition.kind} hr-sheet-${definition.slug}`} data-worksheet={sheet}>
    {title && <h2>{title}</h2>}
    {source.error && <p role="alert" className="hr-error">This selection could not be applied.</p>}
    <Region state={load}>{table => {
      const rows = records(table);
      if (definition.kind === 'summary') {
        const row = rows[0];
        const terminated = sheet === 'Term';
        const content = <><strong>{formatValue(terminated ? row.Terminated : row.Value, definition.format)}</strong>
          {Object.hasOwn(row, 'Rate') && <b>{formatValue(row.Rate, 'percent')}</b>}</>;
        return sheet === 'New' || sheet === 'Term'
          ? <button className="hr-summary" aria-label={`Open ${terminated ? 'terminated' : 'new'} employee analysis`}
              onClick={() => onNavigate(terminated ? 'TERMINATED' : 'NEW')}>{content}</button>
          : <div className="hr-summary" title={sheet === 'TermS'
            ? 'Source TermS: selected-year new-hire salary among same-month terminations, with no month filter.'
            : 'New employees in the selected month.'}>{content}</div>;
      }
      if (definition.kind === 'money') return <div className="hr-money">
        {([['Hourly', 'Hourly Rate', 'currency1'], ['MonthlyRate', 'Monthly Rate', 'currency'], ['Income', 'Monthly Income', 'currency']] as const)
          .map(([key, label, fmt]) => <div key={key}><span>{label}</span><strong>{formatValue(rows[0][key], fmt)}</strong></div>)}
      </div>;
      if (definition.kind === 'gender') return <div className="hr-gender">{rows.map(row => <button key={String(row.Gender)}
        disabled={!source.selectableFields.length} onClick={() => selectRow(row.Gender)} aria-label={`Filter ${String(row.Gender)}`}>
        <UserRound aria-hidden="true" /><span><strong>{formatValue(row.Value, definition.format)}</strong><small>{String(row.Gender)}</small></span>
      </button>)}</div>;
      if (definition.kind === 'employees') return <EmployeeList table={table} sheet={sheet} />;
      if (definition.kind === 'departments') return <div className="hr-departments">{rows.map((row, i) => {
        const Icon = [UsersRound, BriefcaseBusiness, Target][i % 3];
        return <button key={String(row[dimension])} onClick={() => selectRow(row[dimension])}>
          <Icon aria-hidden="true" /><span><strong>{formatValue(row.Value)}</strong><small>{String(row[dimension])}</small></span>
        </button>;
      })}</div>;
      if (definition.kind === 'education') return <div className="hr-education">{rows.map(row =>
        <button key={String(row[dimension])} onClick={() => selectRow(row[dimension])}>
          <strong>{formatValue(row.Value)}</strong><span>{String(row[dimension])}</span>
        </button>)}</div>;
      if (definition.kind === 'table' || definition.kind === 'salary-table') return <div className="hr-table-scroll">
        <table className={definition.kind === 'salary-table' ? 'hr-metric-table' : ''}>
          <thead><tr><th scope="col">{definition.kind === 'salary-table' ? '' : title}</th>
            {definition.kind === 'salary-table' && <th scope="col">Hourly Rate</th>}<th scope="col">{definition.kind === 'salary-table' ? 'Salary' : 'Employees'}</th></tr></thead>
          <tbody>{[...rows].sort((a, b) => ['Term_Reas', 'Education'].includes(sheet) ? Number(b.Value) - Number(a.Value) : 0).map(row =>
            <tr key={String(row[dimension])}><th scope="row"><button onClick={() => selectRow(row[dimension])}
              disabled={!source.selectableFields.length} title={String(row[dimension])}>{String(row[dimension])}</button></th>
              {definition.kind === 'salary-table' && <td>{formatValue(row.Hourly, 'currency')}</td>}
              <td>{formatValue(row.Value, definition.format)}</td>
            </tr>)}</tbody>
        </table>
      </div>;
      const chartTheme = theme.isHighContrast ? theme : {
        ...theme, foreground: sheet === 'Age' ? '#ffffff' : '#333333',
        foregroundSecondary: sheet === 'Age' ? '#a1d1cb' : '#595959',
        background: 'transparent', backgroundSecondary: 'transparent', isDark: false,
      };
      return <div className="hr-chart">
        <VegaVisual chromeless spec={worksheetQuery({ sheet, state }).vegaLiteSpec} data={{ table }} theme={chartTheme}
          capabilities={visualCapabilities} configVegaLite={visualConfig}
          selections={source.selections} selectableFields={source.selectableFields} onInteraction={source.onInteraction}
          header={{ title: `${sheet}: ${state.year}, ${monthNames[state.month - 1]}` }} />
      </div>;
    }}</Region>
  </div>;
}

function DashboardPage({ page, state, setState, onNavigate }: {
  page: Page; state: ReportState; setState: (state: ReportState) => void; onNavigate: (page: Page) => void;
}) {
  const [manager] = useState(() => new InteractionManager(configuration(page, state)));
  return <InteractionManagerProvider manager={manager}>
    <PageBody page={page} state={state} setState={setState} onNavigate={onNavigate} />
  </InteractionManagerProvider>;
}

function PageBody({ page, state, setState, onNavigate }: {
  page: Page; state: ReportState; setState: (state: ReportState) => void; onNavigate: (page: Page) => void;
}) {
  const manager = useInteractionManager();
  const theme = useTheme();
  const info = pages.find(item => item.id === page)!;
  const overview = page === 'HR_Dashboard';
  const salary = page === 'Salary';
  const update = (next: ReportState) => { manager.clearAll(); setState(next); };
  const box = (x: number, y: number, w: number, h: number): CSSProperties =>
    ({ left: `${x}%`, top: `${y}%`, width: `${w}%`, height: `${h}%` });
  return <>
    <div className="hr-canvas" aria-label="HR Dashboard RWFD 2024">
      <img className="hr-background" src={`./hr/${info.background}`} alt="" aria-hidden="true" />
      <nav className="hr-nav" aria-label="HR dashboard pages">{pages.map(item => <button key={item.id}
        aria-current={page === item.id ? 'page' : undefined} onClick={() => onNavigate(item.id)}>{item.label}</button>)}</nav>
      <p className="hr-subtitle"><span aria-hidden="true">●</span> {info.description}</p>
      <div className="hr-greeting">Hello<br /><b>Welcome</b></div>
      <img className="hr-profile-icon" src={`./hr/${info.icon}`} alt="" />
      <div className="hr-period"><span>Select Period</span>
        <label><span className="sr-only">Year</span><select aria-label="Year" value={state.year}
          onChange={event => update({ ...state, year: Number(event.target.value) })}>
          {[2023, 2022, 2021, 2020].map(year => <option key={year} value={year}>{year}</option>)}
        </select></label>
        <label><span className="sr-only">Month</span><select aria-label="Month" value={state.month}
          onChange={event => update({ ...state, month: Number(event.target.value) })}>
          {monthNames.map((month, i) => <option key={month} value={i + 1}>{month}</option>)}
        </select></label>
      </div>
      <h2 className="hr-trend-heading">{overview ? 'EMPLOYEES TRENDS' : salary ? 'SALARY TRENDS' : page === 'NEW' ? 'NEW EMPLOYEES' : 'TERMINATED EMPLOYEES'}</h2>
      {(overview || salary) && <>
        <img className="hr-new-icon" src="./hr/Asset 12@4x.png" alt="" />
        <img className="hr-term-icon" src="./hr/Asset 11@4x.png" alt="" />
        <div className="hr-new-caption">NEW<br />EMPLOYEES</div><div className="hr-term-caption">TERMINATED<br />EMPLOYEES</div>
      </>}
      {overview && <>
        <div className="hr-trend-legend"><span>New</span><span>Terminated</span><span>Active</span></div>
        <h2 className="hr-financial-heading">Financial Overview</h2>
        <div className="hr-satisfaction-select">
          <select aria-label="Satisfaction metric" value={state.satisfaction} onChange={event =>
            update({ ...state, satisfaction: event.target.value as ReportState['satisfaction'] })}>
            {Object.keys(satisfactionFields).map(name => <option key={name}>{name}</option>)}
          </select><b>vs</b>
          <select aria-label="Comparison dimension" value={state.comparison} onChange={event =>
            update({ ...state, comparison: event.target.value as ReportState['comparison'] })}>
            {Object.keys(comparisonFields).map(name => <option key={name}>{name}</option>)}
          </select>
        </div>
      </>}
      {salary && <>
        <h2 className="hr-employees-heading">Top Paid Employees</h2>
        <h2 className="hr-performance-heading">Performance Rating</h2><h2 className="hr-overtime-heading">Over Time</h2>
        <select className="hr-salary-selector" aria-label="Salary metric" value={state.salaryMetric} onChange={event =>
          update({ ...state, salaryMetric: event.target.value as ReportState['salaryMetric'] })}>
          {Object.keys(salaryFields).map(name => <option key={name}>{name}</option>)}
        </select>
      </>}
      {page === 'TERMINATED' && <><h2 className="hr-marital-heading">Marital Status</h2><h2 className="hr-term-overtime-heading">Over Time</h2></>}
      {catalog.layouts[page].map(zone => <section key={zone.sheet}
        className={`hr-zone ${zone.sheet === 'TermAttr' ? 'hr-rate-overlay' : ''} ${['New', 'Term', 'NewS', 'TermS', 'Age', 'Money_Stats', 'GenderN', 'GenderT'].includes(zone.sheet) ? 'hr-sidebar-ink' : ''}`}
        style={box(zone.x, zone.y, zone.w, zone.h)} aria-label={`${zone.sheet} worksheet`}>
        <Sheet sheet={zone.sheet as Worksheet} state={state} onNavigate={onNavigate} />
      </section>)}
    </div>
    <footer className="hr-footer"><span>HR Dashboard RWFD 2024 · Original Tableau snapshot</span>
      <button onClick={() => { manager.clearAll(); setState(savedDefault); }}><RotateCcw aria-hidden="true" /> Reset to saved defaults</button>
      <button onClick={() => manager.clearAll()}>Clear selections</button>
      <button onClick={theme.toggleTheme} aria-label="Toggle application theme">{theme.isDark ? <Sun /> : <Moon />}</button>
    </footer>
  </>;
}

export function HrDashboard() {
  const [page, setPage] = useState<Page>('HR_Dashboard');
  const [state, setState] = useState<ReportState>(savedDefault);
  return <main className="hr-app"><h1 className="sr-only">HR Dashboard RWFD 2024</h1>
    <div className="hr-scroll"><div className="hr-shell">
      <DashboardPage key={`${page}/${state.satisfaction}/${state.comparison}/${state.salaryMetric}`}
        page={page} state={state} setState={setState} onNavigate={setPage} />
    </div></div>
  </main>;
}
