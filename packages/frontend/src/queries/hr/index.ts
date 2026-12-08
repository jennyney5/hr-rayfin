import type { ManagedQueryFactoryParams } from '@microsoft/fabric-interaction-manager';
import type { DataTable } from '@microsoft/fabric-visuals-core';
import type { VegaVisualCapabilities, VisualizationSpec } from '@microsoft/fabric-visuals';
import type { ColumnMetadataMap } from '@/lib/to-data-table';
import { insertInteractionFilters } from '@/lib/query-factory';
import catalog from './catalog.json';
import { queryText } from './query-text';

export { catalog };
export type Worksheet = keyof typeof catalog.worksheets;
export type Page = keyof typeof catalog.layouts;
export const satisfactionFields = {
  'Job Satisfaction': 'JobSatisfaction',
  'Environment Satisfaction': 'EnvironmentSatisfaction',
  'Relationship Satisfaction': 'RelationshipSatisfaction',
  'Job Involvement': 'JobInvolvement', Education: 'Education',
} as const;
export const comparisonFields = {
  'Age Group': 'AgeGroup', 'Job Level': 'JobLevel', 'Business Travel': 'BusinessTravel',
  Department: 'Department', 'Stock Option Level': 'StockOptionLevel', 'Marital Status': 'MaritalStatus',
} as const;
export const salaryFields = {
  'Age Group': 'AgeGroup', Education: 'EducationField', 'Business Travel': 'BusinessTravel',
  Department: 'Department', 'Job Role': 'JobRole', 'Salary Slab': 'SalarySlab',
} as const;
export interface ReportState {
  year: number; month: number;
  satisfaction: keyof typeof satisfactionFields;
  comparison: keyof typeof comparisonFields;
  salaryMetric: keyof typeof salaryFields;
}
export const savedDefault: ReportState = {
  year: 2023, month: 12, satisfaction: 'Job Satisfaction',
  comparison: 'Age Group', salaryMetric: 'Business Travel',
};
export const modelId = '31f83ebe-f289-41bf-b5ca-e232cf674bb4';
export const monthNames = ['January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'];
export const sourceColors = {
  teal: '#427b77', darkTeal: '#346762', paleTeal: '#65b9b3',
  gold: '#f5d179', cream: '#faf8ec', ink: '#333333', gray: '#595959',
};
export const visualCapabilities: VegaVisualCapabilities = {
  disableTextTruncation: true,
  disableArcDataLabels: true,
  disableStackedDataLabels: true,
  disableCategoricalScroll: true,
};
export const visualConfig = {
  view: { stroke: null }, font: 'Segoe UI',
  axis: { title: null, domain: false, grid: false, tickSize: 0,
    labelColor: sourceColors.ink, labelFontSize: 11 },
};
const hiddenAxis = { labels: false, ticks: false, domain: false, grid: false, title: null };
const ageOrder = ['18-25', '26-35', '36-45', '46-55', '55+'];
const slabOrder = ['Upto 5k', '5k-10k', '10k-15k', '15k+'];
const monthLabels = "['', 'Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][datum.value]";

export function resolvedDimensions(sheet: Worksheet, state: ReportState): string[] {
  return catalog.worksheets[sheet].dimensions.map(name => name
    .replace('__SAT_FIELD__', satisfactionFields[state.satisfaction])
    .replace('__COMPARISON_FIELD__', comparisonFields[state.comparison])
    .replace('__SALARY_FIELD__', salaryFields[state.salaryMetric]));
}

export function worksheetQuery({ sheet, state, interactionFilters = [] }: {
  sheet: Worksheet; state: ReportState;
} & ManagedQueryFactoryParams) {
  if (!Number.isInteger(state.year) || state.year < 2020 || state.year > 2023 ||
      !Number.isInteger(state.month) || state.month < 1 || state.month > 12 ||
      !Object.hasOwn(satisfactionFields, state.satisfaction) ||
      !Object.hasOwn(comparisonFields, state.comparison) ||
      !Object.hasOwn(salaryFields, state.salaryMetric)) throw new Error('Unsupported HR source parameter state.');
  const definition = catalog.worksheets[sheet];
  const query = insertInteractionFilters(queryText[sheet], interactionFilters, '/*__INTERACTIONS__*/', 'afterTable')
    .replaceAll('/*__YEAR__*/', String(state.year)).replaceAll('/*__MONTH__*/', String(state.month))
    .replaceAll('__SAT_FIELD__', satisfactionFields[state.satisfaction])
    .replaceAll('__COMPARISON_FIELD__', comparisonFields[state.comparison])
    .replaceAll('__SALARY_FIELD__', salaryFields[state.salaryMetric]);
  const columnMetadata: ColumnMetadataMap = {};
  for (const dimension of resolvedDimensions(sheet, state)) {
    columnMetadata[dimension === 'SelectedMonthTerm' ? '[SelectedMonthTerm]' : `Employee Months[${dimension}]`] =
      { name: dimension, displayName: dimension };
  }
  for (const alias of Object.keys(definition.expressions)) {
    const format = ['Share', 'Rate'].includes(alias) ? '0.0%' :
      (['Value', 'Prior', 'Label'].includes(alias) && definition.format === 'currency') ||
      ['Salary', 'Income', 'MonthlyRate'].includes(alias) ? '$#,##0' : alias === 'Hourly' ? '$#,##0.0' : '#,##0';
    columnMetadata[`[${alias}]`] = { name: alias, displayName: alias, format };
  }
  return { connection: 'hr', query, columnMetadata, vegaLiteSpec: visualization(sheet, state) };
}

export function formatValue(value: unknown, format = 'integer'): string {
  if (value === null || value === undefined) return '';
  if (typeof value !== 'number') return String(value);
  if (!Number.isFinite(value)) throw new Error('Nonfinite HR result.');
  return new Intl.NumberFormat('en-US', format === 'percent'
    ? { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 }
    : format === 'currency' || format === 'currency1'
      ? { style: 'currency', currency: 'USD', maximumFractionDigits: format === 'currency1' ? 1 : 0,
          minimumFractionDigits: format === 'currency1' ? 1 : 0 }
      : { maximumFractionDigits: 0 }).format(value);
}

export function records(table: DataTable): Record<string, unknown>[] {
  return table.rows.map(row => Object.fromEntries(table.columns.map((column, i) => [column.name, row[i]])));
}

export function visualization(sheet: Worksheet, state: ReportState): VisualizationSpec {
  const definition = catalog.worksheets[sheet];
  const [dimension, comparison] = resolvedDimensions(sheet, state);
  const base = { $schema: 'https://vega.github.io/schema/vega-lite/v6.json', data: { name: 'table' } };
  if (definition.kind === 'stacked-trend') return {
    ...base,
    transform: [
      { calculate: "datum.EmployeeColor === 'Active' ? 0 : datum.EmployeeColor === 'Terminated' ? 1 : 2", as: 'StackOrder' },
      { calculate: "datum.EmployeeColor === 'Active' ? datum.Value : 0", as: 'ActiveValue' },
      { joinaggregate: [{ op: 'max', field: 'ActiveValue', as: 'ActiveTotal' }], groupby: ['SnapshotMonth'] },
      { calculate: "datum.EmployeeColor === 'Active' ? datum.Value / 2 : datum.ActiveTotal + datum.Value / 2", as: 'LabelHeight' },
    ],
    encoding: { x: { field: 'SnapshotMonth', type: 'ordinal', sort: 'ascending',
      axis: { labelExpr: monthLabels, labelAngle: 0, labelPadding: 8 } } },
    layer: [
      { transform: [{ filter: 'isValid(datum.Value) && datum.Value > 0' }],
        mark: { type: 'bar', stroke: 'white', strokeWidth: 0.6, width: { band: 0.8 } },
        encoding: {
          y: { field: 'Value', type: 'quantitative', stack: 'zero', axis: { labels: false, grid: true, tickCount: 3 } },
          color: { field: 'EmployeeColor', type: 'nominal', legend: null,
            scale: { domain: ['Active', 'Terminated', 'New'], range: [sourceColors.cream, sourceColors.gold, sourceColors.teal] } },
          order: { field: 'StackOrder', type: 'quantitative' },
          tooltip: [{ field: 'EmployeeColor' }, { field: 'Value', title: 'Employees', format: ',.0f' }],
        } },
      { transform: [{ aggregate: [{ op: 'max', field: 'Prior', as: 'Previous' }], groupby: ['SnapshotMonth'] }],
        mark: { type: 'line', color: sourceColors.gray, strokeWidth: 2 },
        encoding: { y: { field: 'Previous', type: 'quantitative', axis: { labels: false, grid: true, tickCount: 3 } },
          tooltip: [{ field: 'Previous', title: `${state.year - 1} employees`, format: ',.0f' }] } },
      { transform: [{ filter: "datum.EmployeeColor === 'Active' && datum.Value > 0" }],
        mark: { type: 'text', color: sourceColors.ink, baseline: 'middle', fontSize: 12 },
        encoding: { y: { field: 'LabelHeight', type: 'quantitative' }, text: { field: 'Value', format: ',.0f' } } },
      { transform: [{ filter: "datum.EmployeeColor === 'Terminated' && datum.Value > 0" },
          { joinaggregate: [{ op: 'max', field: 'Value', as: 'Largest' }] },
          { filter: 'datum.Value === datum.Largest' }],
        mark: { type: 'text', color: sourceColors.ink, fontSize: 12 },
        encoding: { y: { field: 'LabelHeight', type: 'quantitative' }, text: { field: 'Value', format: ',.0f' } } },
    ],
  };
  if (definition.kind === 'rate-trend') return {
    ...base,
    encoding: {
      x: { field: dimension, type: 'ordinal', sort: 'ascending', axis: hiddenAxis },
      y: { field: 'Rate', type: 'quantitative', axis: hiddenAxis, scale: { zero: true } },
      tooltip: [{ field: 'Rate', title: 'Attrition', format: '.1%' },
        { field: 'Prior', title: `Terminated ${state.year - 1}`, format: ',.0f' }],
    },
    layer: [
      { mark: { type: 'circle', color: sourceColors.gold, opacity: 0.22, size: 640 } },
      { mark: { type: 'text', color: '#888888', fontWeight: 'bold', fontSize: 11 },
        encoding: { text: { field: 'Rate', format: '.1%' } } },
    ],
  };
  if (definition.kind === 'trend') return {
    ...base,
    encoding: { x: { field: dimension, type: 'ordinal', sort: 'ascending',
      axis: { labelExpr: monthLabels, labelAngle: 0, labelPadding: 8 } } },
    layer: [
      { mark: { type: 'bar', width: { band: 0.55 } }, encoding: {
        y: { field: 'Value', type: 'quantitative', axis: hiddenAxis },
        color: { condition: { test: `datum.${dimension} === ${state.month}`,
          value: sheet === 'TermTimelineT' ? '#f8ae43' : sourceColors.teal },
          value: sheet === 'TermTimelineT' ? sourceColors.gold : sheet === 'NewTimeline' ? '#f8e1a4' : sourceColors.paleTeal },
        tooltip: [{ field: 'Value', title: String(state.year), format: definition.format === 'currency' ? '$,.0f' : ',.0f' },
          ...(sheet === 'TermTimelineT' ? [
            { field: 'SelectedMonthTerm', title: 'Selected termination month' },
            { field: 'AllYears', title: 'Terminated across source years', format: ',.0f' },
            { field: 'Rate', title: 'Source mark attrition', format: '.1%' },
          ] : [])],
      } },
      { transform: [{ aggregate: [{ op: 'max', field: 'Prior', as: 'Previous' }], groupby: [dimension] }],
        mark: { type: 'line', color: sourceColors.gray, strokeWidth: 2 }, encoding: {
        y: { field: 'Previous', type: 'quantitative', axis: hiddenAxis },
        tooltip: [{ field: 'Previous', title: String(state.year - 1), format: definition.format === 'currency' ? '$,.0f' : ',.0f' }],
      } },
      { transform: [{ filter: 'isValid(datum.Label) && datum.Label > 0' }],
        mark: { type: 'text', dx: -2, dy: -12, align: 'center', fontSize: 12 }, encoding: {
          y: { field: 'Value', type: 'quantitative', axis: null },
          text: { field: 'Label', format: definition.format === 'currency' ? '$,.0f' : ',.0f' },
        } },
    ],
  };
  if (definition.kind === 'heatmap') return {
    ...base,
    transform: [{ joinaggregate: [
      { op: 'min', field: 'Value', as: 'ColorMin' },
      { op: 'max', field: 'Value', as: 'ColorMax' },
    ] }],
    encoding: {
      x: { field: dimension, type: 'ordinal', axis: { orient: 'top', labelAngle: 0, labelPadding: 6 } },
      y: { field: comparison, type: 'ordinal', sort: comparison === 'AgeGroup' ? ageOrder : 'ascending',
        axis: { labelPadding: 8, labelLimit: 110 } },
    },
    layer: [
      { mark: { type: 'rect', stroke: 'white', strokeWidth: 0.8 }, encoding: {
        color: { field: 'Value', type: 'quantitative', legend: null,
          scale: { type: 'quantize', zero: false,
            range: ['#f5d179', '#e7d6ac', '#78a09c', '#346762'] } },
        tooltip: [{ field: dimension }, { field: comparison }, { field: 'Value', title: 'Employees' },
          { field: 'Share', title: 'Share within rating', format: '.1%' }],
      } },
      { mark: { type: 'text', fontSize: 12, fontWeight: 'bold' }, encoding: {
        text: { field: 'Value', format: ',.0f' },
        color: { condition: {
          test: 'datum.Value >= datum.ColorMin + 0.75 * (datum.ColorMax - datum.ColorMin)',
          value: 'white',
        }, value: '#111111' },
      } },
    ],
  };
  if (definition.kind === 'donut') return {
    ...base,
    transform: [{ filter: 'isValid(datum.Value) && datum.Value > 0' },
      { calculate: sheet === 'Marital' ? "format(datum.Share, '.1%')" :
        `${['OvetTimeTer'].includes(sheet) ? "format(datum.Share, '.1%')" : "format(datum.Value, '$,.0f')"} + '\\n' + datum.${dimension}`,
        as: 'SourceLabel' }],
    layer: [
      { mark: { type: 'arc', innerRadius: 22, outerRadius: 32, stroke: 'white', strokeWidth: 1 },
        encoding: {
          theta: { field: 'Value', type: 'quantitative', stack: true },
          color: { field: dimension, type: 'nominal', legend: null,
            scale: sheet === 'PerfRating'
              ? { domain: [3, 4], range: ['#e8143a', '#f5d179'] }
              : sheet === 'Marital'
                ? { domain: ['Married', 'Single', 'Divorced'], range: ['#26b1b6', '#2b3141', '#ae2020'] }
                : { domain: ['No', 'Yes'], range: ['#f5d179', '#e8143a'] } },
          tooltip: [{ field: dimension }, { field: 'Value', format: definition.format === 'currency' ? '$,.0f' : ',.0f' }],
        } },
      { mark: { type: 'text', radius: 52, fontSize: 11, lineBreak: '\n' },
        encoding: { theta: { field: 'Value', type: 'quantitative', stack: true },
          text: { field: 'SourceLabel', type: 'nominal' } } },
    ],
  };
  if (definition.kind === 'circles') return {
    ...base,
    mark: { type: 'circle', stroke: 'white', strokeWidth: 1, opacity: 1 },
    encoding: {
      x: { field: dimension, type: 'ordinal', sort: 'ascending', axis: { orient: 'top', labelAngle: 0 } },
      size: { field: 'Value', type: 'quantitative', legend: null, scale: { range: [70, 1600] } },
      color: { field: 'Value', type: 'quantitative', legend: null,
        scale: { type: 'quantize', zero: false, range: ['#f5d179', '#d9d9d9', '#346762'] } },
      tooltip: [{ field: dimension }, { field: 'Value', title: 'Employees' }, { field: 'Salary', format: '$,.0f' }],
    },
    layer: [
      { mark: { type: 'circle', stroke: 'white', opacity: 1 } },
      { mark: { type: 'text', color: 'white', fontSize: 10 }, encoding: { text: { field: 'Value', format: ',.0f' }, size: { value: 10 } } },
    ],
  };
  if (definition.kind === 'columns') return {
    ...base,
    encoding: { x: { field: dimension, type: 'ordinal', sort: slabOrder,
      axis: { labelAngle: 0, labelLimit: 80, labelPadding: 8 } } },
    layer: [
      { mark: { type: 'bar', color: sourceColors.darkTeal, width: { band: 0.76 } },
        encoding: { y: { field: 'Value', type: 'quantitative', axis: hiddenAxis }, tooltip: [{ field: dimension }, { field: 'Value' }] } },
      { mark: { type: 'text', dy: -8, color: sourceColors.ink, fontSize: 12 },
        encoding: { y: { field: 'Value', type: 'quantitative', axis: hiddenAxis }, text: { field: 'Value', format: ',.0f' } } },
    ],
  };
  return {
    ...base,
    encoding: {
      y: { field: dimension, type: 'nominal', sort: dimension === 'AgeGroup' ? ageOrder : 'ascending',
        axis: { labelColor: '#a1d1cb', labelFontWeight: 'bold', labelPadding: 6, labelLimit: 110 } },
      x: { field: 'Value', type: 'quantitative', axis: hiddenAxis, scale: { zero: true } },
    },
    layer: [
      { mark: { type: 'bar', color: sourceColors.gold, height: { band: 0.8 } },
        encoding: { tooltip: [{ field: dimension }, { field: 'Value', title: 'Employees', format: ',.0f' }] } },
      { mark: { type: 'text', align: 'left', dx: 4, color: 'white', fontSize: 12, fontWeight: 'bold' },
        encoding: { text: { field: 'Value', format: ',.0f' } } },
    ],
  };
}
