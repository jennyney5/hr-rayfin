import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createServer } from 'vite';
import { renderVisualToSvg } from '@microsoft/fabric-visuals/headless';

const root = path.resolve(import.meta.dirname, '..');
const live = path.resolve(process.argv[2]);
const output = path.resolve(process.argv[3]);
await fs.mkdir(output, { recursive: false });
const save = (name, value) => fs.writeFile(path.join(output, name), JSON.stringify(value, null, 2));
await save('render-status.json', { status: 'incomplete', full_migration_certified: false });
const status = JSON.parse(await fs.readFile(path.join(live, 'capture-status.json'), 'utf8'));
assert.equal(status.status, 'completed', 'Live capture is incomplete');
const states = JSON.parse(await fs.readFile(path.join(live, 'actual-app-live-query-results.json'), 'utf8'));
assert.equal(states.length, 175);
process.chdir(root);
const server = await createServer({
  root: path.join(root, 'packages', 'frontend'), server: { middlewareMode: true }, appType: 'custom',
});
try {
  const hr = await server.ssrLoadModule('/src/queries/hr/index.ts');
  const { toDataTable } = await server.ssrLoadModule('/src/lib/to-data-table.ts');
  const kinds = new Set(['bar', 'columns', 'stacked-trend', 'heatmap', 'circles', 'donut', 'trend', 'rate-trend']);
  const evidence = [];
  const factories = [];
  for (const state of states) {
    const factory = hr.worksheetQuery({ sheet: state.sheet, state: state.state });
    assert.equal(factory.query, state.query, `${state.scenario}/${state.sheet}: query drift`);
    factories.push({ scenario: state.scenario, sheet: state.sheet, ...factory });
    const definition = hr.catalog.worksheets[state.sheet];
    if (!kinds.has(definition.kind)) continue;
    const columns = [...new Set(state.rows.flatMap(row => Object.keys(row)))];
    const table = toDataTable({
      columns: columns.map(name => ({ name })), rows: state.rows.map(row => columns.map(name => row[name] ?? null)),
    }, factory.columnMetadata);
    const zone = Object.values(hr.catalog.layouts).flat().find(item => item.sheet === state.sheet);
    const width = Math.max(100, 1250 * zone.w / 100 - 12);
    const height = Math.max(60, 800 * zone.h / 100 - (['Age', 'Slab', 'SlabN'].includes(state.sheet) ? 35 : 12));
    const spec = { ...factory.vegaLiteSpec, width, height };
    const rendered = await renderVisualToSvg(spec, { data: { table },
      capabilities: hr.visualCapabilities, configVegaLite: hr.visualConfig });
    const file = `${state.scenario}-${definition.slug}.svg`;
    await fs.writeFile(path.join(output, file), rendered.svg);
    const { svg, ...counts } = rendered;
    evidence.push({ scenario: state.scenario, sheet: state.sheet, width, height,
      sourceRows: table.rows.length, bytes: svg.length, file, ...counts });
    await save('headless-render-evidence.json', evidence);
    assert(!rendered.diagnostics.some(item => item.severity === 'error'),
      `${state.scenario}/${state.sheet}: ${JSON.stringify(rendered.diagnostics)}`);
    assert(rendered.renderedDataMarkCount > 0, `${state.scenario}/${state.sheet}: no painted marks`);
    if (['trend', 'stacked-trend'].includes(definition.kind)) {
      assert(svg.includes('>Jan</text>') && svg.includes('>Dec</text>'),
        `${state.scenario}/${state.sheet}: incomplete monthly axis`);
      const month = definition.dimensions[0];
      assert.equal(new Set(hr.records(table).map(row => row[month])).size, 12);
    }
    if (definition.kind === 'heatmap') {
      for (const row of hr.records(table)) {
        assert(svg.includes(`>${row.Value}</text>`), `${state.sheet}: missing source count label`);
      }
    }
    if (['bar', 'columns'].includes(definition.kind)) {
      for (const row of hr.records(table)) {
        assert(svg.includes(`>${row.Value}</text>`), `${state.sheet}: clipped count ${row.Value}`);
      }
      assert(!svg.includes('aria-roledescription="axis" aria-label="X-axis for a linear scale'),
        `${state.sheet}: source-hidden quantitative X axis reappeared`);
      assert(!svg.includes('aria-roledescription="axis" aria-label="Y-axis for a linear scale'),
        `${state.sheet}: source-hidden quantitative Y axis reappeared`);
    }
    if (definition.kind === 'donut') {
      for (const row of hr.records(table).filter(row => typeof row.Value === 'number' && row.Value > 0)) {
        const label = ['Marital', 'OvetTimeTer'].includes(state.sheet)
          ? `${(row.Share * 100).toFixed(1)}%` : `$${Math.round(row.Value).toLocaleString('en-US')}`;
        assert(svg.includes(label), `${state.scenario}/${state.sheet}: missing source label ${label}`);
      }
    }
  }
  assert.equal(evidence.length, 70);
  await save('actual-render-factories.json', factories);
  await save('render-status.json', {
    status: 'passed', charts: evidence.length, scenarios: 5, queryFactoriesBoundToLiveResults: factories.length,
    checks: ['Painted data marks', 'No renderer errors', 'Full monthly domain', 'Heatmap counts', 'Donut value labels'],
    full_migration_certified: false, browser_visual_acceptance_required: true,
  });
  console.log(`Rendered ${evidence.length} actual-data charts across five states.`);
} finally {
  await server.close();
}
