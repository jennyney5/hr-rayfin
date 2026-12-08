import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createServer } from 'vite';

const root = path.resolve(import.meta.dirname, '..');
const output = path.resolve(process.argv[2]);
process.chdir(root);
await fs.mkdir(output, { recursive: true });
const frontend = path.join(root, 'packages', 'frontend');
const server = await createServer({ root: frontend, server: { middlewareMode: true }, appType: 'custom' });
try {
  const hr = await server.ssrLoadModule('/src/queries/hr/index.ts');
  const states = {
    'saved-default': hr.savedDefault,
    'june-2022': { ...hr.savedDefault, year: 2022, month: 6 },
    'january-2023': { ...hr.savedDefault, month: 1 },
    'satisfaction-environment-job-level': { ...hr.savedDefault, satisfaction: 'Environment Satisfaction', comparison: 'Job Level' },
    'salary-department': { ...hr.savedDefault, salaryMetric: 'Department' },
  };
  const factories = [];
  const filter = 'KEEPFILTERS(TREATAS({"Female"}, \'Employee Months\'[Gender]))';
  for (const [scenario, state] of Object.entries(states)) {
    for (const sheet of Object.keys(hr.catalog.worksheets)) {
      const factory = hr.worksheetQuery({ sheet, state });
      assert(!factory.query.includes('/*__'), `${scenario}/${sheet}: unresolved query substitution`);
      const selected = hr.worksheetQuery({ sheet, state, interactionFilters: [filter] });
      assert.equal(selected.query.split(filter).length - 1, 1, `${sheet}: lost or repeated interaction filter`);
      if (sheet === 'EmplSalary') assert(!selected.query.split('EVALUATE')[0].includes(filter));
      factories.push({ scenario, sheet, state, ...factory });
    }
  }
  assert.equal(factories.length, 175);
  for (const invalid of [{ year: 2019 }, { month: 13 }, { salaryMetric: 'Unknown' }]) {
    assert.throws(() => hr.worksheetQuery({ sheet: 'Age', state: { ...hr.savedDefault, ...invalid } }),
      /Unsupported HR source parameter state/);
  }
  await fs.writeFile(path.join(output, 'actual-app-query-factories.json'), JSON.stringify(factories, null, 2));
  await fs.writeFile(path.join(output, 'age-preflight.json'), JSON.stringify({
    query: factories.find(item => item.scenario === 'saved-default' && item.sheet === 'Age').query,
  }));
  console.log(`Captured ${factories.length} actual factories across ${Object.keys(states).length} parameter states.`);
} finally {
  await server.close();
}
