// "Service order value in period" on the Overview: orders marked as services, with the
// same period, filter and cancellation rules as the order value.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { readWorkbook, workbookScenario } from '../src/data/workbook.js';
import { computeMetrics } from '../src/core/metrics.js';

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const bytes = file => { const b = readFileSync(path.join(root, 'data/templates', file)); return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength); };

const sale = (id, date, amount, extra = {}) => ({ id, date, amount, customer_id: 'C1', channel: 'Online', status: 'completed', offering_type: 'service', ...extra });
const records = {
  customers: [{ id: 'C1', owner: 'Mei' }],
  sales: [
    sale('S1', '2026-08-01', 10000),
    sale('S2', '2026-08-15', 2550, { channel: 'Shop', status: 'pending' }),
    sale('P1', '2026-08-10', 7000, { offering_type: 'product' }),
    sale('X1', '2026-08-10', 999, { status: 'excluded' }),
    sale('OLD', '2026-07-31', 4000),
    sale('FUTURE', '2026-09-01', 8000),
  ],
};

test('service order value counts only service orders in the period, not cancelled ones', () => {
  const m = computeMetrics(records, '2026-08-20');
  assert.equal(m.service_order_value, 12550);
  assert.equal(m.service_order_count, 2);
  assert.equal(m.period_order_value, 19550, 'the order value still includes products');
});

test('service order value follows the period and the filters', () => {
  const july = computeMetrics(records, '2026-08-20', { periodStart: '2026-07-01', periodEnd: '2026-07-31' });
  assert.deepEqual([july.service_order_value, july.service_order_count], [4000, 1]);
  const shop = computeMetrics(records, '2026-08-20', { filters: { channel: 'Shop' } });
  assert.deepEqual([shop.service_order_value, shop.service_order_count], [2550, 1]);
  const nobody = computeMetrics(records, '2026-08-20', { filters: { owner: 'Amir' } });
  assert.deepEqual([nobody.service_order_value, nobody.service_order_count], [0, 0]);
});

// Expected figures are added up here from the workbook's own cells, not by the app's mapping.
for (const file of ['BetterSpace_B2C.xlsx', 'BetterSpace_B2B.xlsx']) {
  test(`${file}: service order value matches the workbook rows`, async () => {
    const { sheets, missing } = await readWorkbook(bytes(file));
    const s = workbookScenario({ fileName: file, loadedAt: '', sheets, missing });
    const [head, ...rows] = sheets.Sales;
    const at = name => head.indexOf(name);
    const services = rows.filter(r => r[at('offering_type')] === 'Service' && r[at('status')] !== 'Cancelled' && String(r[at('sale_date')]).startsWith('2026-08'));
    const m = computeMetrics(s.records, s.reportingDate, { historyStart: s.historyStart });
    assert.equal(m.service_order_count, services.length);
    assert.equal(m.service_order_value, services.reduce((a, r) => a + Math.round(r[at('total_amount')] * 100), 0));
  });
}
