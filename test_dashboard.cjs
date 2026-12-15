const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const html = fs.readFileSync(`${__dirname}/index.html`, 'utf8');
const script = html.slice(html.indexOf('const INITIAL_STATE = '), html.lastIndexOf('</script>'));
new vm.Script(script);
const logic = script.slice(0, script.indexOf('function header()'));
const initial = JSON.parse(html.match(/const INITIAL_STATE = (.*);/)[1]);
const reportId = 'gma-s803-20261008-20261016';
const key = 'gma-2026-dashboard-v17';

function boot(saved, storageKey = key) {
  const data = new Map(saved ? [[storageKey, JSON.stringify(saved)]] : []);
  const context = vm.createContext({
    localStorage: {getItem: k => data.get(k), setItem: (k, v) => data.set(k, v)},
  });
  vm.runInContext(logic, context);
  const read = expression => JSON.parse(vm.runInContext(`JSON.stringify(${expression})`, context));
  return {context, read};
}

const fresh = boot();
const added = fresh.read(`state.rows2026.filter(row => row.reportId === '${reportId}')`);
assert.equal(added.length, 4);
for (const row of added) {
  assert.equal(row.beginInventory - row.qty, row.endInventory);
  assert.equal(Math.round(row.qty * row.promoPrice * 100), Math.round(row.totalIncome * 100));
  assert.equal(row.actualRev, null);
  assert.equal(row.netRev, null);
  assert.equal(row.secondPayment, 0);
  assert.equal(row.rebateRate, .25);
  assert.equal(row.assumedReturnsRatio, .02);
}
const sum = field => Math.round(added.reduce((n, r) => n + r[field], 0) * 100) / 100;
assert.equal(sum('qty'), 1503);
assert.equal(sum('totalIncome'), 97619.85);
assert.equal(sum('firstPayment'), 23916.86);
assert.equal(sum('beginInventory'), 5000);
assert.equal(sum('endInventory'), 3497);
assert.equal(fresh.read('data.now.qty'), 14327);
assert.equal(Math.round(fresh.read('data.now.income') * 100), 92974825);
assert.equal(fresh.read('data.monthly[9].count'), 1);
assert.equal(fresh.read('data.done.find(e=>e.month===10).rows.length'), 4);
assert.equal(fresh.read('data.done.find(e=>e.month===10).stage'), 'actual');
assert.equal(fresh.read('data.monthly.find(r => r.month === 10).qty'), 1503);
assert.equal(fresh.read('data.skus.find(r => r.sku === "S803-ST-RD-US").qty'), 233);

const prior = structuredClone(initial);
prior.rows2026 = prior.rows2026.filter(row => row.reportId !== reportId);
delete prior.appliedSalesUpdates;
prior.source.currentMonth = 6;
prior.monthly['10'].expectation = 123456;
prior.monthly['10'].manual = true;
prior.rows2026[0].qty = 42;
const migrated = boot(prior, 'gma-2026-dashboard-v15');
assert.equal(migrated.read('state.rows2026.length'), prior.rows2026.length + 4);
assert.equal(migrated.read('state.rows2026[0].qty'), 42);
assert.equal(migrated.read('state.monthly["10"].expectation'), 123456);
assert.deepEqual(migrated.read('state.rows2025'), fresh.read('state.rows2025'));
assert.equal(migrated.read('state.source.currentMonth'), 10);
vm.runInContext('state = normalizeState(state)', migrated.context);
assert.equal(migrated.read('state.rows2026.length'), prior.rows2026.length + 4);

const edited = migrated.read('state');
edited.rows2026.find(row => row.reportId === reportId).qty = 400;
edited.rows2026 = edited.rows2026.filter(row => row.sku !== 'S803-ST-RD-US');
const reloaded = boot(edited);
assert.equal(reloaded.read(`state.rows2026.filter(row => row.reportId === '${reportId}').length`), 3);
assert.equal(reloaded.read(`state.rows2026.find(row => row.reportId === '${reportId}').qty`), 400);

const duplicate = structuredClone(prior);
duplicate.rows2026.push({...added[0], id: 'manual-existing', firstPayment: 7890.12});
const deduped = boot(duplicate);
assert.equal(deduped.read('state.rows2026.length'), prior.rows2026.length + 4);
assert.equal(deduped.read('state.rows2026.find(row => row.id === "manual-existing").firstPayment'), 7890.12);

const septemberId = 'gma-t511-20260909-20260914';
const september = fresh.read(`state.rows2026.filter(r => r.reportId === '${septemberId}')`);
assert.equal(september.length, 3);
assert.deepEqual(september.map(r => r.sku), ['T511-ST-WT-CA-326', 'T511-ST-WT-US', 'T511-ST-BK-US']);
for (const row of september) {
  assert.equal(row.beginInventory - row.qty, row.endInventory);
  assert.equal(Math.round(row.qty * row.promoPrice * 100), Math.round(row.totalIncome * 100));
  assert.equal(row.secondPayment, null);
  assert.equal(row.actualRev, null);
  assert.equal(row.reportTimezone, 'America/New_York');
  assert.equal(row.dataAsOf, '2026-09-17');
  assert.equal(row.testOrders, 0);
}
const septemberSum = field => Math.round(september.reduce((n, r) => n + r[field], 0) * 100) / 100;
assert.equal(septemberSum('qty'), 2800);
assert.equal(septemberSum('totalIncome'), 167860);
assert.equal(septemberSum('firstPayment'), 41125.70);
assert.equal(septemberSum('beginInventory'), 4000);
assert.equal(septemberSum('endInventory'), 1200);
assert.equal(fresh.read('data.monthly.find(r => r.month === 9).qty'), 2800);
assert.equal(fresh.read('data.skus.find(r => r.sku === "T511-ST-WT-CA-326").qty'), 1200);
assert.equal(fresh.read('data.done.find(a => a.startDate === "2026-09-09").rows.length'), 3);
assert.equal(september[1].firstPayment, 220.32);
const afterFirstReport = structuredClone(initial);
afterFirstReport.rows2026 = afterFirstReport.rows2026.filter(r => r.reportId !== septemberId);
afterFirstReport.appliedSalesUpdates = [reportId];
afterFirstReport.rows2026.find(r => r.reportId === reportId).firstPayment = 7900;
const secondMigration = boot(afterFirstReport);
assert.equal(secondMigration.read(`state.rows2026.filter(r => r.reportId === '${septemberId}').length`), 3);
assert.equal(secondMigration.read(`state.rows2026.find(r => r.reportId === '${reportId}').firstPayment`), 7900);
assert.equal(secondMigration.read('state.source.currentMonth'), 10);
vm.runInContext('state = normalizeState(state)', secondMigration.context);
assert.equal(secondMigration.read('state.rows2026.length'), afterFirstReport.rows2026.length + 3);

// Every view must reconcile to the same totals, even when the workbook cache is stale.
const read = fresh.read;
assert.deepEqual(read('[data.base.count,data.base.qty,data.base.income]'), [8,29163,2122931.85]);
assert.deepEqual(read('[data.target,data.qtyTarget,data.allocationGap,data.qtyGap]'), [3184397.78,43745,0,0]);
assert.deepEqual(read('[data.now.count,data.plans.length,data.now.actualRev,data.now.secondPayment]'), [7,2,null,null]);
assert.deepEqual(read('[data.monthly[5].completion,data.monthly[8].plans,data.monthly[9].secondPayment]'), [null,1,0]);
assert.equal(read('moneySum(data.skus,"baseline")'),2122931.85);
assert.equal(read('sum(data.skus,"q")'),43745);
assert.equal(read('moneySum(data.skus,"goal")'),3184397.78);
for (const group of ['monthly','skus','types']) {
  assert.equal(read('moneySum(data.'+group+',"income")'),929748.25);
  assert.equal(read('sum(data.'+group+',"qty")'),14327);
}
assert.equal(read('data.previous.every(e=>moneySum(e.lines,"income")===e.income)'),true);
assert.equal(read('data.plans.every(e=>e.lines.every(l=>l.income===null && l.actualRev===null))'),true);
assert.equal(read('stockTotal(state.inventory2026[0])'),9836);
assert.equal(read('stockMismatch(state.inventory2026[0])'),true);
assert.equal(migrated.read('data.monthly[9].goal'),123456);
const custom = read('state');
custom.skuTargets['S803-ST-RD-US']=0;
custom.monthly['9'].qtyTarget=400;
custom.rows2026.filter(r=>r.month===6).forEach(r=>{r.stage='confirmed';r.forecastQty=200;});
const modified=boot(custom,'gma-2026-dashboard-v16');
assert.equal(modified.read('data.now.qty'),14327);
assert.equal(modified.read('data.monthly[8].q'),400);
assert.equal(modified.read('data.skus.find(s=>s.sku==="S803-ST-RD-US").q'),0);
assert.equal(modified.read('data.events.find(e=>e.month===6).stage'),'confirmed');
assert.throws(()=>read('normalizeState({})'));
assert.throws(()=>read('normalizeState({...state,targetGrowth:"bad"})'));
console.log('PASS: 2025 and 2026, sales updates, plans, finance, inventory, goals, migration and deletion.');
