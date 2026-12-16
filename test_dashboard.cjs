const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const html = fs.readFileSync(__dirname + "/index.html","utf8");
const script = html.slice(html.indexOf("const SNAPSHOT = "),html.lastIndexOf("</script>"));
new vm.Script(script);
function boot(previous,version=17) {
  const context=vm.createContext({localStorage:{getItem:k=>k.endsWith("-v"+version)&&previous?JSON.stringify(previous):null}});
  vm.runInContext(script.slice(0,script.indexOf("function header()")),context);
  return expression=>JSON.parse(vm.runInContext("JSON.stringify("+expression+")",context));
}
const read=boot();
const snapshot=read("SNAPSHOT");
const data=read("data");
assert.equal(data.previous.length+data.events.length,snapshot.shows.length-1);
assert.equal(read("state.rows2025.length+state.rows2026.length"),snapshot.details.length-1);
assert.deepEqual([data.base.count,data.base.qty,data.base.income],[8,29163,2122931.85]);
assert.deepEqual([data.target,data.qtyTarget,data.allocationGap,data.qtyGap],[3184397.78,43745,0,0]);
for(const group of ["monthly","skus","types"]){
  assert.equal(read('sum(data.'+group+',"qty")'),data.now.qty);
  assert.equal(read('moneySum(data.'+group+',"income")'),data.now.income);
}
assert.equal(read('data.done.every(e=>e.income==null?e.lines.every(r=>r.income===null):moneySum(e.lines,"income")===e.income)'),true);
assert.equal(read('data.plans.every(e=>e.lines.every(l=>l.income===null))'),true);
assert.equal(read('moneySum(data.skus,"baseline")'),data.base.income);
assert.equal(read('sum(data.skus,"q")'),data.qtyTarget);
assert.equal(read('moneySum(data.skus,"goal")'),data.target);
assert.throws(()=>read('sheetState({...SNAPSHOT,shows:SNAPSHOT.shows.slice(1)})'));
assert.throws(()=>read('sheetState({...SNAPSHOT,details:[...SNAPSHOT.details,SNAPSHOT.details[1]]})'));
assert.throws(()=>read('sheetState({...SNAPSHOT,shows:[...SNAPSHOT.shows,SNAPSHOT.shows[1]]})'));
assert.throws(()=>read('normalizeState({...state,targetGrowth:"bad"})'));
const old=read("state");
old.targetGrowth=.4;
old.skuTargets["S803-ST-BK-US"]=0;
old.monthly["10"]={manual:true,expectation:123456,qtyTarget:3000};
old.rows2026=[];
const migrated=boot(old);
assert.equal(migrated("data.now.qty"),data.now.qty);
assert.equal(migrated("data.monthly[9].goal"),123456);
assert.equal(migrated("data.monthly[9].q"),3000);
assert.equal(migrated('data.skus.find(s=>s.sku==="S803-ST-BK-US").q'),0);
assert.equal(boot(old,18)("data.now.qty"),0);
if(snapshot.asOf==="2026-12-15"){
  assert.deepEqual([data.now.count,data.now.qty,data.now.income,data.now.pending,data.now.estimated],[11,18311,1090243,1,237051.75]);
  assert.equal(data.monthly[8].qty,821);
  assert.equal(data.events.filter(e=>e.startDate==="2026-10-08").length,2);
  assert.equal(data.events.find(e=>e.group==="G19").income,null);
  assert.equal(data.events.find(e=>e.group==="G21").lines.length,3);
  const stock=read("inventoryReport(data.events,SNAPSHOT.asOf)");
  assert.deepEqual([stock.qty,stock.flagged,stock.active.length,stock.ready.length],[4342,4,2,7]);
  assert.deepEqual([stock.skuQty,stock.positiveSkus,stock.skuBalances.length],[18757,18,19]);
  assert.equal(stock.skuBalances.filter(t=>t.review).reduce((a,t)=>a+t.end,0),1879);
  assert.equal(stock.latest.find(t=>t.r.sku==="T511-ST-BK-US").end,0);
  assert.equal(stock.latest.find(t=>t.r.sku==="E310-ST-RD-US").status,"running");
  assert.equal(stock.history.find(t=>t.group==="G14"&&t.r.sku==="T511-ST-WT-US").delta,844);
  assert.equal(stock.latest.filter(t=>t.status==="stale").reduce((a,t)=>a+t.end,0),11439);
  assert.equal(read('data.previous.every(e=>e.startDate.startsWith("2025-"))'),true);
}
if(snapshot.asOf==="2026-12-16"){
  assert.deepEqual([data.now.count,data.plans.length,data.now.qty,data.now.income,data.now.firstPayment,data.now.actualRev],
    [10,2,20948,1471807.88,359144.24,1112663.64]);
  const group=id=>data.events.find(e=>e.group===id);
  assert.equal(group("G09").type,"VIEW");
  assert.equal(group("G13").rows[0].promoPrice,49.95);
  assert.equal(group("G14").lines.find(r=>r.sku==="T511-ST-WT-CA-326").qty,1200);
  assert.equal(group("G15").qty,1503);
  assert.equal(group("G15").lines.length,4);
  assert.equal(group("G16"),undefined);
  assert.equal(group("G17").qty,3028);
  for(const e of data.done){
    const rate=e.month===1?.05:.02;
    assert.equal(e.rows[0].assumedReturnsRatio,rate);
    assert.equal(e.firstPayment,Math.round(e.income*(1-rate)*25)/100);
    assert.equal(e.actualRev,Math.round((e.income-e.firstPayment)*100)/100);
    assert.equal(e.qty,e.rows[0].totalQty);
  }
  assert(data.plans.every(e=>e.income===null&&e.actualRev===null&&e.firstPayment===null));
  const stock=read("inventoryReport(data.events,SNAPSHOT.asOf)");
  const adjustment=stock.latest.find(t=>t.r.sku==="E310-ST-BK-US-326-AZB");
  assert.deepEqual([adjustment.end,adjustment.status],[-2,"review"]);
  assert.deepEqual([stock.skuQty,stock.qty,stock.positiveSkus],[14591,4674,14]);
  assert(stock.ready.every(t=>t.end>0));
  assert.throws(()=>read('sheetState({...SNAPSHOT,details:SNAPSHOT.details.map((r,i)=>i===1?r.map((c,j)=>j===13?"-1":c):r)})'));
}
const split=read(`(()=>{
  const event=(date,ends)=>({stage:"actual",endDate:date,lines:ends.map((end,i)=>({
    sku:"A",warehouse:String(i),beginInventory:10,endInventory:end,qty:10-end
  }))});
  const old=event("2026-01-01",[9]),recent=event("2026-02-01",[3,5]);
  const stock=extra=>inventoryReport([old,recent,...extra],"2026-03-01");
  return [stock([]).skuQty,stock([]).positiveSkus,stock([event("2026-02-01",[3])]).skuBalances[0].end,
    stock([event("2026-02-02",[null])]).skuBalances[0].end];
})()`);
assert.deepEqual(split,[8,1,null,null]);
console.log("PASS: Google Sheets, grouping, allocation, targets, migration, stock reconciliation and exclusions.");
