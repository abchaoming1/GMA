"use strict";
const STORE = "gma-2026-dashboard-v18";
const PREVIOUS = [17,16,15,14,13,12].map(v => "gma-2026-dashboard-v" + v);
const months = Array.from({length:12}, (_,i) => i+1);
const copy = obj => JSON.parse(JSON.stringify(obj));
const present = n => n != null && n !== "";
const sum = (rows, key) => rows.reduce((s,r) => s + Number(r[key] ?? 0),0);
const cents = v => Math.round((Number(v) + 1e-9) * 100);
const dollars = v => cents(v)/100;
const moneySum = (rows,k) => dollars(sum(rows,k));
const completeSum = (rows,k) => rows.length && rows.every(r=>present(r[k])) ? moneySum(rows,k) : null;
const ratio = (n,d) => d > 0 && present(n) ? n/d : null;
const by = (rows,key) => {
  const groups = new Map();
  for (const row of rows) {
    const k=key(row);
    if (!groups.has(k)) groups.set(k,[]);
    groups.get(k).push(row);
  }
  return groups;
};
const paymentFields = ['firstPayment','secondPayment','actualRev'];
const actual = r => r.year===2025 || (r.stage ? r.stage==='actual' :
  !!(r.isActual || +r.qty || +r.totalIncome || +r.netRev || +r.actualRev || /已结束|actual/i.test(r.status)));
const stageOf = r => actual(r) ? "actual" : r.stage || (/已定|confirmed/i.test(r.status) ? "confirmed" : "tentative");
const statusNames = {actual:"已录实绩",running:"进行中",confirmed:"已定",tentative:"暂定"};
const familyOf = sku => String(sku).split("-")[0];
const startOf = r => r.startDate || r.date || "";
const dateOrder = (a,b) => b.month-a.month || startOf(b).localeCompare(startOf(a));
const identity = r => JSON.stringify([r.year, +r.month, r.type.trim().toUpperCase(), startOf(r),r.endDate || ""]);
const numericFields = ["qty","totalIncome","promoPrice","beginInventory","endInventory","inventory","firstPayment","secondPayment","actualRev","rebateRate","assumedReturnsRatio","groupTotalIncome","grossRev","netRev","forecastQty","forecastTotalIncome"];
function normalizeState(raw) {
  if (!raw || !Array.isArray(raw.rows2025) || !Array.isArray(raw.rows2026) ||
      !Array.isArray(raw.inventory2026 ?? []) || !Array.isArray(raw.appliedSalesUpdates ?? []))
    throw Error("备份中缺少年度数据或格式无效");
  const s=copy(raw);
  s.source ||= copy(INITIAL_STATE.source);
  s.appliedSalesUpdates ||= [];
  s.monthly ||= {};
  s.skuTargets ||= {};
  s.skuIncomeTargets ||= {};
  s.inventory2026 ||= [];
  s.targetGrowth=Number(s.targetGrowth ?? 0.5);
  if (!Number.isFinite(s.targetGrowth) || s.targetGrowth < -1) throw Error("年度增幅无效");
  for (const obj of [s.monthly,s.skuTargets,s.skuIncomeTargets,s.source]) {
    if (typeof obj !== "object" || Array.isArray(obj)) throw Error("备份格式无效");
  }
  for (const v of [...Object.values(s.skuTargets),...Object.values(s.skuIncomeTargets),...Object.values(s.monthly).flatMap(m=>[m.expectation,m.qtyTarget])]) {
    if (present(v) && (!Number.isFinite(+v) || +v<0)) throw Error("目标数值无效");
  }
  for (const r of s.inventory2026) {
    if (!r || typeof r.sku!=="string" || ["originalInventory","transferInventory","totalInventory"].some(k=>!Number.isFinite(+(r[k]??0)))) throw Error("库存数据无效");
  }
  for (const year of [2025,2026]) {
    s['rows'+year].forEach((r,i)=>{
      if (!r || typeof r.sku !== 'string' || !r.sku.trim() || !months.includes(+r.month) ||
          numericFields.some(k=>present(r[k])&&!Number.isFinite(+r[k]))) throw Error(year+" 年第 "+(i+1)+" 行数据有误");
      r.year=year;
      r.month=+r.month;
      r.id ||= year+"-row-"+i;
      r.type=String(r.type||"未分类");
      r.sku=r.sku.trim();
      r.totalIncome ??= r.grossRev ?? null;
      if (r.actualRev===undefined) r.actualRev=r.netRev ?? null;
      if (![startOf(r),r.endDate].every(v=>!v||typeof v==="string")) throw Error("活动日期无效");
      if (r.stage && !Object.hasOwn(statusNames,r.stage)) throw Error("活动状态无效");
      if (year===2026 && !actual(r) && !r.stage) {
        // Earlier versions populated unsold plans with zeroes, including settlement fields.
        for (const k of ["qty","totalIncome","grossRev","endInventory","netRev",...paymentFields])
          if (r[k]===0) r[k]=null;
      }
    });
  }
  return s;
}

// Allocate group-level figures once. Cumulative rounding keeps the last cent in the total.
function allocate(total, weights, scale=100) {
  let allocated=0, running=0;
  const weight=weights.reduce((a,b)=>a+b,0);
  return weights.map((n,i)=>{
    running+=n;
    const next=Math.round(total*scale*(weight ? running/weight : (i+1)/weights.length)+1e-8);
    const share=(next-allocated)/scale;
    allocated=next;
    return share;
  });
}
function eventsFor(s,year) {
  const data=s['rows'+year];
  const groups=by(data,r=>r.groupId ? r.groupId : identity(r));
  return Array.from(groups.values(),rows=>{
    const first=rows.find(r=>r.isGroupStart) || rows[0];
    const booked=rows.filter(actual);
    const stage=booked.length ? "actual" : stageOf(first);
    const grouped=first.sheetGroup || year===2025;
    const weights=rows.map(r=>present(r.totalIncome)?+r.totalIncome:present(r.promoPrice)&&present(r.qty)?dollars(r.qty*r.promoPrice):null);
    const estimate=weights.every(present)?dollars(weights.reduce((a,b)=>a+b,0)):null;
    const income=!booked.length?null:grouped?present(first.groupTotalIncome)?dollars(first.groupTotalIncome):null:completeSum(booked,"totalIncome");
    const event={year,month:first.month,type:first.type,startDate:startOf(first),endDate:first.endDate||"",stage,
      id: data.indexOf(rows[0]),group:first.groupId||"",estimate,rows,qty:sum(booked,"qty"),income,models:[...new Set(rows.map(r=>familyOf(r.sku)))],
      expectedQty:sum(rows,"forecastQty"),expected:moneySum(rows,"forecastTotalIncome")};
    for(const k of paymentFields) {
      const original="original"+k[0].toUpperCase()+k.slice(1);
      event[k]=grouped ? (booked.length && present(first[original]) ? dollars(first[original]) : null) : completeSum(booked,k);
    }
    event.lines=rows.map(r=>({...r,income:actual(r)?r.totalIncome:null}));
    if(grouped){
      // Do not treat line estimates as sales. Only distribute an existing show total.
      const basis=weights.every(present)?weights:rows.map(r=>+r.qty||0);
      for(const k of ["income",...paymentFields]){
        const parts=present(event[k])?allocate(event[k],basis):rows.map(()=>null);
        event.lines.forEach((r,i)=>r[k]=parts[i]);
      }
    }
    return event;
  }).sort(dateOrder);
}
function equalParts(total,scale) {
  const n=Math.round(total*scale);
  return months.map(m=>(Math.floor(n/12)+(m<=n%12?1:0))/scale);
}
function totals(events) {
  const done=events.filter(e=>e.stage==="actual");
  const pending=done.filter(e=>!present(e.income));
  return {pending:pending.length,estimated:completeSum(pending,"estimate"),count:done.length,qty:sum(done,"qty"),income:moneySum(done,"income"),
    ...Object.fromEntries(paymentFields.map(k=>[k,completeSum(done,k)]))};
}
function summarize(s) {
  const previous=eventsFor(s,2025), events=eventsFor(s,2026);
  const done=events.filter(e=>e.stage==="actual"), plans=events.filter(e=>e.stage!=="actual");
  const base=totals(previous), now=totals(done);
  const target=dollars(base.income*(1+s.targetGrowth)), qtyTarget=Math.ceil(base.qty*(1+s.targetGrowth)-1e-8);
  const equal=equalParts(target,100), equalQty=equalParts(qtyTarget,1);
  const monthly=months.map(month=>{
    const custom=s.monthly[month]||{};
    const shows=events.filter(e=>e.month===month);
    const old=totals(previous.filter(e=>e.month===month));
    const t=totals(shows);
    const goal=custom.manual && present(custom.expectation) ? dollars(custom.expectation) : equal[month-1];
    const q=present(custom.qtyTarget) ? +custom.qtyTarget : equalQty[month-1];
    return {month, ...t, old, goal, q, plans:shows.length-t.count,
      completion:t.count>t.pending?ratio(t.income,goal):null, qtyCompletion:t.count?ratio(t.qty,q):null};
  });
  const allLines=[...previous,...events].flatMap(e=>e.lines);
  const skus=Array.from(by(allLines,r=>r.sku),([sku,lines])=>{
    const old=lines.filter(r=>r.year===2025);
    const sold=lines.filter(r=>r.year===2026 && actual(r)).sort(dateOrder);
    const income=moneySum(sold,"income"), qty=sum(sold,"qty");
    const baseline=moneySum(old,"income"), qty25=sum(old,"qty");
    const latest=sold[0]||old[0]||lines[0];
    return {sku,model:latest.model||'',family:familyOf(sku),latest,lines,qty,qty25,income,baseline,
      price:latest.promoPrice,pending:sold.some(r=>!present(r.income)),avg:ratio(income,sum(sold.filter(r=>present(r.income)),"qty"))};
  }).sort((a,b)=>a.sku.localeCompare(b.sku));
  // Rounding order must not depend on changes to the current sales ranking.
  const qtyParts=allocate(qtyTarget,skus.map(r=>r.qty25),1), incomeParts=allocate(target,skus.map(r=>r.baseline));
  skus.forEach((r,i)=>{
    r.q=Object.hasOwn(s.skuTargets,r.sku) && present(s.skuTargets[r.sku]) ? +s.skuTargets[r.sku] : qtyParts[i];
    r.goal=Object.hasOwn(s.skuIncomeTargets,r.sku) && present(s.skuIncomeTargets[r.sku]) ? +s.skuIncomeTargets[r.sku] : incomeParts[i];
    r.behind=r.q>r.qty || r.goal>r.income;
  });
  skus.sort((a,b)=>b.qty-a.qty || b.income-a.income || a.sku.localeCompare(b.sku));
  const types=Array.from(by(done,e=>e.type),([type,list])=>({type,...totals(list)})).sort((a,b)=>b.income-a.income);
  return {base,now,done,plans,target,qtyTarget,previous,events,monthly,skus,types,
    gap:dollars(target-now.income), allocationGap:dollars(target-moneySum(monthly,"goal")), qtyGap:qtyTarget-sum(monthly,"q")};
}
function warnings(e) {
  const out=[];
  if (e.stage==="actual") {
    if(e.income==null)out.push("场次营收待补");
    if(present(e.rows[0].totalQty)&&+e.rows[0].totalQty!==e.qty)out.push("场次销量与明细不符");
    if(present(e.income)&&present(e.estimate)&&Math.abs(e.income-e.estimate)>=1)out.push("场次总额与明细推算不一致");
    if(e.firstPayment==null) out.push("第一笔返点待确认");
    if(e.actualRev==null) out.push("实际收入待补");
    if(e.secondPayment==null) out.push("第二笔返点待确认");
    for(const r of e.rows) {
      if(r.endInventory<0) out.push(r.sku+" 账面负库存 "+r.endInventory+" 件，待核对");
      if(present(r.beginInventory)&&present(r.endInventory)&& +r.beginInventory-Number(r.qty)!==+r.endInventory)
        out.push(r.sku+" 库存差 "+(+r.beginInventory-r.qty-r.endInventory)+" 件");
      if(present(r.totalIncome) && +r.promoPrice && cents(+r.qty*r.promoPrice)!==cents(r.totalIncome)) out.push(r.sku+" 单价与营收待核");
    }
  }
  return out;
}
function inventoryReport(events,asOf){
  const history=events.filter(e=>e.stage==="actual").flatMap(e=>e.lines.map(r=>{
    const begin=r.beginInventory??r.inventory??null, end=r.endInventory??null;
    const delta=[begin,end,r.qty].every(present)?begin-r.qty-end:null;
    return {e,r,begin,end,delta,rate:ratio(r.qty,begin),group:e.group,date:e.endDate||e.startDate};
  }));
  // Pick one latest completed group per exact SKU, retaining its warehouse rows.
  const latest=[],skuBalances=[],active=events.filter(e=>e.stage==="running");
  for(const [sku,entries] of by(history,t=>t.r.sku)){
    const date=entries.map(t=>t.date).sort().at(-1);
    const last=entries.filter(t=>t.date===date);
    const tied=new Set(last.map(t=>t.e)).size>1;
    const ongoing=active.some(e=>e.rows.some(r=>r.sku===sku));
    const planned=events.some(e=>["tentative","confirmed"].includes(e.stage)&&e.rows.some(r=>r.sku===sku));
    for(const t of last){
      t.days=Math.floor((Date.parse(asOf)-Date.parse(t.date))/86400000);
      t.status=tied||t.delta!==0||t.end<0?"review":ongoing?"running":t.end===0?"clear":planned?"planned":t.days>90?"stale":"ready";
      latest.push(t);
    }
    // A same-day tie between different groups cannot safely be summed as warehouse splits.
    const end=tied?null:completeSum(last,"end");
    const review=last.some(t=>t.status==="review");
    skuBalances.push({sku,lines:last,end,review,shows:[...new Set(last.map(t=>t.e))]});
  }
  skuBalances.sort((a,b)=>(b.end??-1)-(a.end??-1)||a.sku.localeCompare(b.sku));
  const order={ready:0,review:1,running:2,planned:3,stale:4,clear:5};
  latest.sort((a,b)=>order[a.status]-order[b.status] || b.end-a.end || a.r.sku.localeCompare(b.r.sku));
  const ready=latest.filter(t=>t.status==="ready");
  return {history,latest,active,ready,qty:sum(ready,"end"),flagged:latest.filter(t=>t.status==="review").length,
    skuBalances,skuQty:sum(skuBalances,"end"),positiveSkus:skuBalances.filter(t=>t.end>0).length};
}
