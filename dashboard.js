"use strict";
const $=id=>document.getElementById(id);
const esc=v=>String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[c]);
const icon=(name,size=17)=>`<svg class="icon" aria-hidden="true" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">${ICONS[name].map(([tag,attrs])=>`<${tag} ${Object.entries(attrs).map(([k,v])=>`${k}="${v}"`).join(' ')}/>`).join('')}</svg>`;
const num=(n,d=0)=>present(n)?Number(n).toLocaleString('en-US',{minimumFractionDigits:d,maximumFractionDigits:d}):"—";
const money=(n,d=2)=>present(n)?(n<0?"−":"")+"$"+num(Math.abs(n),d):"—";
const pct=(v,d=1)=>present(v)?num(v*100,d)+"%":"—";
const value=(n,qty)=>qty?num(n):money(n);
const clamp=v=>Math.min(1,Math.max(0,v||0));
const titleBtn=(action,label,name,extra="")=>`<button class="ib ${extra}" data-action="${action}" aria-label="${esc(label)}" title="${esc(label)}">${icon(name)}</button>`;
const link=(action,label)=>`<button class="link" data-action="${action}">${label}${icon("chevron-right",15)}</button>`;
const segmented=(key,items,selected)=>`<div class="seg">${items.map(([k,label])=>`<button data-action="${key}:${k}" aria-pressed="${k===selected}">${label}</button>`).join("")}</div>`;
const options=(items,val)=>items.map(([k,label])=>`<option value="${esc(k)}" ${String(k)===String(val)?"selected":""}>${esc(label)}</option>`).join("");
const badge=stage=>`<span class="badge ${stage}">${statusNames[stage]}</span>`;
const channel=type=>`<span class="channel ${['GMA','VIEW','LIVE'].includes(type)?type:'other'}">${esc(type)}</span>`;
const dates=e=>esc([e.startDate?.slice(5).replace("-","."),e.endDate?.slice(5).replace("-",".")].filter(Boolean).join(" – ")||e.month+"月");
const bar=(v,color="var(--teal)")=>`<div class="track"><div style="width:${clamp(v)*100}%;background:${color}"></div></div>`;
const warn=v=>present(v)&&v<.8?"bad":"";
const empty=label=>`<div class="empty">${icon("clipboard-list",24)}${label}</div>`;
const sumLine=(label,display,cls="")=>`<div class="pair ${cls}"><span>${label}</span><b>${display}</b></div>`;
const adjacent=(a,b)=>Math.abs(a-b)<.005;
let saveProblem="",lastSaved=null,undo=null,toastTimer;
const SOURCE_KEY=STORE+"-sheet";
function withGoals(snapshot,prior){
  const next=copy(snapshot);
  for(const k of ["targetGrowth","monthly","skuTargets","skuIncomeTargets"])if(prior[k]!=null)next[k]=copy(prior[k]);
  return normalizeState(next);
}
function restore() {
  try {
    for (const k of [STORE,...PREVIOUS]) {
      const raw=localStorage.getItem(k);
      if (!raw) continue;
      const prior=JSON.parse(raw);
      if(k!==STORE)return withGoals(INITIAL_STATE,prior);
      lastSaved=raw;
      if(prior.source?.asOf<SNAPSHOT.asOf){
        if(!prior.source.localChanges)return withGoals(INITIAL_STATE,prior);
        saveProblem="网站快照已更新。本机有活动修改，备份后可在数据管理中载入新版。";
      }
      return normalizeState(prior);
    }
  }catch{saveProblem="本机数据读取失败，当前显示发布版。请先备份。"}
  return normalizeState(INITIAL_STATE);
}
function sheetDialog(){
  if(location.protocol==="file:"){toast("本地文件仅显示快照，请在网站中同步 Google 表格");return;}
  let key="";
  try{key=localStorage.getItem(SOURCE_KEY)||""}catch{}
  modal("同步 Google 表格",`<p class="footnote">${key?"本浏览器已绑定原表。留空继续读取，填写可更换。":"首次使用请粘贴 GMA Sales Data 共享链接。"} 仅在本机读取，不回写、不更新公开网站。</p>
    ${input("Google 表格链接","sheet","",'type="url" autocomplete="off" placeholder="https://docs.google.com/spreadsheets/..." '+(key?"":"required"))}
    <p class="footnote">同步会替换本机活动和库存，保留增长率、月度和 SKU 目标。请先下载备份。</p>
    <div id="syncInfo" role="status"></div>`,async fd=>{
      const button=$("editForm").querySelector('[type="submit"]'),info=$("syncInfo");
      try{
        const url=fd.get("sheet").trim();
        if(url)key=url.match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]{20,100})(?:\/|$)/)?.[1];
        if(!key)throw Error("请填写有效的 Google 表格链接");
        button.disabled=true;info.textContent="正在校验促销明细和场次汇总…";
        const snapshot=await readGoogleSheet(key);
        if(!info.isConnected||!$("editor").open)return;
        const next=withGoals(snapshot,state),d=summarize(next);
        info.textContent=`共 ${d.previous.length+d.events.length} 组 · 2026 年 ${num(d.now.qty)} 件 · 确认营收 ${money(d.now.income)} · 待补 ${d.now.pending} 场`;
        if(confirm(info.textContent+"。替换本机活动和库存？")){
          localStorage.setItem(SOURCE_KEY,key);
          commit(next,"已同步至本机");
        }
      } catch(error){info.textContent=error.name==="TypeError"||error.name==="TimeoutError"?"读取失败，请检查网络和原表查看权限。原数据未变。":error.message}
      finally{button.disabled=false}
    },"读取并核对");
}
let state=restore(), data=summarize(state);
const nav=[["home","经营总览","layout-dashboard"],["events","活动管理","calendar-days"],["stock","促销余量","clipboard-list"],["products","产品分析","package"],["goals","目标管理","target"]];
let view=typeof location!=="undefined"&&location.hash==="#stock"?"stock":"home",chart="trend",metric="income",productTab="matrix",eventTab="list",year=2026,month=0,stage="all",search="",skuSearch="",onlyBehind=false,sort="qty",expanded=new Set();
const currentMonth=()=>new Date().getMonth()+1;
const latest=()=>data.done.map(e=>e.endDate||e.startDate).filter(Boolean).sort().at(-1);
function toast(message) {
  clearTimeout(toastTimer);
  $("toast").textContent=message;
  $("toast").classList.add("show");
  toastTimer=setTimeout(()=>$("toast").classList.remove("show"),3200);
}
function commit(next,message="已保存到本机",allowUndo=true) {
  try {
    const saved=localStorage.getItem(STORE);
    if (saved!==lastSaved) throw Error("另一页面已更新数据，请刷新后再试");
    const updated=normalizeState(next);
    const calc=summarize(updated);
    if(message.startsWith("已删除")||message==="已保存到本机"&&["rows2025","rows2026"].some(k=>JSON.stringify(updated[k])!==JSON.stringify(state[k])))updated.source.localChanges=true;
    const json=JSON.stringify(updated);
    localStorage.setItem(STORE,json);
    lastSaved=json;
    undo=allowUndo?state:null;
    state=updated;
    data=calc;
    saveProblem="";
    $("editor").close();
    render();
    toast(message);
  } catch(err) {
    const msg=err.name==='QuotaExceededError'?"浏览器空间不足，请先导出备份":err.message;
    if ($("editor").open && $("formError")) $("formError").textContent=msg;
    else toast(msg);
  }
}
function header(){
  $("header").innerHTML=`<div class="shell top"><button class="brand" data-action="nav:home"><span class="mark"><i></i><i></i><i></i></span>GMA<span>销售看板</span></button>
    <nav>${nav.map(([id,label,i])=>`<button data-action="nav:${id}" class="${view===id?'selected':''}">${icon(i,18)}${label}</button>`).join("")}</nav>
    <div class="tools">${undo?titleBtn("undo","撤销上次修改","undo-2"):""}
      <button class="dataBtn" data-action="manage">${icon('database',16)}数据管理${icon('chevron-down',14)}</button>
    </div></div>`;
}
function render() {
  header();
  const subtitles={home:`2026 年度<span class="divider"></span>最近实绩 ${esc(latest()||"尚未录入")}`,events:"按活动开始月归属 · 实绩与排期分开统计",stock:"按促销场次追踪 · 截至 "+esc(asOf()),products:"2026 年实绩 · 对比 2025 全年",goals:"2026 年度 · 按 2025 活动总额和销量拆解"};
  $("main").innerHTML=`<div class="shell">${saveProblem?`<p class="notice">${esc(saveProblem)}</p>`:""}
    <div class="heading"><div><h1>${nav.find(t=>t[0]===view)[1]}</h1><div class="subtitle">${subtitles[view]}</div></div>
    <div class="actions"><button class="btn" data-action="excel">${icon("download")}导出 Excel</button>
      ${view==="goals"?`<button class="btn primary" data-action="goals">${icon("settings-2")}调整目标</button>`:`<button class="btn primary" data-action="new">${icon("plus",19)}新增活动</button>`}
    </div></div>
    ${({home,events:eventsPage,stock:stockPage,products:productsPage,goals:targetsPage})[view]()}
    <footer>GMA &nbsp; / &nbsp; ${esc(state.source.file)} · ${esc(asOf())}${state.source.localChanges?" · 含本机修改":""} <span>${icon('hard-drive',14)}修改保存在当前浏览器</span></footer></div>`;
}
function metrics(items) {
  return `<div class="metrics">${items.map(([label,display,note,i,tint,action])=>`<button class="kpi" data-action="${action}">
      <span class="caption"><span class="tint ${tint}">${icon(i,17)}</span>${label}</span><strong>${display}</strong><small>${note}</small>
    </button>`).join("")}</div>`;
}
function home(){
  const {base,now,done,plans,monthly,skus}=data;
  const m=monthly[currentMonth()-1];
  const top=skus.filter(r=>r.qty>0).slice(0,5);
  const statement=m.count?`${m.count} 场实绩，营收 ${money(m.income)}，完成 ${pct(m.completion)}，售出 ${num(m.qty)} 件。`:
    `${data.plans.filter(e=>e.month===m.month&&e.stage==="running").length} 场进行中，暂无已结束场次。月度目标 ${money(m.goal)}，${num(m.q)} 件。`;
  return metrics([
    ["已确认营收",money(now.income),`${done.length-now.pending} 场已确认 · ${now.pending} 场待补`,"circle-dollar-sign","green","actuals"],
    ["累计销量",num(now.qty),`${done.length} 场已结束 · ${plans.filter(e=>e.stage==="running").length} 场进行中`,"shopping-bag","blue","ranking"],
    ["2025 Total Income",money(base.income),`全年 ${base.count} 场 · ${num(base.qty)} 件`,"calendar-check","gold","history"],
    ["活动场次",num(data.events.length),`已结束 ${done.length} &nbsp; 未结束 ${plans.length}`,"calendar-days","purple","nav:events"]
  ])+(now.pending?`<div class="pending">${icon("circle-alert",16)} <span>${done.filter(e=>!present(e.income)).map(e=>esc(e.group||e.type)).join("、")} 营收待补${present(now.estimated)?" · 估算 "+money(now.estimated):""}，未计入完成率</span>${link("nav:stock","促销余量")}</div>`:"")+`<div class="grid">
    <section class="panel chartPanel"><div class="panelHead">${chartTabs()}${chart!=="water"?metricSwitch():""}</div>
      ${chart==="trend"?trend():chart==="water"?waterfall():channels()}
    </section>
    <section class="panel progress"><div class="panelHead"><h2>年度目标进度</h2>${link("nav:goals","目标管理")}</div>${goalGauge()}</section>
    <section class="panel latest"><div class="panelHead"><h2>最近实绩</h2>${link("nav:events","全部活动")}</div>
      ${done.length?eventRows(done.slice(0,5),true):empty("尚无活动实绩")}</section>
    <section class="panel ranking"><div class="panelHead"><h2>SKU 销量 <span class="subtle">Top 5</span></h2>${link("ranking","全部排名")}</div>
      ${top.length?top.map((r,i)=>`<button class="rank" data-action="sku:${skus.indexOf(r)}"><span>${String(i+1).padStart(2,"0")}</span><span>${esc(r.sku)}${bar(r.qty/top[0].qty)}</span><b>${num(r.qty)}</b></button>`).join(""):empty("尚无销量")}</section>
  </div><button class="monthNote" data-action="month:${m.month}">${icon("info")}<b>${m.month}月结论</b><span>${statement}</span>${icon("chevron-right")}</button>`;
}
const chartTabs=()=>`<div class="chartTabs">${[["trend","月度趋势"],["water","营收瀑布"],["types","活动对比"]].map(([k,label])=>`<button data-action="chart:${k}" aria-pressed="${chart===k}">${label}</button>`).join("")}</div>`;
const metricSwitch=()=>segmented("metric",[["income","营收"],["qty","销量"]],metric);
function goalGauge(){
  const q=metric==="qty", t=q?data.qtyTarget:data.target,n=data.now[metric],p=ratio(n,t);
  const gap=q?t-n:dollars(t-n);
  return `<div class="gauge"><svg viewBox="0 0 244 135" aria-hidden="true"><path d="M 16 118 A 106 106 0 0 1 228 118" pathLength="100" stroke="#e7efef"/>
    <path d="M 16 118 A 106 106 0 0 1 228 118" pathLength="100" stroke="var(--teal)" stroke-dasharray="${100*clamp(p)} 100" opacity="${p?1:0}"/></svg>
    <div><strong>${pct(p)}</strong><span>${q?"销量":"营收"}完成率</span></div></div>
    ${sumLine(`年度目标 <em>${state.targetGrowth>=0?"+":""}${pct(state.targetGrowth,Number.isInteger(state.targetGrowth*100)?0:1)}</em>`,value(t,q))}
    ${sumLine(gap>=0?"目标缺口":"超出目标",value(Math.abs(gap),q))}
    ${sumLine("已完成",value(n,q),"positive")}`;
}
function trend(){
  const q=metric==="qty", key=q?"q":"goal",rows=data.monthly;
  const peak=Math.max(1,...rows.flatMap(m=>[m.old[metric],m[metric],m[key]]));
  const magnitude=10**Math.floor(Math.log10(peak/4));
  const tick=[1,1.5,2,2.5,3,4,5,6,8,10].map(n=>magnitude*n).find(v=>v>=peak/4);
  const max=tick*4;
  const axis=v=>(q?"":"$")+(v>=1000?num(v/1000,v%1000?1:0)+"k":num(v,Number.isInteger(v)?0:1));
  const points=rows.map((m,i)=>[(i+.5)*100/12,100-m[key]/max*100]);
  const line=points.map(([x,y],i)=>`${i?'L':'M'}${x} ${y}`).join(' ');
  return `<div class="legend"><span><i></i>2026 已录</span><span><i class="prior"></i>2025 实绩</span><span><i class="dash"></i>月度目标</span></div>
    <div class="plot">${[0,1,2,3,4].map(i=>`<div class="gridline" style="bottom:${25*i}%"><span>${axis(i*tick)}</span></div>`).join("")}
      ${rows.map((m,i)=>{
        const label=m.month+"月"+(m.count?"已录 "+value(m[metric],q):"暂无实绩");
        return `<button class="bars" data-action="month:${m.month}" aria-label="${label}">
          <i class="prev" style="height:${100*m.old[metric]/max}%"></i><i style="height:${100*m[metric]/max}%"></i>
          <span class="xlabel">${m.month}月</span>
          <span class="tip ${i<4?'leftTip':i>7?'rightTip':''}"><b>${m.month}月 · ${q?"销量":"营收"}</b><br>2026 &nbsp; ${m.count?value(m[metric],q):"未录入"}<br>2025 &nbsp; ${m.old.count?value(m.old[metric],q):"未录入"}<br>目标 &nbsp; ${value(m[key],q)}</span></button>`;
      }).join("")}
      <svg viewBox="0 0 100 100" preserveAspectRatio="none"><path d="${line}" fill="none" vector-effect="non-scaling-stroke" stroke="#d8872b" stroke-width="2" stroke-dasharray="5 4"/></svg>
    </div>`;
}
function waterfall(){
  const {base,now,target,gap}=data;
  const max=Math.max(target,base.income,now.income,1);
  const rows=[["2025",0,base.income],["增长额",base.income,dollars(target-base.income)],["目标",0,target],["缺口",now.income,gap],["已录",0,now.income]];
  return `<div class="water">${rows.map(([label,b,v],i)=>`<div><span>${i===3&&v<0?"超额":label}</span><i style="bottom:${100*Math.min(b,b+v)/max}%;height:${100*Math.abs(v)/max}%;background:${["#92a7ba","#5d86bf","#396cab",v<0?"#0a9783":"#da755d","var(--teal)"][i]}"><b title="${money(v)}">${money(Math.abs(v)/10000,2)}万</b></i></div>`).join("")}</div>`;
}
function channels(){
  const q=metric==="qty",rows=[...data.types].sort((a,b)=>b[metric]-a[metric]);
  return `<div class="channels">${rows.map(t=>`<button data-action="type:${data.types.indexOf(t)}">${channel(t.type)}<span>${t.count} 场</span>${bar(t[metric]/Math.max(1,rows[0][metric]))}<b>${value(t[metric],q)}</b></button>`).join("")||empty("暂无已录实绩")}</div>`;
}

function eventKey(e){return e.year+"-"+e.id}
function eventRows(rows,compact=false) {
  return `<div class="eventList ${compact?'compact':''}"><div class="eventRow headingRow">
    <span>活动日期</span><span>节目</span><span>产品</span>${compact?"":"<span>状态</span>"}<span>销量</span><span>${year===2025&&!compact?'2025 Total Income':'营收'}</span><span></span></div>
    ${rows.map(e=>{
      const sold=e.stage==="actual";
      return `<button class="eventRow" data-action="event:${eventKey(e)}"><span>${e.group?esc(e.group)+" · ":""}${dates(e)}</span><span>${channel(e.type)}</span>
        <span>${esc(e.models.join(' / '))}${compact?"":`<small>${e.rows.length} SKU</small>`}</span>
        ${compact?"":`<span>${badge(e.stage)} ${warnings(e).length?`<span class="flag" title="${esc(warnings(e).join(' / '))}">${icon("circle-alert",15)}</span>`:""}</span>`}
        <span>${sold?num(e.qty):"—"}</span><b>${sold?(present(e.income)?money(e.income):"待补"):"—"}</b>${icon("chevron-right",15)}</button>`;
    }).join("")}</div>`;
}
function eventsPage(){
  const src=year===2025?data.previous:data.events;
  return `<section class="panel"><div class="filters">${segmented("year",[[2026,"2026"],[2025,"2025"]],year)}
    ${segmented("eventTab",[["list","活动列表"],["timeline","时间轴"]],eventTab)}
    <label class="search">${icon("search",16)}<input type="search" aria-label="搜索活动" placeholder="组号、节目或 SKU" id="search" value="${esc(search)}"></label>
    ${eventTab==="list"?`<select aria-label="按月份筛选" id="month">${options([[0,"全部月份"],...months.map(m=>[m,m+"月"])],month)}</select>`:""}
    <select aria-label="筛选活动" id="stage">${options([["all","全部状态"],...Object.entries(statusNames),["warn","待核对"]],stage)}</select>
    ${search||stage!=="all"||month?titleBtn("clear","清空筛选","rotate-ccw"):""}</div>
    <div id="eventResult">${filteredEvents(src)}</div></section>`;
}
function filteredEvents(src){
  const rows=src.filter(e=>(eventTab!=="list"||!month||month===e.month) &&
    (stage==="all"||stage===e.stage||(stage==="warn"&&warnings(e).length)) &&
    (e.group+" "+e.type+" "+e.rows.map(r=>r.sku+" "+r.model).join(" ")).toLowerCase().includes(search.trim().toLowerCase()));
  const t=totals(rows);
  return `<div class="strip"><span>共 <b>${rows.length}</b> 场</span><span>已录 <b>${t.count}</b> 场</span><span>销量 <b>${num(t.qty)}</b></span><span>营收 <b>${money(t.income)}</b></span>
    ${year===2026&&t.count?`<span>GMA 首笔付款 <b>${money(t.firstPayment)}</b></span><span>实际收入 <b>${money(t.actualRev)}</b></span>`:""}
    ${rows.some(e=>warnings(e).length)?`<button class="flag" data-action="review">${icon('circle-alert',15)} ${rows.filter(e=>warnings(e).length).length} 场待核对</button>`:""}</div>
    ${eventTab==="list"?(rows.length?eventRows(rows):empty("当前筛选下没有活动")):timeline(rows)}`;
}
function timeline(rows){
  return [0,6].map(offset=>`<div class="half"><h3>${offset?"下":"上"}半年 <span class="subtle">${rows.filter(e=>e.month>offset&&e.month<=offset+6).length} 场</span></h3>
    <div class="calendar">${months.slice(offset,offset+6).map(m=>{
      const list=rows.filter(e=>e.month===m).reverse();
      return `<div class="calendarMonth"><div><b>${m}月</b> <small>${list.length} 场</small>${titleBtn('new:'+m,'新增'+m+'月活动','plus')}</div>
        ${list.map(e=>`<button class="showItem" data-action="event:${eventKey(e)}"><strong>${esc(e.group)} ${dates(e)}</strong><div>${channel(e.type)} ${badge(e.stage)}</div>
          ${e.rows.map(r=>`<span class="showSku">${esc(r.sku)}<small>${esc(r.warehouse)} ${money(r.promoPrice)}${actual(r)?' · '+num(r.qty)+' 件':''}</small></span>`).join("")}</button>`).join("")}</div>`;
    }).join("")}</div></div>`).join("");
}
function table(headers,rows){
  const body=rows.map(cells=>`<tr>${cells.map((cell,i)=>`<td data-label="${esc(headers[i])}">${cell}</td>`).join("")}</tr>`).join("");
  return `<div class="scroll"><table class="${headers.length>4?"responsive":""}"><thead><tr>${headers.map(t=>`<th>${t}</th>`).join("")}</tr></thead><tbody>${body}</tbody></table></div>`;
}
function productsPage(){
  return `<section class="panel"><div class="filters">${segmented("productTab",[["matrix","产品矩阵"],["rank","SKU 排名"],["pareto","销量 Pareto"]],productTab)}
    ${["rank","matrix"].includes(productTab)?`<label class="filterCheck"><input type="checkbox" id="behind" ${onlyBehind?"checked":""}>仅未达标</label>`:""}
    ${productTab==="rank"?`<select id="sort" aria-label="排序">${options([["qty","按销量"],["income","按营收"],["gap","按营收缺口"]],sort)}</select>`:""}
    ${productTab==="pareto"?"":`<label class="search">${icon("search",16)}<input id="skuSearch" aria-label="搜索 SKU" placeholder="搜索 SKU 或型号" value="${esc(skuSearch)}"></label>`}</div>
    <div id="productResult">${productResult()}</div></section>`;
}
function productResult(){
  if(productTab==="pareto") return pareto();
  const match=r=>(r.sku+" "+r.model).toLowerCase().includes(skuSearch.trim().toLowerCase());
  const skus=data.skus.filter(r=>match(r)&&(!onlyBehind||r.behind));
  if(!skus.length) return empty("当前筛选下没有匹配的 SKU");
  const skuBtn=r=>`<button class="link" data-action="sku:${data.skus.indexOf(r)}">${esc(r.sku)}${icon("pencil",14)}</button>`;
  const budget=dollars(moneySum(data.skus,"goal")-data.target),unitDiff=sum(data.skus,"q")-data.qtyTarget;
  const note=`<div class="strip">${skus.length} 个 SKU <span>销量 ${num(sum(skus,'qty'))} 件</span><span>营收 ${money(moneySum(skus,'income'))}</span>
    ${budget||unitDiff?`<span class="flag">SKU 目标合计减年度目标 &nbsp; ${money(budget)} / ${num(unitDiff,2)} 件</span>`:""}</div>`;
  if(productTab==="rank"){
    const sorted=skus.sort((a,b)=>sort==="gap"?(b.goal-b.income)-(a.goal-a.income):b[sort]-a[sort]);
    return note+table(["SKU","最新单价","销量","销量目标","销量完成","营收","营收目标","营收完成","营收缺口","销量缺口","2025 Total Income"],sorted.map(r=>[
      skuBtn(r),money(r.price),num(r.qty),num(r.q),pct(ratio(r.qty,r.q)),r.pending?"待补":money(r.income),money(r.goal),r.pending?"—":pct(ratio(r.income,r.goal)),r.pending?"—":money(Math.max(0,r.goal-r.income)),num(Math.max(0,r.q-r.qty)),money(r.baseline)
    ]));
  }
  const families=Array.from(by(skus,r=>r.family),([family,rows])=>({family,rows,qty:sum(rows,"qty"),q:sum(rows,"q"),goal:moneySum(rows,"goal"),income:moneySum(rows,"income")}));
  return note+families.sort((a,b)=>b.qty-a.qty).map(f=>{
    const prices=f.rows.map(r=>+r.price).filter(Boolean),lo=Math.min(...prices),hi=Math.max(...prices);
    const id=data.skus.indexOf(f.rows[0]),open=expanded.has(f.family);
    return `<div class="family"><button class="familyHead" data-action="expand:${id}" aria-expanded="${open}">
      <strong>${icon(open?"chevron-down":"chevron-right")}${esc(f.family)} <small>${f.rows.length} SKU</small></strong>
      <span><small>各 SKU 最新单价</small>${prices.length?money(lo)+(hi!==lo?" – "+money(hi):""):"—"}</span>
      <span><small>销量</small>${num(f.qty)}</span><span><small>营收</small>${money(f.income)}${f.rows.some(r=>r.pending)?" · 待补":""}</span>
      <span><small>销量完成</small>${pct(ratio(f.qty,f.q))}</span><span><small>营收完成</small>${pct(ratio(f.income,f.goal))}</span>
    </button>${open?table(["SKU","型号","最近活动","单价","成交均价","销量 / 目标","营收 / 目标","2025 销量","2025 Total Income"],f.rows.map(r=>[skuBtn(r),esc(r.model),esc(startOf(r.latest)),money(r.price),money(r.avg),num(r.qty)+" / "+num(r.q),(r.pending?"待补":money(r.income))+" / "+money(r.goal),num(r.qty25),money(r.baseline)])):""}</div>`;
  }).join("");
}
function pareto(){
  const rows=data.skus.filter(r=>r.qty>0);
  if(!rows.length)return empty("暂无销量");
  let n=0;
  const points=rows.map((r,i)=>({r,x:100*(i+.5)/rows.length,y:100-100*(n+=r.qty)/data.now.qty}));
  const cut=points.findIndex(p=>p.y<=20)+1;
  return `<div class="strip">前 ${cut} 个 SKU 累计贡献 ${pct(1-points[cut-1].y/100)} 的销量</div>
    <div class="scroll"><div class="pareto" style="min-width:${rows.length*92}px">
      <svg viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true"><path d="M0 20 H100" stroke="#ce8738" stroke-dasharray="4 3" vector-effect="non-scaling-stroke"/><polyline points="${points.map(p=>p.x+','+p.y).join(' ')}" stroke="#d48020" stroke-width="2.5" fill="none" vector-effect="non-scaling-stroke"/></svg>
      ${points.map(({r,y})=>`<button data-action="sku:${data.skus.indexOf(r)}"><span style="top:${y}%">${pct(1-y/100)}</span>
        <b>${num(r.qty)}</b><i style="height:${r.qty/rows[0].qty*140}px"></i><small>${esc(r.sku)}</small></button>`).join("")}</div></div>`;
}
function targetsPage(){
  const {target,qtyTarget,monthly,allocationGap,qtyGap}=data;
  return `<section class="panel"><div class="strip"><span>年度营收 <b>${money(target)}</b></span><span>年度销量 <b>${num(qtyTarget)}</b></span>
    <span class="${allocationGap||qtyGap?"flag":"positive"}">${allocationGap||qtyGap?`待分配（负值为超配） ${money(allocationGap)} / ${qtyGap} 件`:"月度合计与年度目标一致"}</span></div>
    ${table(["月份","2025 Total Income","营收目标","确认营收","营收达成","营收缺口","销量目标","已录销量","销量达成","实绩场次"],monthly.map(m=>[
      link("month:"+m.month,m.month+" 月"),money(m.old.income),money(m.goal),m.pending===m.count&&m.count?"待补":m.count?money(m.income):"未录入",
      `<b class="${warn(m.completion)}">${pct(m.completion)}</b>`,money(Math.max(0,m.goal-m.income)),num(m.q),m.count?num(m.qty):"—",
      `<b class="${warn(m.qtyCompletion)}">${pct(m.qtyCompletion)}</b>`,m.count
    ]))}
    <p class="footnote">已录月份完成率低于 80% 标红。无实绩月份保留目标，未录入的金额不作零成交判断。</p></section>`;
}


let stockYear=2026,stockTab="latest",stockFilter="all",stockSearch="";
const stockLabels={planned:"已排期",ready:"优先复核",review:"差异待核",running:"再次促销中",stale:"历史余量",clear:"已清完"};
const stockEvents=()=>stockYear===2026?data.events:data.previous;
const asOf=()=>state.source.asOf||SNAPSHOT.asOf;
const stockReport=()=>inventoryReport(stockEvents(),asOf());
const skuStockStatus=t=>!present(t.end)?"待核对，未计入":t.review?"差异待核":t.end===0?"已清完":stockLabels[t.lines.find(l=>l.end>0).status];
const warehouseBalances=t=>t.lines.map(l=>(l.r.warehouse||"未注明")+" · "+num(l.end)).join(" / ");
function stockPage(){
  const report=stockReport(), count=k=>report.latest.filter(t=>t.status===k).length;
  return metrics([
    ["SKU 剩余库存量",num(report.skuQty)+" 件",report.positiveSkus+" 个 SKU 有余量"+(report.flagged?" · 含待核":""),"clipboard-list","green","stockTab:sku"],
    ["近期余量",num(report.qty)+" 件",report.ready.length+" 条记录 · 90 天内","package","green","stockFilter:ready"],
    ["历史余量",num(sum(report.latest.filter(t=>t.status==="stale"),"end"))+" 件",count("stale")+" 条记录 · 超过 90 天","calendar-days","blue","stockFilter:stale"],
    ["差异待核",report.flagged+" 条","不计入近期余量","circle-alert","gold","stockFilter:review"],
    ["进行中",report.active.length+" 场",count("running")+" 条上场余量暂缓","calendar-check","purple","stockTab:active"]
  ])+`<section class="panel"><div class="filters">
    ${segmented("stockYear",[[2026,"2026"],[2025,"2025"]],stockYear)}
    ${segmented("stockTab",[["latest","待清清单"],["sku","SKU 余量"],["shows","逐场余量"],["active","进行中"]],stockTab)}
    ${stockTab==="latest"?`<select id="stockFilter" aria-label="库存状态">${options([["all","全部状态"],...Object.entries(stockLabels)],stockFilter)}</select>`:""}
    <label class="search">${icon("search",16)}<input id="stockSearch" type="search" placeholder="搜索 SKU、节目或组号" value="${esc(stockSearch)}" aria-label="搜索库存"></label>
  </div><div id="stockResult">${stockResult(report)}</div></section>`;
}
function stockResult(report){
  const match=(e,r)=>[r.sku,r.model,r.warehouse,e.type,e.group].join(" ").toLowerCase().includes(stockSearch.trim().toLowerCase());
  const show=e=>link("event:"+eventKey(e),esc(e.group||e.type)+" · "+dates(e));
  if(stockTab==="sku"){
    const list=report.skuBalances.filter(t=>t.lines.some(l=>match(l.e,l.r)));
    if(!list.length)return empty("没有匹配的 SKU");
    const review=sum(list.filter(t=>t.review&&t.end>0),"end"),negative=sum(list.filter(t=>t.end<0),"end"),missing=list.filter(t=>!present(t.end)).length;
    const hint=`<div class="strip"><b>${list.filter(t=>t.end>0).length} 个 SKU 有余量 · ${num(sum(list,"end"))} 件</b>
      ${review?`<span class="flag">其中 ${num(review)} 件待核对</span>`:""}
      ${negative?`<span class="flag">含账面负库存 ${num(negative)} 件，待核对</span>`:""}
      ${missing?`<span class="flag">另有 ${missing} 个 SKU 未计入</span>`:""}
      <span>按年内最近已结束场次合计各仓期末数，非实时可售库存。</span></div>`;
    return hint+table(["SKU","剩余库存量","最近场次","仓库 / 件数","状态"],list.map(t=>[
      `<b>${esc(t.sku)}</b>`,`<b class="balance">${num(t.end)}</b>`,t.shows.map(show).join("<br>"),
      esc(warehouseBalances(t)),`<span class="stockTag ${t.review?"review":t.lines.find(l=>l.end>0)?.status||"clear"}">${skuStockStatus(t)}</span>`
    ]));
  }
  if(stockTab==="latest"){
    const list=report.latest.filter(t=>(stockFilter==="all"||stockFilter===t.status)&&match(t.e,t.r));
    const hint=`<div class="strip">${list.length} 条 · 年内各 SKU 取最近结束的一场，按仓分列。期末数不等于实时可售库存，再促前请核实。</div>`;
    return hint+(list.length?table(["SKU / 仓库","最近场次","活动价","期初","售出","售罄率","期末剩余","状态","下一步"],list.map(t=>[
      `<b>${esc(t.r.sku)}</b> ${esc(t.r.warehouse)}`,show(t.e),money(t.r.promoPrice),num(t.begin),num(t.r.qty),
      pct(t.rate),`<b class="balance">${num(t.end)}</b>`,`<span class="stockTag ${t.status}">${stockLabels[t.status]}</span>`,
      t.status==="ready"&&stockYear===2026?link("repeat:"+report.latest.indexOf(t),"拟再促"):
        t.status==="review"?link("event:"+eventKey(t.e),t.delta?"差 "+num(t.delta)+" 件":"核对明细"):t.status==="running"?link("stockTab:active","查排期"):t.status==="planned"?link("nav:events","查排期"):link("event:"+eventKey(t.e),"明细")
    ])):empty("没有符合条件的库存记录"));
  }
  const active=stockTab==="active";
  const shows=(active?report.active:stockEvents().filter(e=>e.stage==="actual")).filter(e=>e.lines.some(r=>match(e,r)));
  if(!shows.length)return empty(active?"当前没有进行中的活动":"未找到已结束的活动");
  return `<div class="strip">${shows.length} 场 · ${active?"未结算，不预扣上场余量":"各场独立记录，跨场不累加。差额 = 期初 − 销量 − 期末"}</div>`+
    shows.map((e,i)=>{
      const rows=e.lines.map(r=>({...r,begin:r.beginInventory??r.inventory??null}));
      const start=completeSum(rows,"begin"),end=completeSum(rows,"endInventory");
      const detail=rows.map(r=>{
        const line=[esc(r.sku),esc(r.warehouse||"未注明"),money(r.promoPrice),num(r.begin)];
        if(active)return line;
        const diff=[r.begin,r.endInventory,r.qty].every(present)?r.begin-r.qty-r.endInventory:null;
        return [...line,num(r.qty),pct(ratio(r.qty,r.begin)),`<b>${num(r.endInventory)}</b>`,`<span class="${diff?"flag":""}">${num(diff)}</span>`];
      });
      return `<details class="stockShow" ${!i||active?"open":""}><summary>${icon("chevron-right",15)}
        <b>${esc(e.group)} ${dates(e)}</b> ${channel(e.type)}<span>${esc(e.models.join(" / "))}</span>
        <span>期初 ${num(start)}</span>${active?badge(e.stage):`<span>售出 ${num(e.qty)} · ${pct(ratio(e.qty,start))}</span><b class="balance">剩余 ${num(end)}</b>`}</summary>
        ${table(["SKU","仓库","单价","期初",...(active?[]:["销量","售罄率","期末","差额"])],detail)}
        ${link("event:"+eventKey(e),"查看活动")}</details>`;
    }).join("");
}
function repeatPromotion(idx){
  const t=stockReport().latest[idx];
  if(!t||t.status!=="ready")return;
  const r=t.r;
  editEvent(null,currentMonth(),{sku:r.sku,model:r.model,warehouse:r.warehouse,promoPrice:r.promoPrice,beginInventory:t.end,
    settlementNote:"参考 "+t.group+" 期末 "+t.end+" 件，再促前须复核可用量"});
}

let submitHandler=null,dirty=false;
function modal(title,content,submit=null,submitText="保存修改",wide=false,extra=""){
  const dlg=$("editor");
  submitHandler=submit;
  dirty=false;
  dlg.className=wide?"wide":"";
  dlg.innerHTML=`<form id="editForm"><div class="dialogHead"><h2 id="dt">${esc(title)}</h2>${titleBtn("close","关闭","x")}</div>
    <div class="body">${content}</div><div id="formError" role="alert"></div>
    <div class="dialogFoot">${extra}<span></span><button type="button" class="btn" data-action="close">${submit?"取消":"关闭"}</button>
    ${submit?`<button type="submit" class="btn primary">${icon("check")}${submitText}</button>`:""}</div></form>`;
  dlg.setAttribute("aria-labelledby","dt");
  dlg.querySelectorAll("[data-action]").forEach(b=>b.type="button");
  if (!dlg.open) dlg.showModal();
  $("editForm").onsubmit=ev=>{
    ev.preventDefault();
    if(!submitHandler) return;
    $("formError").textContent="";
    try {submitHandler(new FormData(ev.currentTarget));}
    catch(error){$("formError").textContent=error.message;}
  };
  $("editForm").oninput=()=>dirty=true;
}
function closeModal(){
  if(!dirty||confirm("放弃尚未保存的修改？")) $("editor").close();
}
function input(label,key,v,opt=""){
  const isNumber=!opt.includes('type=');
  return `<label class="field">${label}<input name="${key}" value="${esc(v)}" ${isNumber?`type="number" ${opt.includes("step=")?"":'step="0.01"'}`:""} ${opt}></label>`;
}
const readN=(fd,k)=>present(fd.get(k))?Number(fd.get(k)):null;
const errIf=(condition,message)=>{if(condition) throw Error(message)};
function showEvent(e){
  const sold=e.stage==="actual",old=e.year===2025,checks=warnings(e);
  const labels=["SKU","型号 / 仓库","单价","期初","期末","QTY",old?"2025 Total Income":"Total Income","First Payment","Second Payment","Actual Rev","返点率","退货假设"];
  const fields=r=>[esc(r.sku),esc([r.model,r.warehouse].filter(Boolean).join(" / ")),money(r.promoPrice),num(r.beginInventory??r.inventory),num(r.endInventory),num(r.qty),money(r.income),...paymentFields.map(k=>money(r[k])),pct(r.rebateRate),pct(r.assumedReturnsRatio)];
  if(old) labels.push("原始报价","原始 Rev","退货率","退货量（活动）");
  const body=`<div class="strip">${badge(e.stage)} ${esc(e.models.join(" / "))} · ${e.rows.length} SKU
      ${sold&&!old?`<span>达成率 ${pct(ratio(e.qty,completeSum(e.rows,"beginInventory")),2)}</span>`:""}</div>
    ${sold?`<div class="details">${[["销量",num(e.qty)],["营收",money(e.income)],[old?"首笔返点":"GMA 首笔付款",money(e.firstPayment)],["第二笔返点",money(e.secondPayment)],[old?"实际利润":"实际收入",money(e.actualRev)]].map(([l,v])=>`<span>${l}<b>${v==="—"?"待提供":v}</b></span>`).join("")}</div>`:""}
    ${checks.length?`<p class="notice">${esc(checks.join(" · "))}</p>`:""}
    ${table(labels,e.lines.map(r=>[...fields(r),...(old?[esc(r.priceText),money(r.grossRev),pct(r.originalReturnsRatio),num(r.originalReturnsAmount)]:[])]))}
    <p class="footnote">${esc(e.rows[0].settlementNote|| (old?"2025 年按活动总额计入，SKU 按原始 Rev 占比分摊。":sold?"SKU 营收与结算金额按明细销售额或单价 × 销量占比分摊，以场次汇总为准。":"计划活动未计入销售实绩。"))}</p>`;
  modal((e.group?e.group+" · ":"")+e.type+" · "+e.year+" 年 "+dates(e),body,null,"",true,
    `<button class="btn danger" data-action="delete:${eventKey(e)}">${icon("trash-2")}删除</button><button class="btn primary" data-action="edit:${eventKey(e)}">${icon("pencil")}编辑活动</button>`);
}
function lineEditor(r,id){
  const p="l"+id+"_";
  const f=(l,k,o="min=0")=>input(l,p+k,r[k],o);
  const full='min=0 step=1',text='type="text"';
  const paid=k=>input(({firstPayment:"First Payment",secondPayment:"Second Payment",actualRev:"Actual Rev"})[k],p+k,present(r[k])?dollars(r[k]):"",`placeholder="待提供" ${k==="actualRev"?"":"min=0"}`);
  return `<fieldset data-line="${id}"><div class="lineTop"><b>${esc(r.sku||"新增 SKU")}</b>${titleBtn("remove","移除此 SKU","trash-2")}</div>
    <div class="formgrid">${f("SKU","sku",text+' required list="knownSkus"')}${f("型号","model",text)}${f("仓库","warehouse",text)}
      ${f("活动单价","promoPrice")}${f("期初库存","beginInventory",full)}${f("期末库存","endInventory",full)}
      ${f("销量 QTY","qty",full)}${f("营收 Total Income","totalIncome")}
      <button class="btn calc" data-action="calc" type="button">按单价计算</button></div>
      <details><summary>返点与实际利润</summary><div class="formgrid">${paymentFields.map(paid).join("")}
      ${input("返点率 %",p+"rebateRate",present(r.rebateRate)?dollars(100*r.rebateRate):"","min=0 max=100")}
      ${input("退货假设 %",p+"assumedReturnsRatio",present(r.assumedReturnsRatio)?dollars(100*r.assumedReturnsRatio):"","min=0 max=100")}</div></details>
    </fieldset>`;
}
function editEvent(e,selectedMonth,draft){
  const y=e?.year || (view==="events"?year:view==="stock"?stockYear:2026), old=y===2025,grouped=old||e?.rows[0].sheetGroup;
  const start=e?.startDate || (draft&&new Date().getFullYear()===y?new Date().toLocaleDateString("sv-SE"):null) || `${y}-${String(selectedMonth||currentMonth()).padStart(2,'0')}-01`;
  const seed=e?.rows || [draft||{}];
  const oldFields=grouped?`<h3>${y} 活动汇总 · ${esc(e?.group)}</h3><div class="formgrid">
    ${input("确认营收 Total Income","groupTotalIncome",e?.income,"min=0")}
    ${paymentFields.map(k=>input(({firstPayment:"第一笔返点",secondPayment:"第二笔返点",actualRev:old?"实际利润":"实际收入"})[k],k,e?.[k],"step=any")).join("")}
    ${input(old?"实际退货率 %":"默认退货率 %","returns",present(e?.rows[0].originalReturnsRatio)?e.rows[0].originalReturnsRatio*100:"","min=0 max=100 step=any")}
    ${input("退货量","amount",e?.rows[0].originalReturnsAmount,"min=0 step=1")}</div>`:"";
  const oldLine=(r,id)=>`<fieldset data-line="${id}"><div class="lineTop"><b>${esc(r.sku||"新增 SKU")}</b>${titleBtn("remove","移除此 SKU","trash-2")}</div><div class="formgrid">
    ${[["SKU","sku",'type="text" required'],["型号","model",'type="text"'],["仓库","warehouse",'type="text"'],["活动单价","promoPrice"],["期初库存","beginInventory","min=0 step=1"],["期末库存","endInventory","step=1"],["销量","qty","min=0 step=1"],["SKU 原始销售额","totalIncome","min=0"]].map(([l,k,opt])=>input(l,"l"+id+"_"+k,r[k],opt)).join("")}
    <button class="btn calc" type="button" data-action="calc">按单价计算</button></div></fieldset>`;
  const editor=grouped?oldLine:lineEditor;
  const content=`<div class="formgrid">
    ${input("活动类型","type",e?.type||"GMA",'type="text" required list="knownTypes"')}
    <datalist id="knownTypes">${["GMA","VIEW","LIVE","Secret Sales"].map(s=>`<option value="${s}">`).join("")}</datalist>
    ${input("开始日期","start",start,`type="date" required min="${y}-01-01" max="${y}-12-31"`)}
    ${input("结束日期","end",e?.endDate,'type="date"')}
    ${old?"":`<label class="field">状态<select name="stage">${options(Object.entries(statusNames),e?.stage||"tentative")}</select></label>`}</div>
    ${oldFields}
    <datalist id="knownSkus">${data.skus.map(r=>`<option value="${esc(r.sku)}">`).join("")}</datalist>
    <div id="lines">${seed.map(editor).join("")}</div>
    <button type="button" class="btn" id="addLine">${icon("plus")}添加 SKU</button>
    ${old?"":input("结算备注","notes",seed[0]?.settlementNote,'type="text"')}`;
  modal((e?"编辑":"新增")+"活动 · "+y,content,fd=>{
    const type=fd.get("type").trim(),date=fd.get("start"),end=fd.get("end"),status=old?"actual":fd.get("stage");
    errIf(!type||end&&end<date,"请核对节目名称和起止日期");
    const next=copy(state),key="rows"+y;
    const remaining=state[key].filter(r=>!e||!e.rows.includes(r));
    const fields={year:y,month:+date.slice(5,7),type,startDate:date,endDate:end,stage:status,isActual:status==="actual",status:statusNames[status]};
    errIf(!e?.group&&remaining.some(r=>identity(r)===identity(fields)),"该节目和时间已有活动，请在原活动内修改 SKU");
    const ids=[...$("lines").querySelectorAll("fieldset")].map(el=>+el.dataset.line);
    const unique=new Set(), prefix="edit-"+Date.now();
    const rows=ids.map((id,i)=>{
      const original=seed[id]||{},p="l"+id+"_";
      const row={...original,...fields,id:original.id||prefix+"-"+i,sku:fd.get(p+"sku").trim().toUpperCase(),model:fd.get(p+"model").trim()};
      row.warehouse=fd.get(p+"warehouse")?.trim()||"";
      const slot=row.sku+"|"+row.warehouse;
      errIf(!row.sku||unique.has(slot),"请核对 SKU，同一仓库内不可重复");
      unique.add(slot);
      for(const k of ["promoPrice","qty","totalIncome","beginInventory","endInventory","inventory",...paymentFields]) {
        if(!fd.has(p+k)) continue;
        const v=readN(fd,p+k);
        row[k]=paymentFields.includes(k)&&present(original[k])&&v===dollars(original[k])?original[k]:v;
      }
      errIf(status==="actual"&&(!present(row.qty)||(!grouped&&!present(row.totalIncome))),"已录实绩必须填写每个 SKU 的销量和营收");
      errIf(status!=="actual"&&(row.qty||row.totalIncome||paymentFields.some(k=>row[k])),"有销售或结算数据，请选择「已录实绩」或清空金额和销量");
      row.grossRev=row.totalIncome;
      row.effectivePromoPrice=row.promoPrice;
      if(grouped) {
        row.sheetGroup=true;
        row.groupId=e?.rows[0].groupId||prefix;
        row.date=date;
        row.isGroupStart=i===0;
        row.settlementNote=fd.get("notes");
        row.originalReturnsRatio=present(fd.get("returns"))?+fd.get("returns")/100:null;
        if(!old){row.rebateRate=.25;row.assumedReturnsRatio=row.originalReturnsRatio;}
        row.originalReturnsAmount=readN(fd,"amount");
      }else{
        row.netRev=row.actualRev;
        row.settlementNote=fd.get("notes");
        for(const k of ["rebateRate","assumedReturnsRatio"]) row[k]=present(fd.get(p+k))?+fd.get(p+k)/100:null;
      }
      return row;
    });
    if(grouped){
      const groupTotal=readN(fd,"groupTotalIncome");
      errIf(!e&&old&&!present(groupTotal),"请填写场次确认营收");
      errIf(status!=="actual"&&groupTotal,"进行中或排期不计入实绩");
      for(const row of rows) {row.groupTotalIncome=groupTotal;row.totalQty=sum(rows,"qty");}
      for(const k of paymentFields) {
        const group=readN(fd,k), parts=allocate(group,rows.map(r=>r.totalIncome));
        rows.forEach((r,i)=>{r["original"+k[0].toUpperCase()+k.slice(1)]=group;r[k]=group==null?null:parts[i];r.netRev=r.actualRev;});
      }
    }
    next[key]=[...remaining,...rows];
    stage="all";search="";month=0;
    commit(next);
  },"保存活动",true);
  let count=seed.length;
  $("addLine").onclick=()=>{
    $("lines").insertAdjacentHTML("beforeend",editor({},count++));
    const last=$("lines").lastElementChild;
    last.querySelectorAll('button').forEach(b=>b.type="button");
    last.querySelector("input").focus();
    dirty=true;
  };
}
function editSku(i){
  const r=data.skus[i];
  modal(r.sku,`<h3>2026 双目标</h3><div class="formgrid two">
    ${input("销量目标","qty",state.skuTargets[r.sku],`step=1 min=0 placeholder="自动 · ${num(r.q)}"`)}
    ${input("营收目标","income",state.skuIncomeTargets[r.sku],`min=0 placeholder="自动 · ${money(r.goal)}"`)}</div>
    <p class="footnote">留空按 2025 基数和年度增幅分配。单独调整不改变年度总目标。</p>
    <h3>历史成交</h3>${table(["日期","单价","销量","Total Income"],r.lines.filter(actual).sort((a,b)=>b.year-a.year||dateOrder(a,b)).map(l=>[esc(startOf(l)),money(l.promoPrice),num(l.qty),money(l.income)]))}`,fd=>{
    const next=copy(state);
    for(const [key,f] of [["skuTargets","qty"],["skuIncomeTargets","income"]]){
      if(fd.get(f)==="")delete next[key][r.sku];else next[key][r.sku]=+fd.get(f);
    }
    commit(next);
  },"保存目标");
}
function editGoals(){
  const changed=fd=>{
    const next=copy(state);
    next.targetGrowth=+fd.get("growth")/100;
    for(const m of months){
      const entry=next.monthly[m]||={};
      entry.manual=present(fd.get("goal"+m));
      entry.expectation=readN(fd,"goal"+m);
      entry.qtyTarget=readN(fd,"q"+m);
    }
    return next;
  };
  modal("调整年度与月度目标",`<div class="formgrid two">${input("年度增长率 %","growth",dollars(state.targetGrowth*100),"required min=-100")}<button type="button" id="average" class="btn calc">恢复平均分配</button></div><p class="footnote">留空月份默认取年度目标的 1/12，单独调整某月后显示合计差额。</p>
    <div id="goalCheck" class="strip"></div>
    ${table(["月份","营收目标","销量目标"],months.map(m=>[m+"月",input("","goal"+m,state.monthly[m]?.manual?state.monthly[m].expectation:null,`min=0 aria-label="${m}月营收目标"`),input("","q"+m,state.monthly[m]?.qtyTarget,`min=0 step=1 aria-label="${m}月销量目标"`)]))}`,fd=>commit(changed(fd)),"保存目标");
  const form=$("editForm");
  const preview=()=>{
    const d=summarize(changed(new FormData(form)));
    const amounts=equalParts(d.target,100),units=equalParts(d.qtyTarget,1);
    months.forEach(m=>{ form.elements['goal'+m].placeholder=money(amounts[m-1]);form.elements["q"+m].placeholder=num(units[m-1]); });
    $("goalCheck").innerHTML=`<b>${money(d.target)} / ${num(d.qtyTarget)} 件</b><span class="${d.allocationGap||d.qtyGap?"flag":"positive"}">${d.allocationGap||d.qtyGap?"待分配 "+money(d.allocationGap)+" / "+d.qtyGap+" 件":"已分配一致"}</span>`;
  };
  form.addEventListener("input",preview);
  $("average").onclick=()=>{months.forEach(m=>{form.elements['goal'+m].value="";form.elements["q"+m].value="";});dirty=true;preview();};
  preview();
}

function backup(){
  const url=URL.createObjectURL(new Blob([JSON.stringify(state,null,2)],{type:"application/json"}));
  const a=document.createElement("a");
  a.href=url;a.download="GMA-备份-"+new Date().toISOString().slice(0,10)+".json";a.click();
  setTimeout(()=>URL.revokeObjectURL(url),2000);
}
function manage(){
  modal("数据管理",`<div class="manage">
    <button data-action="sheet">${icon("database")}同步 Google 表格<span>仅本机</span></button>
    <button data-action="forget">${icon("rotate-ccw")}解除本机表格绑定</button>
    <button data-action="excel">${icon("file-spreadsheet")}导出 Excel 报表<span>.xlsx</span></button>
    <button data-action="backup">${icon("download")}下载本机备份<span>.json</span></button>
    <button data-action="import">${icon("upload")}从备份恢复<span>.json</span></button>
    <button data-action="reset" class="danger">${icon("rotate-ccw")}载入网站快照（保留目标）</button>
    </div><p class="footnote">修改仅保存在当前浏览器，恢复前可下载完整备份。当前数据 ${esc(asOf())} · 网站快照 ${esc(SNAPSHOT.asOf)}。</p>`);
}
async function excel(){
  const sheets=[],columns=[],workbook=[];
  const sheet=(name,headers,rows)=>{
    sheets.push(name);
    columns.push(headers.map((h,i)=>({width:Math.min(52,Math.max(15,h.length+7,...rows.map(row=>String(row[i]??"").length+3)))})));
    const head=headers.map(h=>({value:h,fontWeight:"bold",color:"#FFFFFF",backgroundColor:"#11695C",height:24}));
    workbook.push([head,...rows.map(row=>row.map((v,i)=>{
      if(!present(v))return null;
      const h=headers[i];
      if(typeof v!=="number")return {value:String(v),type:String};
      const format=/率|占比/.test(h)?"0.00%":h==="年份"?"0":/Qty|QTY|库存|销量|月份|场次|件数|退货量|调入/.test(h)?"#,##0":'"$"#,##0.00';
      return {value:v,type:Number,format};
    }))]);
  };
  const finance=["First Payment","Second Payment","Actual Rev"];
  const acts=[...data.previous,...data.events];
  sheet("年度概览",["年度","实绩场次","销量","Total Income","营收目标","销量目标","营收完成率","销量完成率"],[
    ["2025",data.base.count,data.base.qty,data.base.income],["2026",data.now.count,data.now.qty,data.now.income,data.target,data.qtyTarget,ratio(data.now.income,data.target),ratio(data.now.qty,data.qtyTarget)]]);
  sheet("月度目标",["月份","2025 Total Income","营收目标","已录营收","营收完成率","营收缺口","销量目标","已录销量","销量完成率","实绩场次","计划场次",...finance],
    data.monthly.map(m=>[m.month,m.old.income,m.goal,m.count>m.pending?m.income:null,m.completion,Math.max(0,dollars(m.goal-m.income)),m.q,m.count?m.qty:null,m.qtyCompletion,m.count,m.plans,...paymentFields.map(k=>m[k])]));
  sheet("活动汇总",["年份","月份","节目","开始","结束","状态","产品","销量","Total Income",...finance,"待核对","备注","组号","待确认估算"],acts.map(e=>[e.year,e.month,e.type,e.startDate,e.endDate,statusNames[e.stage],e.models.join(" / "),e.stage==="actual"?e.qty:null,e.stage==="actual"?e.income:null,...paymentFields.map(k=>e[k]),warnings(e).join(" / "),e.rows[0].settlementNote,e.group,e.stage==="actual"&&e.income==null?e.estimate:null]));
  for(const y of [2025,2026]){
    sheet(y+" Data",["年份","月份","节目","开始","结束","状态","SKU","Model","Promo Price","期初库存","期末库存","QTY",y===2025?"2025 Total Income":"Total Income",...finance,"返点率","退货假设率","退货率","活动退货量（首行）","原始报价","原始 Rev","备注","付款状态","报告时区","数据截至","测试单件数","组号","仓库"],
      acts.filter(e=>e.year===y).flatMap(e=>e.lines.map((r,i)=>[y,e.month,e.type,e.startDate,e.endDate,statusNames[e.stage],r.sku,r.model,r.promoPrice,r.beginInventory??r.inventory,r.endInventory,actual(r)?r.qty:null,r.income,...paymentFields.map(k=>actual(r)?r[k]:null),r.rebateRate,r.assumedReturnsRatio,y===2025?r.originalReturnsRatio:null,i?null:r.originalReturnsAmount,r.priceText,r.grossRev,r.settlementNote,r.paymentStatus,r.reportTimezone,r.dataAsOf,r.testOrders,e.group,r.warehouse])));
  }
  let total=0;
  sheet("SKU 排名",["系列","SKU","型号","最新单价","2025 销量","2025 Total Income","销量","销量目标","销量完成率","累计销量占比","营收","营收目标","营收完成率","营收缺口"],data.skus.map(r=>[r.family,r.sku,r.model,r.price,r.qty25,r.baseline,r.qty,r.q,ratio(r.qty,r.q),ratio(total+=r.qty,data.now.qty),r.pending&&!r.income?null:r.income,r.goal,r.pending?null:ratio(r.income,r.goal),r.pending?null:Math.max(0,dollars(r.goal-r.income))]));
  sheet("产品矩阵",["系列","销量","销量目标","营收","营收目标","2025 Total Income"],Array.from(by(data.skus,r=>r.family),([f,rs])=>[f,sum(rs,"qty"),sum(rs,"q"),moneySum(rs,"income"),moneySum(rs,"goal"),moneySum(rs,"baseline")]));
  sheet("活动类型",["节目","实绩场次","销量","营收"],data.types.map(t=>[t.type,t.count,t.qty,t.income]));
  const stock=inventoryReport(data.events,asOf());
  sheet("SKU 剩余库存量",["年份","SKU","剩余库存量","最近组号","最近结束日期","仓库 / 件数","状态"],
    [inventoryReport(data.previous,asOf()),stock].flatMap(report=>report.skuBalances.map(t=>[
      t.shows[0].year,t.sku,t.end,t.shows.map(e=>e.group||e.type).join(" / "),t.lines[0].date,warehouseBalances(t),skuStockStatus(t)
    ])));
  sheet("待清清单",["SKU","仓库","组号","最近场次","促销价","期初库存","销量","期末库存","售罄率","库存差额","状态"],
    stock.latest.map(t=>[t.r.sku,t.r.warehouse,t.group,t.date,t.r.promoPrice,t.begin,t.r.qty,t.end,t.rate,t.delta,stockLabels[t.status]]));
  sheet("逐场余量",["年份","组号","类型","开始","结束","SKU","仓库","促销价","期初库存","销量","期末库存","售罄率","库存差额"],
    inventoryReport(acts,asOf()).history.map(t=>[t.e.year,t.group,t.e.type,t.e.startDate,t.e.endDate,t.r.sku,t.r.warehouse,t.r.promoPrice,t.begin,t.r.qty,t.end,t.rate,t.delta]));
  try {
    await writeXlsxFile(workbook,{sheets,columns,fileName:"GMA_2026_销售看板.xlsx",stickyRowsCount:1});
    toast("Excel 报表已生成");
  }catch(error){console.error(error);toast("导出失败，请检查浏览器下载设置");}
}
function go(next){
  view=next;
  if(location.protocol!=="file:")history.replaceState(null,"",location.pathname+location.search+(view==="stock"?"#stock":""));
  render();
  window.scrollTo(0,0);
}
function clearFilters(){
  month=0;year=2026;stage="all";search="";eventTab="list";
}
function clearSkus(){
  skuSearch="";onlyBehind=false;sort="qty";
}
document.addEventListener("click",ev=>{
  const button=ev.target.closest("button[data-action]");
  if(!button)return;
  const [action,v]=button.dataset.action.split(":");
  const e=[...data.events,...data.previous].find(t=>eventKey(t)===v);
  switch(action){
    case "nav":
      stockSearch="";stockFilter="all";stockYear=2026;stockTab="latest";clearFilters(); clearSkus(); productTab="matrix";go(v);break;
    case "close":closeModal();break;
    case "undo": if(undo)commit(undo,"已撤销上次修改",false);break;
    case "manage":manage();break;
    case "backup":backup();break;
    case "import":$("importFile").click();break;
    case "excel":excel();break;
    case "reset":if(confirm("恢复发布版数据并替换本机修改？可撤销一次。"))commit(withGoals(INITIAL_STATE,state),"已恢复发布版");break;
    case "chart":chart=v;if(chart==="water")metric="income";render();break;
    case "metric":metric=v;render();break;
    case "month":case "actuals":case "history":case "type":
      clearFilters();
      if(action==="month")month=+v;
      if(action==="history")year=2025;
      if(action==="actuals"||action==="type")stage="actual";
      if(action==="type")search=data.types[v].type;
      go("events");break;
    case "ranking":clearSkus();productTab="rank";go("products");break;
    case "year":year=+v;stage="all";render();break;
    case "eventTab":eventTab=v;month=0;render();break;
    case "clear":month=0;stage="all";search="";render();break;
    case "review":stage="warn";render();break;
    case "event":showEvent(e);break;
    case "new":editEvent(null,+v||month);break;
    case "edit":editEvent(e);break;
    case "delete":{
      if(!confirm("删除 "+e.type+" "+(e.startDate||e.month+"月")+" 的 "+e.rows.length+" 个 SKU？"))return;
      const key="rows"+e.year;
      commit({...state,[key]:state[key].filter(r=>!e.rows.includes(r))},"已删除活动，可撤销");break;
    }
    case "remove":{
      if($("lines").children.length===1){$("formError").textContent="每场至少保留一个 SKU";return;}
      button.closest("fieldset").remove();dirty=true;break;
    }
    case "calc":{
      const p="l"+button.closest("fieldset").dataset.line+"_";
      const f=$("editForm").elements;
      if(!present(f[p+"qty"].value)||!present(f[p+"promoPrice"].value)){$("formError").textContent="请先填写销量和活动单价";return;}
      f[p+"totalIncome"].value=dollars(f[p+"qty"].value*f[p+"promoPrice"].value);
      $("formError").textContent="";dirty=true;break;
    }
    case "productTab":productTab=v;clearSkus();render();break;
    case "expand":{
      const f=data.skus[v].family;
      if(expanded.has(f))expanded.delete(f);else expanded.add(f);
      $("productResult").innerHTML=productResult();break;
    }
    case "stockYear":stockYear=+v;stockSearch="";stockFilter="all";render();break;
    case "stockTab":stockTab=v;stockFilter="all";stockSearch="";render();break;
    case "stockFilter":stockTab="latest";stockFilter=v;stockSearch="";render();break;
    case "repeat":repeatPromotion(+v);break;
    case "sheet":sheetDialog();break;
    case "forget":localStorage.removeItem(SOURCE_KEY);manage();toast("本机已解除绑定");break;
    case "sku":editSku(+v);break;
    case "goals":editGoals();break;
  }
});
document.addEventListener("input",ev=>{
  const el=ev.target;
  if(el.id==="stockSearch"){stockSearch=el.value;$("stockResult").innerHTML=stockResult(stockReport());}
  if(el.id==="search"){search=el.value;$("eventResult").innerHTML=filteredEvents(year===2025?data.previous:data.events);}
  if(el.id==="skuSearch"){skuSearch=el.value;$("productResult").innerHTML=productResult();}
});
document.addEventListener("change",async ev=>{
  const el=ev.target;
  if(el.id==="stockFilter"){stockFilter=el.value;render();}
  if(el.id==="stage"){stage=el.value;render();}
  if(el.id==="month"){month=+el.value;render();}
  if(el.id==="sort"){sort=el.value;render();}
  if(el.id==="behind"){onlyBehind=el.checked;render();}
  if(el.id==="importFile"&&el.files[0]) {
    try{
      const raw=normalizeState(JSON.parse(await el.files[0].text()));
      const legacy=raw.source.kind!=="sheets";
      const imported=legacy?withGoals(state,raw):raw;
      const preview=summarize(imported);
      if(confirm(legacy?"旧版备份仅恢复目标，活动与库存保持当前数据。确认恢复？":`恢复这份备份？2026 年已录 ${preview.now.count} 场、${num(preview.now.qty)} 件、${money(preview.now.income)}，将替换当前浏览器数据。`))commit(imported,"备份已恢复");
    }catch{ $("formError").textContent="无法读取备份，请选择有效的 GMA JSON 文件"; }
    el.value="";
  }
});
$("editor").addEventListener("cancel",ev=>{ev.preventDefault();closeModal();});
render();
