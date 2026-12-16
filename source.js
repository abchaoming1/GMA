"use strict";
const commonHeaders=["年份","月份","类型","组号","活动日期","结束日期","进度","型号 / 组合"];
const detailHeaders=[...commonHeaders,"耳机 SKU","零售价","促销价","库存 / 期初","期末库存","销量","SKU 销售额","仓库"];
const showHeaders=[...commonHeaders,"总销量","总销售额","实际收入","达成率","GMA 首笔付款","退货率","退货数量","GMA 第二笔付款"];
const stages={"已结束":"actual","已定":"confirmed","暂定":"tentative","进行中":"running","计划中":"tentative","未开始":"confirmed"};
function sheetState({details,shows,asOf}){
  function check(ok,msg){if(!ok)throw Error(msg)}
  function number(cell,whole=false,signed=false){
    if(!present(cell))return null;
    const str=String(cell).trim().replace(/[$,]/g,"");
    const n=str.endsWith("%") ? Number(str.slice(0,-1))/100 : Number(str);
    check(str && Number.isFinite(n)&&(!whole||Number.isSafeInteger(n)&&(signed||n>=0)),"原表数值无效，请核对 "+cell);
    return n;
  }
  function date(v,y){
    if(!v)return "";
    // The year column is authoritative: historic rows use dates formatted as MM-DD.
    const parts=String(v).match(/^(?:\d{4}[-/])?(\d{1,2})[-/](\d{1,2})$/);
    check(parts,"日期格式有误 "+v);
    const iso=y+"-"+parts[1].padStart(2,"0")+"-"+parts[2].padStart(2,"0");
    check(!isNaN(Date.parse(iso))&&new Date(iso).toISOString().startsWith(iso),"无效日期 "+v);
    return iso;
  }
  function groups(grid,headers){
    check(grid.length>1&&headers.every((h,i)=>grid[0][i]===h),"原表缺行或列名有变，请检查促销明细和场次汇总");
    return by(grid.slice(1),row=>{
      check([2025,2026].includes(+row[0])&&row[2]&&row[3],"请补齐年份、节目和组号");
      return row[0]+":"+row[3];
    });
  }
  const detail=groups(details,detailHeaders),summary=groups(shows,showHeaders);
  check(detail.size===summary.size,"明细与场次组数不同，请检查组号");
  const s={source:{file:"GMA Sales Data",asOf,kind:"sheets"},rows2025:[],rows2026:[],monthly:{},skuTargets:{},skuIncomeTargets:{},targetGrowth:.5};
  for(const [key,lines] of detail){
    check(summary.get(key)?.length===1,key+" 缺少场次汇总或组号重复");
    const g=summary.get(key)[0],year=+g[0],startDate=date(g[4],year),month=+startDate.slice(5,7);
    const end=g[5]||lines[0][5];
    let endDate=date(end,year);
    if(month===12&&endDate&&endDate<startDate)endDate=date(end,year+1);
    const status=g[6]||lines[0][6],stage=stages[status];
    check(Object.hasOwn(stages,status)&&month&&parseInt(g[1])===month&&(!endDate||endDate>=startDate),key+" 进度或日期有误");
    const seen=new Set();
    lines.forEach((r,i)=>{
      const sku=String(r[8]||"").trim().toUpperCase(),warehouse=String(r[15]||"").trim();
      check(r[2]===g[2]&&date(r[4],year)===startDate&&parseInt(r[1])===month&&(!r[6]||r[6]===status)&&(!r[5]||date(r[5],year)===endDate),key+" 的日期、进度或节目不一致");
      check(sku&&!seen.has(sku+"|"+warehouse),key+" 缺少 SKU 或同仓重复 "+sku);
      seen.add(sku+"|"+warehouse);
      const qty=number(r[13],true),promoPrice=number(r[10]),grossRev=number(r[14]);
      check(stage!=="actual"||qty!==null,key+" 已结束但缺少 SKU 销量");
      s["rows"+year].push({
        id:key+":"+i,year,month,type:g[2],groupId:g[3],sheetGroup:true,isGroupStart:i===0,startDate,endDate,stage,status,
        sku,model:r[7],warehouse,price:number(r[9]),promoPrice,priceText:r[9],beginInventory:number(r[11],true),
        endInventory:number(r[12],true,true),qty,grossRev,totalIncome:grossRev,
        rebateRate:year===2026?.25:null,assumedReturnsRatio:year===2026?number(g[13]):null,
        totalQty:number(g[8],true),groupTotalIncome:number(g[9]),originalFirstPayment:number(g[12]),
        originalSecondPayment:number(g[15]),originalActualRev:number(g[10]),originalReturnsRatio:number(g[13]),
        originalReturnsAmount:number(g[14],true)
      });
    });
  }
  return s;
}

async function readGoogleSheet(key){
  async function tab(gid){
    const response=await fetch(`https://docs.google.com/spreadsheets/d/${key}/export?format=csv&gid=${gid}`,
      {cache:"no-store",credentials:"omit",referrerPolicy:"no-referrer",signal:AbortSignal.timeout(20000)});
    if(!response.ok)throw Error("无法读取原表，请检查查看权限");
    const csv=await response.text();
    const parsed=Papa.parse(csv,{delimiter:",",skipEmptyLines:"greedy"});
    if(parsed.errors.length||!parsed.data.length)throw Error("工作表读取失败");
    return parsed.data;
  }
  const [rows,shows]=await Promise.all([tab(0),tab(1286215150)]);
  if(rows[0][16]!=="仓库 / 备注")throw Error("明细仓库列有变化，请检查原表");
  const details=rows.map((r,i)=>[...r.slice(0,15),i?(/^[\w\u4e00-\u9fff -]{1,24}仓$/.test(r[16])?r[16]:""):"仓库"]);
  return sheetState({details,shows,asOf:new Date().toLocaleDateString("sv-SE",{timeZone:"Asia/Shanghai"})});
}
