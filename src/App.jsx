import { useState, useRef, useEffect, useMemo, useCallback } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, PieChart, Pie, Legend } from "recharts";
import { TrendingUp, AlertTriangle, DollarSign, ShoppingBag, Wallet, Package, Lightbulb, ChevronDown, ChevronUp, Send, Loader2, LayoutDashboard, Table2, MessageCircle, Settings, Lock, Plus, X, Upload, Trash2, Check, ArrowUpRight, ArrowDownRight, Zap, BarChart3, Brain, Globe, FileSpreadsheet, Shield, MapPin, ChevronLeft, ChevronRight, ArrowUp, ArrowDown, MoreVertical, Palette } from "lucide-react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

/* ════════════════════════════════════════════
   DESIGN TOKENS & HELPERS
   ════════════════════════════════════════════ */
const C = {
  brand:"#2563EB",brandLight:"#EFF6FF",brandDark:"#1E40AF",
  success:"#16A34A",successLight:"#F0FDF4",
  warn:"#D97706",warnLight:"#FFFBEB",
  danger:"#DC2626",dangerLight:"#FEF2F2",
  dark:"#0F172A",mid:"#475569",light:"#94A3B8",
  faint:"#F1F5F9",white:"#FFFFFF",bg:"#F8FAFC",
  purple:"#7C3AED",purpleLight:"#F5F3FF",
  computed:"#F0F9FF",
};
const PIE_C=["#2563EB","#7C3AED","#0891B2","#059669","#D97706","#DC2626"];
const CELL_BG=[null,"#FEE2E2","#FEF3C7","#D1FAE5","#DBEAFE","#E9D5FF","#FECDD3","#F1F5F9"];
const fmt=n=>"₱"+Math.abs(n).toLocaleString("en-PH",{maximumFractionDigits:0});
const fmtK=n=>"₱"+(Math.abs(n)/1000).toFixed(1)+"K";
const fmtCur=n=>"₱"+n.toLocaleString("en-PH",{minimumFractionDigits:2,maximumFractionDigits:2});
const pct=(a,b)=>b===0?"0.0":((a/b)*100).toFixed(1);
const delt=(c,p)=>p===0?0:(((c-p)/p)*100).toFixed(1);
const makeId=()=>Math.random().toString(36).slice(2,8);
const num=v=>{const n=parseFloat(String(v).replace(/[₱,\s]/g,""));return isNaN(n)?0:n;};

/* ════════════════════════════════════════════
   AGGREGATION ENGINE — Spreadsheet → Dashboard
   ════════════════════════════════════════════ */
const MONTH_NAMES=["January","February","March","April","May","June","July","August","September","October","November","December"];
const MONTH_SHORT=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

function parseMonthKey(dateStr) {
  if(!dateStr) return null;
  const s = String(dateStr).trim();
  // "June 2026" / "Jun 2026"
  for(let i=0;i<12;i++){
    if(s.toLowerCase().startsWith(MONTH_NAMES[i].toLowerCase().slice(0,3))){
      const yr=s.match(/\d{4}/);
      return {key:`${yr?yr[0]:"2026"}-${String(i+1).padStart(2,"0")}`,month:i,year:parseInt(yr?yr[0]:"2026")};
    }
  }
  // "6/2" "6/2/2026" "06/02/2026"
  const slash=s.match(/^(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?$/);
  if(slash){
    const m=parseInt(slash[1])-1;
    const yr=slash[3]?parseInt(slash[3]<100?`20${slash[3]}`:slash[3]):2026;
    if(m>=0&&m<12) return {key:`${yr}-${String(m+1).padStart(2,"0")}`,month:m,year:yr};
  }
  // "2026-06-02"
  const iso=s.match(/^(\d{4})-(\d{2})/);
  if(iso) return {key:`${iso[1]}-${iso[2]}`,month:parseInt(iso[2])-1,year:parseInt(iso[1])};
  return null;
}

function findCol(cols, ...names) {
  const lower = cols.map(c=>c.toLowerCase().trim());
  for(const n of names){
    const idx = lower.findIndex(c=>c.includes(n.toLowerCase()));
    if(idx>=0) return idx;
  }
  return -1;
}

function aggregateSheets(sheets) {
  const periods = {};
  const addPeriod = (key,parsed) => {
    if(!periods[key]) periods[key]={
      key, label:`${MONTH_NAMES[parsed.month]} ${parsed.year}`, short:MONTH_SHORT[parsed.month], year:parsed.year, month:parsed.month,
      gross:0,refunds:0,totalFees:0,settlement:0,orders:0,adSpend:0,tax:0,
      exp:{labor:0,ingredients:0,packaging:0,equipment:0,supplies:0,other:0},
    };
    return periods[key];
  };

  // Revenue sheets
  sheets.filter(s=>s.type==="revenue").forEach(sheet=>{
    const ci={
      date:findCol(sheet.cols,"date","period","month"),
      gross:findCol(sheet.cols,"gross","revenue","sales"),
      refunds:findCol(sheet.cols,"refund","return"),
      fees:findCol(sheet.cols,"fee","commission","platform"),
      settlement:findCol(sheet.cols,"settlement","payout","net"),
      orders:findCol(sheet.cols,"order"),
      adSpend:findCol(sheet.cols,"ad","spend"),
      tax:findCol(sheet.cols,"tax","withhold"),
    };
    sheet.rows.forEach(row=>{
      const dateVal = ci.date>=0 ? row.cells[ci.date] : null;
      const parsed = parseMonthKey(dateVal);
      if(!parsed) return;
      const p = addPeriod(parsed.key, parsed);
      if(ci.gross>=0) p.gross += num(row.cells[ci.gross]);
      if(ci.refunds>=0) p.refunds += num(row.cells[ci.refunds]);
      if(ci.fees>=0) p.totalFees += num(row.cells[ci.fees]);
      if(ci.settlement>=0) p.settlement += num(row.cells[ci.settlement]);
      if(ci.orders>=0) p.orders += num(row.cells[ci.orders]);
      if(ci.adSpend>=0) p.adSpend += num(row.cells[ci.adSpend]);
      if(ci.tax>=0) p.tax += num(row.cells[ci.tax]);
    });
  });

  // Expense sheets
  const catMap = {"labor":"labor","salary":"labor","wages":"labor","ingredients":"ingredients","materials":"ingredients","raw":"ingredients","cogs":"ingredients","packaging":"packaging","packing":"packaging","equipment":"equipment","capex":"equipment","supplies":"supplies","office":"supplies","misc":"supplies"};
  sheets.filter(s=>s.type==="expense").forEach(sheet=>{
    const ci={
      date:findCol(sheet.cols,"date"),
      category:findCol(sheet.cols,"category","type"),
      total:findCol(sheet.cols,"total","amount","cost"),
    };
    sheet.rows.forEach(row=>{
      const dateVal = ci.date>=0 ? row.cells[ci.date] : null;
      const parsed = parseMonthKey(dateVal);
      if(!parsed) return;
      const p = addPeriod(parsed.key, parsed);
      const catRaw = ci.category>=0 ? String(row.cells[ci.category]).toLowerCase().trim() : "other";
      const catKey = Object.entries(catMap).find(([k])=>catRaw.includes(k))?.[1] || "other";
      const amount = ci.total>=0 ? num(row.cells[ci.total]) : 0;
      p.exp[catKey] = (p.exp[catKey]||0) + amount;
    });
  });

  // Calculate derived fields for each period
  Object.values(periods).forEach(p=>{
    p.netRev = p.gross - p.refunds;
    p.adj = p.adSpend + p.tax;
    if(p.settlement===0 && p.gross>0) p.settlement = p.gross - p.refunds - p.totalFees - p.adj;
    p.totalExp = Object.values(p.exp).reduce((a,b)=>a+b,0);
    p.recurExp = p.totalExp - (p.exp.equipment||0);
    p.profit = p.settlement - p.totalExp;
    p.recurProfit = p.settlement - p.recurExp;
    p.margin = pct(p.profit, p.gross);
    p.feeRate = pct(p.totalFees, p.netRev);
    p.refundRate = pct(p.refunds, p.gross);
    p.cogsRate = pct((p.exp.ingredients||0)+(p.exp.packaging||0), p.netRev);
    p.aov = p.orders>0 ? Math.round(p.gross/p.orders) : 0;
    p.profitPerOrder = p.orders>0 ? Math.round(p.profit/p.orders) : 0;
    // Fee breakdown placeholder (single line since we only have total)
    p.fees = {total:p.totalFees};
  });

  // Build YTD
  const keys = Object.keys(periods).sort();
  if(keys.length>0){
    const years = [...new Set(Object.values(periods).map(p=>p.year))];
    years.forEach(yr=>{
      const yPeriods = keys.filter(k=>periods[k].year===yr);
      if(yPeriods.length>1){
        const ytd = {key:`${yr}-ytd`,label:`${yr} Year to Date`,short:"YTD",year:yr,month:-1,
          gross:0,refunds:0,totalFees:0,settlement:0,orders:0,adSpend:0,tax:0,netRev:0,adj:0,
          exp:{labor:0,ingredients:0,packaging:0,equipment:0,supplies:0,other:0},fees:{total:0}};
        yPeriods.forEach(k=>{
          const p=periods[k];
          ytd.gross+=p.gross;ytd.refunds+=p.refunds;ytd.totalFees+=p.totalFees;ytd.settlement+=p.settlement;
          ytd.orders+=p.orders;ytd.adSpend+=p.adSpend;ytd.tax+=p.tax;ytd.netRev+=p.netRev;ytd.adj+=p.adj;
          Object.keys(ytd.exp).forEach(ek=>{ytd.exp[ek]+=p.exp[ek]||0;});
          ytd.fees.total+=p.totalFees;
        });
        ytd.totalExp=Object.values(ytd.exp).reduce((a,b)=>a+b,0);
        ytd.recurExp=ytd.totalExp-(ytd.exp.equipment||0);
        ytd.profit=ytd.settlement-ytd.totalExp;ytd.recurProfit=ytd.settlement-ytd.recurExp;
        ytd.margin=pct(ytd.profit,ytd.gross);ytd.feeRate=pct(ytd.totalFees,ytd.netRev);
        ytd.refundRate=pct(ytd.refunds,ytd.gross);ytd.cogsRate=pct((ytd.exp.ingredients||0)+(ytd.exp.packaging||0),ytd.netRev);
        ytd.aov=ytd.orders>0?Math.round(ytd.gross/ytd.orders):0;ytd.profitPerOrder=ytd.orders>0?Math.round(ytd.profit/ytd.orders):0;
        periods[ytd.key]=ytd;
      }
    });
  }

  return periods;
}

/* ════════════════════════════════════════════
   FORMULA ENGINE — Auto-compute columns
   ════════════════════════════════════════════ */
function evalFormula(formula, row, cols) {
  if(!formula) return null;
  let expr = formula.replace(/^=/,"");
  cols.forEach((col,i)=>{
    const val = num(row.cells[i]);
    expr = expr.replaceAll(`{${col}}`, val);
  });
  try { return Function('"use strict";return('+expr+')')(); } catch { return 0; }
}

function computeRow(row, cols, colConfig) {
  if(!colConfig) return row;
  const newCells = [...row.cells];
  cols.forEach((col,i)=>{
    const cfg = colConfig[col];
    if(cfg?.formula){
      const val = evalFormula(cfg.formula, {...row, cells:newCells}, cols);
      newCells[i] = val!==null ? val.toFixed(2) : "";
    }
  });
  return {...row, cells:newCells};
}

function formatCell(value, format) {
  if(!format || !value) return value;
  const n = num(value);
  if(isNaN(n)) return value;
  if(format==="currency") return fmtCur(n);
  if(format==="number") return n.toLocaleString("en-PH");
  if(format==="percent") return n.toFixed(1)+"%";
  return value;
}

/* ════════════════════════════════════════════
   GEO DATA (mock — pending real order exports)
   ════════════════════════════════════════════ */
const GEO_BASE=[
  {city:"Quezon City",province:"Metro Manila",orders:284,revenue:47428},
  {city:"Manila",province:"Metro Manila",orders:218,revenue:36406},
  {city:"Caloocan",province:"Metro Manila",orders:172,revenue:28724},
  {city:"Cebu City",province:"Cebu",orders:148,revenue:24716},
  {city:"Makati",province:"Metro Manila",orders:132,revenue:22044},
  {city:"Davao City",province:"Davao del Sur",orders:126,revenue:21042},
  {city:"Bacoor",province:"Cavite",orders:108,revenue:18036},
  {city:"Imus",province:"Cavite",orders:96,revenue:16032},
  {city:"Calamba",province:"Laguna",orders:88,revenue:14696},
  {city:"Taguig",province:"Metro Manila",orders:76,revenue:12692},
];

/* ════════════════════════════════════════════
   AI COACH
   ════════════════════════════════════════════ */
const buildPrompt=(profile,d)=>`You are OVAL Coach — a business advisor for small business owners in the Philippines. You are embedded inside OVAL, a financial dashboard.

BUSINESS PROFILE
Owner name: ${profile.ownerName}
Business: ${profile.businessName} — ${profile.description}
${profile.instructions?`Custom instructions: ${profile.instructions}`:""}

DASHBOARD DATA — ${d?.label||"No data"}
${d?`Gross sales: ₱${d.gross.toLocaleString()} | Refunds: ₱${d.refunds.toLocaleString()} (${d.refundRate}%) | Net revenue: ₱${d.netRev.toLocaleString()}
Total platform fees: ₱${d.totalFees.toLocaleString()} (${d.feeRate}% of net revenue)
Settlement: ₱${d.settlement.toLocaleString()}
${d.orders?`Orders: ${d.orders.toLocaleString()} | AOV: ₱${d.aov} | Profit per order: ₱${d.profitPerOrder}`:""}
Expenses: ₱${d.totalExp.toLocaleString()} — Labor ₱${(d.exp.labor||0).toLocaleString()}, Ingredients ₱${(d.exp.ingredients||0).toLocaleString()}, Packaging ₱${(d.exp.packaging||0).toLocaleString()}, Equipment ₱${(d.exp.equipment||0).toLocaleString()}, Supplies ₱${(d.exp.supplies||0).toLocaleString()}
Net profit: ₱${d.profit.toLocaleString()} (${d.margin}% margin)`:"No data available yet."}

RULES
1. NEVER give advice immediately. Ask diagnostic questions first — minimum 2 rounds of 3-5 questions.
2. Reference real numbers from the data above.
3. When advising, present 3-4 options with: what to do, cost, tradeoff, speed to results.
4. If owner pushes back, generate new options within their constraint.
5. Detect domain (marketing/finance/operations/sales) and shift advisory style automatically.
6. Conversational, direct, no corporate jargon. Taglish fine if owner uses it.
7. Not a lawyer or accountant — redirect legal/tax/BIR to professionals.
Keep responses concise.`;

const buildGreeting=(profile,d)=>d&&d.gross>0?`Hey ${profile.ownerName}! I've been looking at your ${d.label} numbers.\n\nGross was ${fmtK(d.gross)}, settlement ${fmtK(d.settlement)}, and after expenses you kept ${fmtK(d.profit)} — ${d.margin}% margin.\n\nWhat's on your mind?`:`Hey ${profile.ownerName}! I don't see any data in your dashboard yet. Add some sales or expense data in the Spreadsheets tab and I'll be able to help you analyze your business.\n\nOr ask me anything about running your business — I can help even without the numbers.`;

/* ════════════════════════════════════════════
   DEFAULT SHEETS (with colConfig for formulas + formatting)
   ════════════════════════════════════════════ */
const DEFAULT_SHEETS = [
  { id:"sales-1", name:"TikTok Sales", type:"revenue", cellStyles:{},
    cols:["Date","Channel","Gross Sales","Refunds","Fees","Settlement","Net Revenue"],
    colConfig:{"Gross Sales":{format:"currency"},"Refunds":{format:"currency"},"Fees":{format:"currency"},
      "Settlement":{formula:"={Gross Sales}-{Refunds}-{Fees}",format:"currency"},
      "Net Revenue":{formula:"={Gross Sales}-{Refunds}",format:"currency"}},
    colWidths:{},
    rows:[
      {id:makeId(),cells:["June 2026","TikTok Shop","334519.79","29115.40","68141.10","",""]},
      {id:makeId(),cells:["May 2026","TikTok Shop","278340","16700","55757","",""]},
    ]},
  { id:"exp-1", name:"Expenses", type:"expense", cellStyles:{},
    cols:["Date","Item","Category","Qty","Unit Cost","Total"],
    colConfig:{"Unit Cost":{format:"currency"},"Total":{format:"currency"},"Qty":{format:"number"}},
    colWidths:{},
    rows:[
      {id:makeId(),cells:["6/2","Oil","Ingredients","8","380","3040"]},
      {id:makeId(),cells:["6/2","Rice Flour","Ingredients","6","365","2190"]},
      {id:makeId(),cells:["6/3","Sticker","Packaging","1","3000","3000"]},
      {id:makeId(),cells:["6/4","Box","Packaging","30","70","2100"]},
      {id:makeId(),cells:["6/5","Ink","Supplies","3","930","2790"]},
      {id:makeId(),cells:["6/6","Oil","Ingredients","8","375","3000"]},
      {id:makeId(),cells:["6/7","Rice Flour","Ingredients","6","365","2190"]},
      {id:makeId(),cells:["6/8","Salary","Labor","1","4600","4600"]},
      {id:makeId(),cells:["6/9","Packaging","Packaging","15","355","5325"]},
      {id:makeId(),cells:["6/10","Bubble Wrap","Packaging","4","340","1360"]},
      {id:makeId(),cells:["6/11","Sugar","Ingredients","3","160","480"]},
      {id:makeId(),cells:["6/12","Storage","Equipment","1","1400","1400"]},
      {id:makeId(),cells:["6/13","Exhaust","Equipment","1","10000","10000"]},
      {id:makeId(),cells:["6/14","Rice Flour","Ingredients","4","365","1460"]},
      {id:makeId(),cells:["6/15","Salary","Labor","1","4600","4600"]},
      {id:makeId(),cells:["6/16","Sour Cream Flavor","Ingredients","1","1750","1750"]},
      {id:makeId(),cells:["6/18","Box","Packaging","20","70","1400"]},
      {id:makeId(),cells:["6/20","Gloves","Supplies","7","147","1029"]},
      {id:makeId(),cells:["6/22","Salary","Labor","1","4600","4600"]},
      {id:makeId(),cells:["6/25","Moringa Flakes","Ingredients","10","520","6200"]},
      {id:makeId(),cells:["6/27","Packaging","Packaging","10","355","3690"]},
      {id:makeId(),cells:["6/29","Salary","Labor","1","4600","4600"]},
    ]},
];

const TIERS={starter:{label:"Starter",price:"₱799",color:C.mid},growth:{label:"Growth",price:"₱1,499",color:C.brand},pro:{label:"Pro",price:"₱2,999",color:C.purple}};
const TYPE_INFO={revenue:{color:C.success,label:"Revenue",desc:"Feeds into income side of Dashboard"},expense:{color:C.warn,label:"Expense",desc:"Feeds into expense side of Dashboard"},custom:{color:C.mid,label:"Custom",desc:"AI Coach can read this but it won't affect your P&L"}};

/* ════════════════════════════════════════════
   SMALL COMPONENTS
   ════════════════════════════════════════════ */
const Card=({children,style,...p})=><div style={{background:C.white,borderRadius:12,border:`1px solid ${C.faint}`,...style}} {...p}>{children}</div>;

function StatCard({label,value,sub,icon:Icon,color,bg,delta:d}){
  const up=d!==null&&d!==undefined&&parseFloat(d)>0;
  return(<Card style={{padding:"20px 20px 16px",flex:"1 1 180px",minWidth:180}}><div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}><div><div style={{fontSize:12,color:C.light,fontWeight:600,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>{label}</div><div style={{fontSize:26,fontWeight:700,color:C.dark,lineHeight:1.1}}>{value}</div></div><div style={{width:36,height:36,borderRadius:8,background:bg,display:"flex",alignItems:"center",justifyContent:"center"}}><Icon size={18} color={color}/></div></div><div style={{display:"flex",alignItems:"center",gap:8,marginTop:8}}>{d!==null&&d!==undefined&&<span style={{fontSize:12,fontWeight:600,color:up?C.success:C.danger,display:"flex",alignItems:"center",gap:2}}>{up?<ArrowUpRight size={12}/>:<ArrowDownRight size={12}/>}{Math.abs(parseFloat(d))}%</span>}{sub&&<span style={{fontSize:12,color:C.mid}}>{sub}</span>}</div></Card>);
}
function InsightCard({insight}){const ic={critical:AlertTriangle,warning:AlertTriangle,info:Lightbulb,positive:TrendingUp};const cc={critical:C.danger,warning:C.warn,info:C.brand,positive:C.success};const bc={critical:C.dangerLight,warning:C.warnLight,info:C.brandLight,positive:C.successLight};const I=ic[insight.type];return <div style={{display:"flex",gap:12,padding:"14px 16px",background:bc[insight.type],borderRadius:10,borderLeft:`3px solid ${cc[insight.type]}`}}><I size={18} color={cc[insight.type]} style={{marginTop:2,flexShrink:0}}/><div style={{fontSize:13.5,color:C.dark,lineHeight:1.55}}>{insight.text}</div></div>;}
function ChartTip({active,payload}){if(!active||!payload?.length)return null;return <div style={{background:C.dark,color:C.white,padding:"8px 12px",borderRadius:8,fontSize:12}}><div style={{fontWeight:600,marginBottom:2}}>{payload[0]?.payload?.name}</div><div>{fmt(payload[0]?.value)}</div></div>;}

/* ════════════════════════════════════════════
   LANDING PAGE (compact — unchanged logic)
   ════════════════════════════════════════════ */
function LandingPage({onEnter}){
  return(<div style={{minHeight:"100vh",background:C.white,fontFamily:"-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif"}}>
    <div style={{maxWidth:1080,margin:"0 auto",padding:"20px 24px",display:"flex",justifyContent:"space-between",alignItems:"center"}}><div style={{display:"flex",alignItems:"center",gap:10}}><div style={{width:36,height:36,borderRadius:10,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:16}}>O</div><span style={{fontWeight:700,fontSize:20,color:C.dark}}>OVAL</span></div><button onClick={onEnter} style={{padding:"10px 24px",borderRadius:8,border:"none",background:C.brand,color:C.white,fontWeight:600,fontSize:14,cursor:"pointer"}}>Open Dashboard</button></div>
    <div style={{maxWidth:720,margin:"0 auto",padding:"80px 24px 60px",textAlign:"center"}}><div style={{fontSize:13,fontWeight:600,color:C.brand,textTransform:"uppercase",letterSpacing:"0.1em",marginBottom:16}}>Financial Dashboard for Filipino Sellers</div><h1 style={{fontSize:44,fontWeight:800,color:C.dark,lineHeight:1.15,margin:"0 0 20px"}}>Stop guessing.<br/>See where your money goes.</h1><p style={{fontSize:18,color:C.mid,lineHeight:1.6,margin:"0 0 32px",maxWidth:560,marginLeft:"auto",marginRight:"auto"}}>OVAL combines your platform sales, business expenses, and AI-powered insights into one dashboard. Built for small online sellers in the Philippines.</p><button onClick={onEnter} style={{padding:"14px 36px",borderRadius:10,border:"none",background:C.brand,color:C.white,fontWeight:700,fontSize:16,cursor:"pointer",boxShadow:"0 4px 16px rgba(37,99,235,0.3)"}}>Try the Prototype</button></div>
    <div style={{background:C.bg,padding:"60px 24px"}}><div style={{maxWidth:900,margin:"0 auto",display:"grid",gridTemplateColumns:"1fr 1fr",gap:40}}><div><h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>The problem</h2>{["Track sales in one spreadsheet, expenses in another","Don't know net profit without manual computation","Platform dashboards show gross — not what hits your bank","No idea which city your buyers are in"].map((t,i)=><div key={i} style={{display:"flex",gap:10,alignItems:"flex-start",marginBottom:12}}><X size={16} color={C.danger} style={{marginTop:3,flexShrink:0}}/><span style={{fontSize:14,color:C.mid,lineHeight:1.5}}>{t}</span></div>)}</div><div><h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>OVAL fixes this</h2>{["One dashboard: gross → fees → expenses → real profit","Built-in spreadsheets replace separate tracking sheets","AI coach diagnoses problems with your actual data","See where buyers ship to, not just where viewers are"].map((t,i)=><div key={i} style={{display:"flex",gap:10,alignItems:"flex-start",marginBottom:12}}><Check size={16} color={C.success} style={{marginTop:3,flexShrink:0}}/><span style={{fontSize:14,color:C.mid,lineHeight:1.5}}>{t}</span></div>)}</div></div></div>
    <div style={{maxWidth:900,margin:"0 auto",padding:"60px 24px"}}><h2 style={{fontSize:28,fontWeight:800,color:C.dark,textAlign:"center",margin:"0 0 40px"}}>Everything in one place</h2><div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:24}}>{[{icon:BarChart3,t:"P&L Dashboard",d:"Real profit after fees, refunds, ad spend, and expenses."},{icon:FileSpreadsheet,t:"Built-in Spreadsheets",d:"Upload CSV/XLSX or enter manually. Feeds dashboard live."},{icon:Brain,t:"AI Business Coach",d:"Diagnoses problems, gives multiple action plans."},{icon:Globe,t:"Customer Geography",d:"Where buyers ship to — ranked by city and province."},{icon:Zap,t:"Any Business Type",d:"7 layouts — ecom, retail, F&B, freelance, and more."},{icon:Shield,t:"Philippines-First",d:"Peso pricing. GCash & Maya. Built for PH sellers."}].map((f,i)=><Card key={i} style={{padding:24}}><div style={{width:40,height:40,borderRadius:10,background:C.brandLight,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:14}}><f.icon size={20} color={C.brand}/></div><h3 style={{fontSize:15,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>{f.t}</h3><p style={{fontSize:13,color:C.mid,lineHeight:1.55,margin:0}}>{f.d}</p></Card>)}</div></div>
    <div style={{background:C.bg,padding:"60px 24px"}}><h2 style={{fontSize:28,fontWeight:800,color:C.dark,textAlign:"center",margin:"0 0 40px"}}>Simple pricing</h2><div style={{maxWidth:900,margin:"0 auto",display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:20}}>{[{t:"Starter",p:"₱799",f:["1 sales channel","P&L dashboard","Built-in spreadsheets","Auto-generated insights"]},{t:"Growth",p:"₱1,499",f:["3 sales channels","Everything in Starter","AI Business Coach","Customer geography"],pop:true},{t:"Pro",p:"₱2,999",f:["Unlimited channels","Everything in Growth","Team access (3 seats)","Custom reports"]}].map((p,i)=><Card key={i} style={{padding:28,border:p.pop?`2px solid ${C.brand}`:`1px solid ${C.faint}`,position:"relative"}}>{p.pop&&<div style={{position:"absolute",top:-12,left:"50%",transform:"translateX(-50%)",background:C.brand,color:C.white,fontSize:11,fontWeight:700,padding:"4px 14px",borderRadius:20}}>Most Popular</div>}<div style={{fontSize:14,fontWeight:700,color:C.mid,marginBottom:4}}>{p.t}</div><div style={{fontSize:36,fontWeight:800,color:C.dark}}>{p.p}<span style={{fontSize:14,fontWeight:500,color:C.light}}>/mo</span></div><div style={{margin:"20px 0",display:"flex",flexDirection:"column",gap:10}}>{p.f.map((f,j)=><div key={j} style={{display:"flex",alignItems:"center",gap:8}}><Check size={14} color={C.success}/><span style={{fontSize:13,color:C.mid}}>{f}</span></div>)}</div><button onClick={onEnter} style={{width:"100%",padding:"12px 0",borderRadius:8,border:p.pop?"none":`1px solid ${C.faint}`,background:p.pop?C.brand:C.white,color:p.pop?C.white:C.dark,fontWeight:600,fontSize:14,cursor:"pointer"}}>Start Free Trial</button></Card>)}</div></div>
    <div style={{textAlign:"center",padding:"40px 24px",fontSize:13,color:C.light}}>OVAL · Built in the Philippines · 2026</div>
  </div>);
}

/* ════════════════════════════════════════════
   DATE PICKER (dynamic — reads from aggregated data)
   ════════════════════════════════════════════ */
function DatePicker({month,setMonth,year,setYear,periods}){
  const [open,setOpen]=useState(false);
  const periodKeys=Object.keys(periods);
  const hasData=m=>periodKeys.includes(`${year}-${String(m+1).padStart(2,"0")}`);
  const hasYtd=periodKeys.includes(`${year}-ytd`);
  const currentLabel=periods[month]?.label||"Select period";
  return(<div style={{position:"relative"}}>
    <button onClick={()=>setOpen(!open)} style={{padding:"8px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,color:C.mid,background:C.white,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}>{currentLabel}<ChevronDown size={14}/></button>
    {open&&<div style={{position:"absolute",top:"100%",right:0,marginTop:4,background:C.white,borderRadius:12,border:`1px solid ${C.faint}`,boxShadow:"0 8px 24px rgba(0,0,0,0.1)",padding:16,zIndex:100,width:280}}>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}><button onClick={()=>setYear(y=>y-1)} style={{background:"none",border:"none",cursor:"pointer",padding:4}}><ChevronLeft size={16} color={C.mid}/></button><span style={{fontSize:15,fontWeight:700,color:C.dark}}>{year}</span><button onClick={()=>setYear(y=>y+1)} style={{background:"none",border:"none",cursor:"pointer",padding:4}}><ChevronRight size={16} color={C.mid}/></button></div>
      {hasYtd&&<button onClick={()=>{setMonth(`${year}-ytd`);setOpen(false)}} style={{width:"100%",padding:"8px",borderRadius:6,border:month===`${year}-ytd`?`2px solid ${C.brand}`:`1px solid ${C.faint}`,background:month===`${year}-ytd`?C.brandLight:C.white,color:month===`${year}-ytd`?C.brand:C.mid,fontSize:12,fontWeight:600,cursor:"pointer",marginBottom:10}}>Full Year</button>}
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:4}}>{Array.from({length:12},(_,i)=>{
        const key=`${year}-${String(i+1).padStart(2,"0")}`;const has=hasData(i);
        return <button key={i} onClick={()=>{if(has){setMonth(key);setOpen(false)}}} style={{padding:"8px 4px",borderRadius:6,border:month===key?`2px solid ${C.brand}`:"1px solid transparent",background:month===key?C.brandLight:has?"transparent":C.faint,color:has?(month===key?C.brand:C.dark):C.light,fontSize:12,fontWeight:month===key?700:400,cursor:has?"pointer":"default",opacity:has?1:0.4}}>{MONTH_SHORT[i]}</button>;
      })}</div>
      <div style={{marginTop:8,fontSize:11,color:C.light,textAlign:"center"}}>Months auto-appear when you add data</div>
    </div>}
  </div>);
}

/* ════════════════════════════════════════════
   DASHBOARD PAGE (reads from aggregated data)
   ════════════════════════════════════════════ */
function DashboardPage({month,setMonth,year,setYear,periods,profile}){
  const d=periods[month];
  if(!d) return <div style={{padding:60,textAlign:"center"}}><h2 style={{color:C.dark,margin:"0 0 8px"}}>No data for this period</h2><p style={{color:C.light}}>Add revenue or expense data in the Spreadsheets tab. The dashboard updates automatically.</p></div>;
  const prevKeys=Object.keys(periods).filter(k=>!k.includes("ytd")).sort();
  const currIdx=prevKeys.indexOf(month);
  const prev=currIdx>0?periods[prevKeys[currIdx-1]]:null;
  const [showAll,setShowAll]=useState(false);

  const expBreak=Object.entries(d.exp).filter(([,v])=>v>0).map(([k,v])=>({name:k.charAt(0).toUpperCase()+k.slice(1),value:v})).sort((a,b)=>b.value-a.value);
  const waterfall=[{name:"Gross Sales",value:d.gross,fill:C.brand},{name:"Refunds",value:-d.refunds,fill:C.danger},{name:"Platform Fees",value:-d.totalFees,fill:C.warn},{name:"Ads + Tax",value:-d.adj,fill:C.warn},{name:"Expenses",value:-d.totalExp,fill:C.purple},{name:"Net Profit",value:d.profit,fill:C.success}];

  const insights=[
    {type:"critical",text:`Platform fees: ${fmtK(d.totalFees)} (${d.feeRate}% of net revenue).`},
    {type:parseFloat(d.refundRate)>5?"warning":"positive",text:`Refund rate: ${d.refundRate}% (${fmtK(d.refunds)}). ${parseFloat(d.refundRate)>5?"Food norm is 3-5%.":"Healthy range."}`},
    ...(d.exp.equipment>0?[{type:"info",text:`Equipment (${fmtK(d.exp.equipment)}) inflated expenses. Recurring: ${fmtK(d.recurExp)}, recurring profit: ${fmtK(d.recurProfit)}.`}]:[]),
    ...(prev?[{type:d.profit>prev.profit?"positive":"warning",text:`Revenue ${d.gross>prev.gross?"grew":"dropped"} ${Math.abs(parseFloat(delt(d.gross,prev.gross)))}% from ${prev.label}. Profit: ${fmtK(prev.profit)} → ${fmtK(d.profit)}.`}]:[]),
    {type:"positive",text:`Labor (${fmtK(d.exp.labor||0)}) is the biggest recurring expense. As you scale, labor efficiency should improve.`},
  ];
  const visible=showAll?insights:insights.slice(0,3);
  const geo=GEO_BASE;

  return(<div>
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
      <div><h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:0}}>Dashboard</h1><p style={{fontSize:13,color:C.light,margin:"4px 0 0"}}>{profile.businessName}</p></div>
      <DatePicker month={month} setMonth={setMonth} year={year} setYear={setYear} periods={periods}/>
    </div>
    <div style={{display:"flex",flexWrap:"wrap",gap:12,marginBottom:24}}>
      <StatCard label="Gross Sales" value={fmtK(d.gross)} sub={prev?"vs "+prev.short:""} delta={prev?delt(d.gross,prev.gross):null} icon={ShoppingBag} color={C.brand} bg={C.brandLight}/>
      <StatCard label="Settlement" value={fmtK(d.settlement)} sub="Hit your bank" delta={prev?delt(d.settlement,prev.settlement):null} icon={Wallet} color={C.success} bg={C.successLight}/>
      <StatCard label="Expenses" value={fmtK(d.totalExp)} sub={`${fmtK(d.recurExp)} recurring`} delta={prev?delt(d.totalExp,prev.totalExp):null} icon={Package} color={C.warn} bg={C.warnLight}/>
      <StatCard label="Net Profit" value={fmtK(d.profit)} sub={`${d.margin}% margin`} delta={prev?delt(d.profit,prev.profit):null} icon={DollarSign} color={C.success} bg={C.successLight}/>
    </div>
    <Card style={{padding:"20px 20px 12px",marginBottom:24}}>
      <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>Where the money went</h2>
      <ResponsiveContainer width="100%" height={200}><BarChart data={waterfall} margin={{top:5,right:10,left:10,bottom:5}}><XAxis dataKey="name" tick={{fontSize:11,fill:C.mid}} axisLine={false} tickLine={false}/><YAxis tick={{fontSize:11,fill:C.light}} axisLine={false} tickLine={false} tickFormatter={v=>`${(v/1000).toFixed(0)}K`}/><Tooltip content={<ChartTip/>}/><Bar dataKey="value" radius={[6,6,0,0]}>{waterfall.map((e,i)=><Cell key={i} fill={e.fill}/>)}</Bar></BarChart></ResponsiveContainer>
    </Card>
    {expBreak.length>0&&<Card style={{padding:20,marginBottom:24}}>
      <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:"0 0 4px"}}>Expenses</h2><p style={{fontSize:12,color:C.light,margin:"0 0 14px"}}>{fmt(d.totalExp)} total</p>
      <ResponsiveContainer width="100%" height={180}><PieChart><Pie data={expBreak} cx="50%" cy="50%" outerRadius={70} innerRadius={40} dataKey="value" paddingAngle={2}>{expBreak.map((_,i)=><Cell key={i} fill={PIE_C[i%PIE_C.length]}/>)}</Pie><Tooltip content={<ChartTip/>}/><Legend formatter={v=>{const it=expBreak.find(e=>e.name===v);return <span style={{fontSize:11,color:C.mid}}>{v} ({fmtK(it?.value||0)})</span>}} iconSize={8}/></PieChart></ResponsiveContainer>
    </Card>}
    <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,marginBottom:24}}>
      {[{l:"Total Orders",v:d.orders?d.orders.toLocaleString():"—",s:prev&&d.orders?`${delt(d.orders,prev.orders)>0?"+":""}${delt(d.orders,prev.orders)}%`:"",c:C.dark},{l:"Avg Order Value",v:d.aov?"₱"+d.aov:"—",s:prev&&prev.aov?`was ₱${prev.aov}`:"",c:C.brand},{l:"Profit / Order",v:d.profitPerOrder?"₱"+d.profitPerOrder:"—",s:prev&&prev.profitPerOrder?`was ₱${prev.profitPerOrder}`:"",c:C.success},{l:"Refund Rate",v:d.refundRate+"%",s:fmt(d.refunds),c:parseFloat(d.refundRate)>5?C.danger:C.success},{l:"COGS Ratio",v:d.cogsRate+"%",s:"ingredients + packaging",c:C.dark},{l:"Platform Cut",v:d.feeRate+"%",s:fmtK(d.totalFees),c:C.warn}].map((m,i)=><Card key={i} style={{padding:"16px 20px",textAlign:"center"}}><div style={{fontSize:11,color:C.light,fontWeight:600,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>{m.l}</div><div style={{fontSize:24,fontWeight:700,color:m.c}}>{m.v}</div><div style={{fontSize:11,color:C.mid,marginTop:4}}>{m.s}</div></Card>)}
    </div>
    <Card style={{padding:20,marginBottom:24}}><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}><MapPin size={18} color={C.brand}/><h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:0}}>Customer Geography</h2><span style={{fontSize:11,color:C.white,background:C.success,padding:"2px 8px",borderRadius:10,fontWeight:600}}>Demo</span></div><p style={{fontSize:12,color:C.light,margin:"0 0 16px"}}>Where buyers ship to — requires order export with addresses.</p>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16}}><div>{geo.map((g,i)=><div key={i} style={{marginBottom:8}}><div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><div style={{display:"flex",gap:6}}><span style={{fontSize:11,fontWeight:700,color:C.light,width:18}}>{i+1}</span><span style={{fontSize:13,fontWeight:i<3?600:400,color:C.dark}}>{g.city}</span><span style={{fontSize:11,color:C.light}}>{g.province}</span></div><span style={{fontSize:13,fontWeight:600,color:C.dark}}>{g.orders}</span></div><div style={{height:4,background:C.faint,borderRadius:2,marginLeft:24}}><div style={{height:4,background:i<3?C.brand:C.brandLight,borderRadius:2,width:`${(g.orders/geo[0].orders*100).toFixed(0)}%`}}/></div></div>)}</div>
        <div style={{display:"flex",flexDirection:"column",gap:12}}><Card style={{padding:16,background:C.brandLight,border:"none"}}><div style={{fontSize:11,color:C.brand,fontWeight:600,textTransform:"uppercase",marginBottom:4}}>Top Region</div><div style={{fontSize:18,fontWeight:700,color:C.dark}}>Metro Manila</div><div style={{fontSize:12,color:C.mid,marginTop:2}}>{geo.filter(g=>g.province==="Metro Manila").reduce((a,g)=>a+g.orders,0)} orders</div></Card><div style={{padding:"12px 16px",background:C.warnLight,borderRadius:10,borderLeft:`3px solid ${C.warn}`}}><div style={{fontSize:12,color:C.dark,lineHeight:1.5}}><strong>Ad insight:</strong> Top 3 cities = {pct(geo.slice(0,3).reduce((a,g)=>a+g.orders,0),geo.reduce((a,g)=>a+g.orders,0))}% of orders. National ads waste budget.</div></div></div>
      </div>
    </Card>
    <Card style={{padding:20}}><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:16}}><Lightbulb size={18} color={C.brand}/><h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:0}}>AI Insights</h2><span style={{fontSize:11,color:C.light,background:C.faint,padding:"2px 8px",borderRadius:10}}>Powered by Claude</span></div><div style={{display:"flex",flexDirection:"column",gap:10}}>{visible.map((ins,i)=><InsightCard key={i} insight={ins}/>)}</div>{insights.length>3&&<button onClick={()=>setShowAll(!showAll)} style={{display:"flex",alignItems:"center",gap:4,margin:"12px auto 0",background:"none",border:"none",color:C.brand,fontSize:13,fontWeight:600,cursor:"pointer"}}>{showAll?"Show less":`Show ${insights.length-3} more`}{showAll?<ChevronUp size={14}/>:<ChevronDown size={14}/>}</button>}</Card>
  </div>);
}

/* ════════════════════════════════════════════
   SPREADSHEET PAGE — Rebuilt with real interaction
   ════════════════════════════════════════════ */
function SpreadsheetPage({sheets,setSheets}){
  const [activeTab,setActiveTab]=useState(0);
  const [activeCell,setActiveCell]=useState(null); // {r,c}
  const [editing,setEditing]=useState(false);
  const [editVal,setEditVal]=useState("");
  const [renamingTab,setRenamingTab]=useState(null);
  const [renameVal,setRenameVal]=useState("");
  const [renamingCol,setRenamingCol]=useState(null);
  const [renameColVal,setRenameColVal]=useState("");
  const [colMenu,setColMenu]=useState(null);
  const [ctxMenu,setCtxMenu]=useState(null); // {x,y,r,c}
  const [selectedRange,setSelectedRange]=useState(null); // {r1,c1,r2,c2}
  const fileRef=useRef(null);
  const gridRef=useRef(null);
  const sheet=sheets[activeTab];

  // Compute all formulas for display
  const computedRows=useMemo(()=>{
    if(!sheet) return [];
    return sheet.rows.map(row=>computeRow(row,sheet.cols,sheet.colConfig));
  },[sheet]);

  const updateSheet=(idx,updates)=>setSheets(s=>s.map((sh,i)=>i===idx?{...sh,...updates}:sh));

  // Selection stats
  const selectionStats=useMemo(()=>{
    if(!activeCell&&!selectedRange) return null;
    const cells=[];
    if(selectedRange){
      const {r1,c1,r2,c2}=selectedRange;
      for(let r=Math.min(r1,r2);r<=Math.max(r1,r2);r++)
        for(let c=Math.min(c1,c2);c<=Math.max(c1,c2);c++)
          if(computedRows[r]) cells.push(num(computedRows[r].cells[c]));
    } else if(activeCell) {
      cells.push(num(computedRows[activeCell.r]?.cells[activeCell.c]));
    }
    const nums=cells.filter(n=>n!==0||cells.some(c=>c!==0));
    if(nums.length<2) return null;
    const sum=nums.reduce((a,b)=>a+b,0);
    return {count:nums.length, sum, avg:sum/nums.length};
  },[activeCell,selectedRange,computedRows]);

  // Cell operations
  const commitEdit=useCallback((r,c)=>{
    if(!sheet) return;
    const newRows=sheet.rows.map((row,i)=>i===r?{...row,cells:row.cells.map((cell,j)=>j===c?editVal:cell)}:row);
    updateSheet(activeTab,{rows:newRows});
    setEditing(false);
  },[sheet,activeTab,editVal]);

  const moveActive=(dr,dc)=>{
    if(!activeCell||!sheet) return;
    const nr=Math.max(0,Math.min(sheet.rows.length-1,activeCell.r+dr));
    const nc=Math.max(0,Math.min(sheet.cols.length-1,activeCell.c+dc));
    setActiveCell({r:nr,c:nc});
    setSelectedRange(null);
  };

  const isComputed=(ci)=>sheet?.colConfig?.[sheet.cols[ci]]?.formula;

  // Keyboard handler (on grid container)
  const handleGridKey=useCallback((e)=>{
    if(!activeCell||!sheet) return;
    const {r,c}=activeCell;
    if(editing){
      if(e.key==="Enter"){e.preventDefault();commitEdit(r,c);moveActive(1,0);}
      else if(e.key==="Tab"){e.preventDefault();commitEdit(r,c);moveActive(0,e.shiftKey?-1:1);}
      else if(e.key==="Escape"){setEditing(false);setEditVal("");}
      return;
    }
    // Selected (not editing)
    if(e.key==="ArrowUp"){e.preventDefault();moveActive(-1,0);}
    else if(e.key==="ArrowDown"){e.preventDefault();moveActive(1,0);}
    else if(e.key==="ArrowLeft"){e.preventDefault();moveActive(0,-1);}
    else if(e.key==="ArrowRight"){e.preventDefault();moveActive(0,1);}
    else if(e.key==="Tab"){e.preventDefault();moveActive(0,e.shiftKey?-1:1);}
    else if(e.key==="Enter"&&!isComputed(c)){setEditing(true);setEditVal(computedRows[r]?.cells[c]||"");}
    else if(e.key==="Delete"||e.key==="Backspace"){if(!isComputed(c)){const newRows=sheet.rows.map((row,i)=>i===r?{...row,cells:row.cells.map((cell,j)=>j===c?"":cell)}:row);updateSheet(activeTab,{rows:newRows});}}
    else if(e.key.length===1&&!e.ctrlKey&&!e.metaKey&&!isComputed(c)){setEditing(true);setEditVal(e.key);}
    // Copy
    else if((e.ctrlKey||e.metaKey)&&e.key==="c"){
      const val=computedRows[r]?.cells[c]||"";
      navigator.clipboard?.writeText(val);
    }
    // Paste
    else if((e.ctrlKey||e.metaKey)&&e.key==="v"){
      navigator.clipboard?.readText().then(text=>{
        if(!text) return;
        const pasteRows=text.split("\n").map(line=>line.split("\t"));
        const newRows=[...sheet.rows];
        pasteRows.forEach((pr,ri)=>{
          const targetR=r+ri;
          if(targetR>=newRows.length) newRows.push({id:makeId(),cells:sheet.cols.map(()=>"")});
          pr.forEach((val,ci)=>{
            const targetC=c+ci;
            if(targetC<sheet.cols.length&&!isComputed(targetC)) newRows[targetR]={...newRows[targetR],cells:newRows[targetR].cells.map((cell,j)=>j===targetC?val:cell)};
          });
        });
        updateSheet(activeTab,{rows:newRows});
      });
    }
  },[activeCell,editing,editVal,sheet,computedRows,activeTab]);

  // Tab/sheet operations
  const addSheet=()=>{setSheets(s=>[...s,{id:makeId(),name:`Sheet ${s.length+1}`,type:"custom",cellStyles:{},cols:["Column 1","Column 2","Column 3"],colConfig:{},colWidths:{},rows:[{id:makeId(),cells:["","",""]}]}]);setActiveTab(sheets.length);};
  const deleteSheet=(idx)=>{if(sheets.length<=1)return;setSheets(s=>s.filter((_,i)=>i!==idx));setActiveTab(Math.max(0,activeTab>=idx?activeTab-1:activeTab));};
  const addRow=()=>updateSheet(activeTab,{rows:[{id:makeId(),cells:sheet.cols.map(()=>"")},...sheet.rows]});
  const deleteRow=(ri)=>updateSheet(activeTab,{rows:sheet.rows.filter((_,i)=>i!==ri)});
  const moveRow=(ri,dir)=>{const ni=ri+dir;if(ni<0||ni>=sheet.rows.length)return;const rows=[...sheet.rows];[rows[ri],rows[ni]]=[rows[ni],rows[ri]];updateSheet(activeTab,{rows});};
  const deleteCol=(ci)=>{if(sheet.cols.length<=1)return;const name=sheet.cols[ci];const cfg={...sheet.colConfig};delete cfg[name];updateSheet(activeTab,{cols:sheet.cols.filter((_,i)=>i!==ci),colConfig:cfg,rows:sheet.rows.map(r=>({...r,cells:r.cells.filter((_,i)=>i!==ci)}))});setColMenu(null);};
  const moveCol=(ci,dir)=>{const ni=ci+dir;if(ni<0||ni>=sheet.cols.length)return;const cols=[...sheet.cols];[cols[ci],cols[ni]]=[cols[ni],cols[ci]];const rows=sheet.rows.map(r=>{const c=[...r.cells];[c[ci],c[ni]]=[c[ni],c[ci]];return{...r,cells:c}});updateSheet(activeTab,{cols,rows});setColMenu(null);};
  const addCol=()=>updateSheet(activeTab,{cols:[...sheet.cols,`Column ${sheet.cols.length+1}`],rows:sheet.rows.map(r=>({...r,cells:[...r.cells,""]}))});
  const startRenameCol=(ci)=>{setRenamingCol(ci);setRenameColVal(sheet.cols[ci]);setColMenu(null);};
  const finishRenameCol=()=>{if(renameColVal.trim()){const oldName=sheet.cols[renamingCol];const cols=[...sheet.cols];cols[renamingCol]=renameColVal.trim();const cfg={...sheet.colConfig};if(cfg[oldName]){cfg[renameColVal.trim()]=cfg[oldName];delete cfg[oldName];}updateSheet(activeTab,{cols,colConfig:cfg});}setRenamingCol(null);};

  // File upload
  const handleFile=(e)=>{const file=e.target.files?.[0];if(!file)return;const ext=file.name.split('.').pop().toLowerCase();
    const processData=(data)=>{const filtered=data.filter(row=>row.some(c=>c?.toString().trim()));if(filtered.length<1)return;const cols=filtered[0].map(c=>c?.toString()||"Column");const rows=filtered.slice(1).map(r=>({id:makeId(),cells:cols.map((_,i)=>r[i]?.toString()||"")}));updateSheet(activeTab,{cols,rows,cellStyles:{},colConfig:sheet.colConfig||{}});};
    if(ext==='csv'){Papa.parse(file,{complete:res=>processData(res.data)});}
    else if(['xlsx','xls'].includes(ext)){const reader=new FileReader();reader.onload=ev=>{const wb=XLSX.read(ev.target.result,{type:'array'});processData(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}));};reader.readAsArrayBuffer(file);}
    e.target.value='';
  };

  // Right-click context menu
  const handleCtx=(e,r,c)=>{e.preventDefault();setCtxMenu({x:e.clientX,y:e.clientY,r,c});setActiveCell({r,c});};

  return(<div tabIndex={0} onKeyDown={handleGridKey} onClick={e=>{if(!e.target.closest('[data-ctx]'))setCtxMenu(null);if(!e.target.closest('[data-colmenu]'))setColMenu(null);}} style={{outline:"none"}}>
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
      <div><h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:0}}>Spreadsheets</h1><p style={{fontSize:13,color:C.light,margin:"4px 0 0"}}>Your data feeds the Dashboard and AI Coach in real time.</p></div>
    </div>
    {/* Tabs */}
    <div style={{display:"flex",alignItems:"center",gap:4,marginBottom:12,flexWrap:"wrap"}}>
      {sheets.map((s,i)=><div key={s.id}>{renamingTab===i?<div style={{display:"flex",alignItems:"center",background:C.white,border:`2px solid ${C.brand}`,borderRadius:8,overflow:"hidden"}}><input value={renameVal} onChange={e=>setRenameVal(e.target.value)} onKeyDown={e=>e.key==="Enter"&&(()=>{if(renameVal.trim())updateSheet(renamingTab,{name:renameVal.trim()});setRenamingTab(null);})() } autoFocus style={{padding:"8px 12px",border:"none",outline:"none",fontSize:13,width:120}}/><button onClick={()=>{if(renameVal.trim())updateSheet(renamingTab,{name:renameVal.trim()});setRenamingTab(null);}} style={{padding:"8px",border:"none",background:"none",cursor:"pointer"}}><Check size={14} color={C.brand}/></button></div>
        :<button onClick={()=>setActiveTab(i)} onDoubleClick={()=>{setRenamingTab(i);setRenameVal(s.name);}} style={{padding:"8px 16px",borderRadius:8,border:i===activeTab?`2px solid ${C.brand}`:`1px solid ${C.faint}`,background:i===activeTab?C.brandLight:C.white,color:i===activeTab?C.brand:C.mid,fontSize:13,fontWeight:i===activeTab?600:400,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}><span style={{width:8,height:8,borderRadius:4,background:TYPE_INFO[s.type]?.color||C.mid}}/>{s.name}{sheets.length>1&&<X size={12} color={C.light} onClick={e=>{e.stopPropagation();deleteSheet(i);}} style={{cursor:"pointer"}}/>}</button>}</div>)}
      <button onClick={addSheet} style={{padding:"8px 12px",borderRadius:8,border:`1px dashed ${C.light}`,background:"none",color:C.light,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Plus size={14}/>Add Sheet</button>
    </div>
    {/* Toolbar */}
    {sheet&&<div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4,flexWrap:"wrap"}}>
      <button onClick={addRow} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Plus size={13}/>Row</button>
      <button onClick={addCol} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Plus size={13}/>Column</button>
      <button onClick={()=>fileRef.current?.click()} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Upload size={13}/>Upload</button>
      <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} style={{display:"none"}}/>
      <div style={{marginLeft:"auto",display:"flex",alignItems:"center",gap:6}}>
        <span style={{fontSize:12,color:C.light}}>Type:</span>
        <select value={sheet.type} onChange={e=>updateSheet(activeTab,{type:e.target.value})} style={{padding:"6px 10px",borderRadius:6,border:`1px solid ${C.faint}`,fontSize:12,color:C.mid,background:C.white}}>
          {Object.entries(TYPE_INFO).map(([k,v])=><option key={k} value={k}>{v.label}</option>)}
        </select>
      </div>
    </div>}
    {sheet&&<div style={{fontSize:12,color:TYPE_INFO[sheet.type]?.color||C.mid,marginBottom:8}}>{TYPE_INFO[sheet.type]?.desc}</div>}
    {/* Formula bar */}
    {sheet&&activeCell&&<div style={{display:"flex",alignItems:"center",gap:12,padding:"6px 12px",background:C.faint,borderRadius:8,marginBottom:8,fontSize:12}}>
      <span style={{fontWeight:600,color:C.mid,minWidth:120}}>{sheet.cols[activeCell.c]} · Row {activeCell.r+1}</span>
      <span style={{color:C.dark,flex:1,fontFamily:"monospace"}}>{isComputed(activeCell.c)?sheet.colConfig[sheet.cols[activeCell.c]].formula:computedRows[activeCell.r]?.cells[activeCell.c]||""}</span>
    </div>}
    {/* Grid */}
    {sheet&&<Card style={{overflow:"auto",maxHeight:"calc(100vh - 320px)"}} ref={gridRef}>
      <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
        <thead><tr style={{background:C.faint,position:"sticky",top:0,zIndex:10}}>
          <th style={{padding:"10px 8px",textAlign:"center",fontWeight:600,color:C.light,fontSize:11,width:50,position:"sticky",left:0,background:C.faint,zIndex:11}}>#</th>
          {sheet.cols.map((col,ci)=><th key={ci} data-colmenu="true" style={{padding:0,textAlign:"left",fontWeight:600,color:C.mid,fontSize:12,minWidth:sheet.colWidths?.[ci]||100,borderLeft:`1px solid ${C.faint}`,position:"relative",background:C.faint}}>
            {renamingCol===ci?<div style={{display:"flex"}}><input value={renameColVal} onChange={e=>setRenameColVal(e.target.value)} onKeyDown={e=>e.key==="Enter"&&finishRenameCol()} onBlur={finishRenameCol} autoFocus style={{width:"100%",padding:"10px 12px",border:"none",outline:"none",background:C.brandLight,fontSize:12,fontWeight:600}}/></div>
            :<div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"10px 8px 10px 12px"}}><span onDoubleClick={()=>startRenameCol(ci)} style={{display:"flex",alignItems:"center",gap:4}}>{col}{isComputed(ci)&&<Lock size={10} color={C.light}/>}</span><button onClick={()=>setColMenu(colMenu===ci?null:ci)} style={{background:"none",border:"none",cursor:"pointer",padding:2,opacity:0.4}}><MoreVertical size={13}/></button></div>}
            {colMenu===ci&&<div style={{position:"absolute",top:"100%",right:4,background:C.white,borderRadius:8,border:`1px solid ${C.faint}`,boxShadow:"0 4px 12px rgba(0,0,0,0.1)",zIndex:50,minWidth:140,overflow:"hidden"}}>
              <button onClick={()=>startRenameCol(ci)} style={{width:"100%",padding:"8px 12px",border:"none",background:"none",fontSize:12,color:C.dark,cursor:"pointer",textAlign:"left"}} onMouseEnter={e=>e.target.style.background=C.faint} onMouseLeave={e=>e.target.style.background="none"}>Rename</button>
              {ci>0&&<button onClick={()=>moveCol(ci,-1)} style={{width:"100%",padding:"8px 12px",border:"none",background:"none",fontSize:12,color:C.dark,cursor:"pointer",textAlign:"left"}} onMouseEnter={e=>e.target.style.background=C.faint} onMouseLeave={e=>e.target.style.background="none"}>Move left</button>}
              {ci<sheet.cols.length-1&&<button onClick={()=>moveCol(ci,1)} style={{width:"100%",padding:"8px 12px",border:"none",background:"none",fontSize:12,color:C.dark,cursor:"pointer",textAlign:"left"}} onMouseEnter={e=>e.target.style.background=C.faint} onMouseLeave={e=>e.target.style.background="none"}>Move right</button>}
              {sheet.cols.length>1&&<button onClick={()=>deleteCol(ci)} style={{width:"100%",padding:"8px 12px",border:"none",background:"none",fontSize:12,color:C.danger,cursor:"pointer",textAlign:"left",borderTop:`1px solid ${C.faint}`}} onMouseEnter={e=>e.target.style.background=C.dangerLight} onMouseLeave={e=>e.target.style.background="none"}>Delete column</button>}
            </div>}
          </th>)}
          <th style={{width:40,borderLeft:`1px solid ${C.faint}`,background:C.faint}}/>
        </tr></thead>
        <tbody>{computedRows.map((row,ri)=><tr key={sheet.rows[ri]?.id||ri} style={{borderTop:`1px solid ${C.faint}`}}>
          <td style={{padding:"4px",color:C.light,fontSize:11,textAlign:"center",position:"sticky",left:0,background:C.white,zIndex:5}}>
            <div style={{display:"flex",flexDirection:"column",alignItems:"center"}}><button onClick={()=>moveRow(ri,-1)} disabled={ri===0} style={{background:"none",border:"none",cursor:ri>0?"pointer":"default",padding:0,opacity:ri>0?0.3:0.1}}><ArrowUp size={10}/></button><span>{ri+1}</span><button onClick={()=>moveRow(ri,1)} disabled={ri>=sheet.rows.length-1} style={{background:"none",border:"none",cursor:ri<sheet.rows.length-1?"pointer":"default",padding:0,opacity:ri<sheet.rows.length-1?0.3:0.1}}><ArrowDown size={10}/></button></div>
          </td>
          {row.cells.map((cell,ci)=>{
            const isActive=activeCell?.r===ri&&activeCell?.c===ci;
            const computed=isComputed(ci);
            const bg=sheet.cellStyles?.[`${ri}-${ci}`]||(computed?C.computed:null);
            const cfg=sheet.colConfig?.[sheet.cols[ci]];
            const displayVal=editing&&isActive?undefined:(cfg?.format?formatCell(cell,cfg.format):cell);
            return <td key={ci} style={{padding:0,borderLeft:`1px solid ${C.faint}`,background:bg||"transparent",outline:isActive?`2px solid ${C.brand}`:"none",outlineOffset:"-2px",cursor:computed?"default":"cell"}}
              onClick={()=>{if(!computed){setActiveCell({r:ri,c:ci});setEditing(false);setSelectedRange(null);}else{setActiveCell({r:ri,c:ci});setEditing(false);}}}
              onDoubleClick={()=>{if(!computed){setActiveCell({r:ri,c:ci});setEditing(true);setEditVal(cell||"");}}}
              onContextMenu={e=>handleCtx(e,ri,ci)}
            >{editing&&isActive&&!computed?<input value={editVal} onChange={e=>setEditVal(e.target.value)} onBlur={()=>commitEdit(ri,ci)} autoFocus style={{width:"100%",padding:"8px 12px",border:"none",outline:"none",background:C.brandLight,fontSize:13,fontFamily:"inherit",boxSizing:"border-box"}}/>
              :<div style={{padding:"8px 12px",minHeight:20,color:cell?C.dark:C.light,userSelect:"none",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{displayVal||"—"}</div>}
            </td>;
          })}
          <td style={{borderLeft:`1px solid ${C.faint}`,textAlign:"center"}}><button onClick={()=>deleteRow(ri)} style={{background:"none",border:"none",cursor:"pointer",padding:4,opacity:0.25}}><Trash2 size={12} color={C.danger}/></button></td>
        </tr>)}</tbody>
      </table>
      {sheet.rows.length===0&&<div style={{padding:32,textAlign:"center",color:C.light,fontSize:13}}>No data. Add rows or upload a file.</div>}
    </Card>}
    {/* Status bar */}
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginTop:8}}>
      <div style={{fontSize:12,color:C.light}}>Click to select · Type to edit · Arrow keys to navigate · Tab/Enter to move · Ctrl+C/V for copy/paste</div>
      {selectionStats&&<div style={{fontSize:12,color:C.mid,fontWeight:500}}>Count: {selectionStats.count} | Sum: {fmtCur(selectionStats.sum)} | Avg: {fmtCur(selectionStats.avg)}</div>}
    </div>
    {/* Context menu */}
    {ctxMenu&&<div data-ctx="true" style={{position:"fixed",left:ctxMenu.x,top:ctxMenu.y,background:C.white,borderRadius:8,border:`1px solid ${C.faint}`,boxShadow:"0 4px 16px rgba(0,0,0,0.12)",zIndex:200,minWidth:160,overflow:"hidden",padding:"4px 0"}}>
      {[{label:"Insert row above",fn:()=>{const rows=[...sheet.rows];rows.splice(ctxMenu.r,0,{id:makeId(),cells:sheet.cols.map(()=>"")});updateSheet(activeTab,{rows});setCtxMenu(null);}},
        {label:"Insert row below",fn:()=>{const rows=[...sheet.rows];rows.splice(ctxMenu.r+1,0,{id:makeId(),cells:sheet.cols.map(()=>"")});updateSheet(activeTab,{rows});setCtxMenu(null);}},
        {label:"Delete row",fn:()=>{deleteRow(ctxMenu.r);setCtxMenu(null);},danger:true},
        {label:"—"},
        {label:"Insert column left",fn:()=>{const cols=[...sheet.cols];cols.splice(ctxMenu.c,0,`Column`);const rows=sheet.rows.map(r=>{const c=[...r.cells];c.splice(ctxMenu.c,0,"");return{...r,cells:c}});updateSheet(activeTab,{cols,rows});setCtxMenu(null);}},
        {label:"Insert column right",fn:()=>{const cols=[...sheet.cols];cols.splice(ctxMenu.c+1,0,`Column`);const rows=sheet.rows.map(r=>{const c=[...r.cells];c.splice(ctxMenu.c+1,0,"");return{...r,cells:c}});updateSheet(activeTab,{cols,rows});setCtxMenu(null);}},
        {label:"Delete column",fn:()=>{deleteCol(ctxMenu.c);setCtxMenu(null);},danger:true},
        {label:"—"},
        {label:"Clear cell",fn:()=>{if(!isComputed(ctxMenu.c)){const newRows=sheet.rows.map((r,i)=>i===ctxMenu.r?{...r,cells:r.cells.map((c,j)=>j===ctxMenu.c?"":c)}:r);updateSheet(activeTab,{rows:newRows});}setCtxMenu(null);}},
      ].map((item,i)=>item.label==="—"?<div key={i} style={{height:1,background:C.faint,margin:"4px 0"}}/>
        :<button key={i} onClick={item.fn} style={{width:"100%",padding:"8px 14px",border:"none",background:"none",fontSize:12,color:item.danger?C.danger:C.dark,cursor:"pointer",textAlign:"left"}} onMouseEnter={e=>e.target.style.background=item.danger?C.dangerLight:C.faint} onMouseLeave={e=>e.target.style.background="none"}>{item.label}</button>)}
    </div>}
  </div>);
}

/* ════════════════════════════════════════════
   COACH + SETTINGS (same logic, uses dynamic data)
   ════════════════════════════════════════════ */
function CoachPage({tier,profile,d,apiKey}){
  const [messages,setMessages]=useState([{role:"assistant",content:buildGreeting(profile,d)}]);
  const [input,setInput]=useState("");const [loading,setLoading]=useState(false);const endRef=useRef(null);
  useEffect(()=>{endRef.current?.scrollIntoView({behavior:"smooth"})},[messages]);
  const send=async()=>{const text=input.trim();if(!text||loading)return;const userMsg={role:"user",content:text};const next=[...messages,userMsg];setMessages(next);setInput("");setLoading(true);
    if(!apiKey){setMessages(p=>[...p,{role:"assistant",content:"I need a Claude API key. Go to Settings and add one."}]);setLoading(false);return;}
    try{const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json","x-api-key":apiKey,"anthropic-version":"2023-06-01","anthropic-dangerous-direct-browser-access":"true"},body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,system:buildPrompt(profile,d),messages:next.map(m=>({role:m.role,content:m.content}))})});const data=await res.json();if(data.error){setMessages(p=>[...p,{role:"assistant",content:`API error: ${data.error.message}`}]);setLoading(false);return;}const reply=data.content?.map(b=>b.text||"").join("\n")||"Try again.";setMessages(p=>[...p,{role:"assistant",content:reply}]);}catch{setMessages(p=>[...p,{role:"assistant",content:"Connection issue."}]);}setLoading(false);};
  if(tier==="starter")return <div style={{display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",minHeight:500,textAlign:"center",padding:40}}><div style={{width:64,height:64,borderRadius:16,background:C.brandLight,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:20}}><Lock size={28} color={C.brand}/></div><h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>AI Business Coach</h2><p style={{fontSize:14,color:C.mid,margin:"0 0 24px",maxWidth:400}}>Upgrade to Growth or Pro to unlock.</p><div style={{display:"flex",gap:12}}><Card style={{padding:"20px 24px",textAlign:"center",border:`2px solid ${C.brand}`}}><div style={{fontSize:13,fontWeight:700,color:C.brand}}>Growth ₱1,499/mo</div></Card><Card style={{padding:"20px 24px",textAlign:"center"}}><div style={{fontSize:13,fontWeight:700,color:C.purple}}>Pro ₱2,999/mo</div></Card></div></div>;
  return(<div style={{display:"flex",flexDirection:"column",height:"calc(100vh - 64px)"}}>
    <div style={{padding:"16px 0 12px",borderBottom:`1px solid ${C.faint}`,display:"flex",alignItems:"center",gap:10}}><div style={{width:32,height:32,borderRadius:8,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:13}}>O</div><div><div style={{fontWeight:700,fontSize:15,color:C.dark}}>OVAL Coach</div><div style={{fontSize:11,color:C.light}}>AI Business Advisor</div></div></div>
    <div style={{flex:1,overflowY:"auto",padding:"16px 0 8px",display:"flex",flexDirection:"column",gap:12}}>{messages.map((m,i)=><div key={i} style={{display:"flex",justifyContent:m.role==="user"?"flex-end":"flex-start"}}><div style={{maxWidth:"80%",padding:"12px 16px",borderRadius:14,background:m.role==="user"?C.brand:C.faint,color:m.role==="user"?C.white:C.dark,fontSize:13.5,lineHeight:1.6,whiteSpace:"pre-wrap",borderBottomRightRadius:m.role==="user"?4:14,borderBottomLeftRadius:m.role==="user"?14:4}}>{m.content}</div></div>)}{loading&&<div style={{display:"flex"}}><div style={{padding:"12px 16px",borderRadius:14,borderBottomLeftRadius:4,background:C.faint,display:"flex",alignItems:"center",gap:8}}><Loader2 size={16} color={C.brand} style={{animation:"spin 1s linear infinite"}}/><span style={{fontSize:13,color:C.light}}>Thinking...</span></div></div>}<div ref={endRef}/></div>
    <div style={{padding:"12px 0 4px",borderTop:`1px solid ${C.faint}`}}><div style={{display:"flex",gap:8,alignItems:"flex-end"}}><textarea value={input} onChange={e=>setInput(e.target.value)} onKeyDown={e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();send();}}} placeholder="Ask about your business..." rows={1} style={{flex:1,resize:"none",border:`1px solid ${C.faint}`,borderRadius:10,padding:"10px 14px",fontSize:13.5,lineHeight:1.5,fontFamily:"inherit",outline:"none",background:C.bg,color:C.dark,maxHeight:120}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/><button onClick={send} disabled={!input.trim()||loading} style={{width:40,height:40,borderRadius:10,border:"none",background:input.trim()&&!loading?C.brand:C.faint,cursor:input.trim()&&!loading?"pointer":"default",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}><Send size={16} color={input.trim()&&!loading?C.white:C.light}/></button></div><div style={{textAlign:"center",marginTop:8,fontSize:11,color:C.light}}>Powered by Claude · Not financial or legal advice</div></div>
    <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
  </div>);
}

function SettingsPage({profile,setProfile,tier,setTier,apiKey,setApiKey}){
  const [saved,setSaved]=useState(false);const save=()=>{setSaved(true);setTimeout(()=>setSaved(false),2000);};
  const field=(label,key,multi)=><div style={{marginBottom:20}}><label style={{display:"block",fontSize:13,fontWeight:600,color:C.dark,marginBottom:6}}>{label}</label>{multi?<textarea value={profile[key]} onChange={e=>setProfile(p=>({...p,[key]:e.target.value}))} rows={3} style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",resize:"vertical",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>:<input value={profile[key]} onChange={e=>setProfile(p=>({...p,[key]:e.target.value}))} style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>}</div>;
  return(<div style={{maxWidth:560}}>
    <h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 24px"}}>Settings</h1>
    <Card style={{padding:24,marginBottom:24}}><h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 20px"}}>Business Profile</h2>{field("Owner Name","ownerName")}{field("Business Name","businessName")}{field("Business Description","description",true)}<div style={{marginBottom:20}}><label style={{display:"block",fontSize:13,fontWeight:600,color:C.dark,marginBottom:6}}>Custom Instructions for AI Coach</label><textarea value={profile.instructions} onChange={e=>setProfile(p=>({...p,instructions:e.target.value}))} rows={3} placeholder="e.g. I'm a solo operator. I prefer Taglish." style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",resize:"vertical",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/></div><button onClick={save} style={{padding:"10px 24px",borderRadius:8,border:"none",background:saved?C.success:C.brand,color:C.white,fontWeight:600,fontSize:14,cursor:"pointer"}}>{saved?"Saved ✓":"Save Changes"}</button></Card>
    <Card style={{padding:24,marginBottom:24}}><h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>AI Coach API Key</h2><p style={{fontSize:12,color:C.light,margin:"0 0 16px"}}>Get one at <a href="https://console.anthropic.com/" target="_blank" rel="noopener" style={{color:C.brand}}>console.anthropic.com</a></p><input value={apiKey} onChange={e=>setApiKey(e.target.value)} type="password" placeholder="sk-ant-..." style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"monospace",outline:"none",boxSizing:"border-box"}}/><p style={{fontSize:12,color:C.light,margin:"6px 0 0"}}>{apiKey?"✓ Key set":"No key — Coach will prompt you"}</p></Card>
    <Card style={{padding:24}}><h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>Plan</h2><div style={{display:"flex",gap:12}}>{Object.entries(TIERS).map(([k,t])=><button key={k} onClick={()=>setTier(k)} style={{flex:1,padding:"16px",borderRadius:10,border:tier===k?`2px solid ${t.color}`:`1px solid ${C.faint}`,background:tier===k?(k==="growth"?C.brandLight:k==="pro"?C.purpleLight:C.faint):C.white,cursor:"pointer",textAlign:"center"}}><div style={{fontSize:13,fontWeight:700,color:t.color}}>{t.label}</div><div style={{fontSize:20,fontWeight:800,color:C.dark,margin:"4px 0"}}>{t.price}<span style={{fontSize:12,fontWeight:400,color:C.light}}>/mo</span></div>{tier===k&&<div style={{fontSize:11,fontWeight:600,color:t.color,marginTop:4}}>Current</div>}</button>)}</div></Card>
  </div>);
}

/* ════════════════════════════════════════════
   MAIN APP — aggregation runs on every sheet change
   ════════════════════════════════════════════ */
export default function App(){
  const [view,setView]=useState("landing");
  const [page,setPage]=useState("dashboard");
  const [month,setMonth]=useState("2026-06");
  const [year,setYear]=useState(2026);
  const [tier,setTier]=useState("growth");
  const [profile,setProfile]=useState({ownerName:"Boss",businessName:"Malunggay Chips PH",description:"I sell malunggay chips on TikTok Shop. Single product, multiple flavors. Home-based production.",instructions:""});
  const [sheets,setSheets]=useState(DEFAULT_SHEETS);
  const [apiKey,setApiKey]=useState("");

  // LIVE AGGREGATION — spreadsheet is the source of truth
  const periods=useMemo(()=>aggregateSheets(sheets),[sheets]);

  // Auto-select first available period if current doesn't exist
  useEffect(()=>{
    const keys=Object.keys(periods);
    if(keys.length>0&&!periods[month]) setMonth(keys.filter(k=>!k.includes("ytd")).sort().pop()||keys[0]);
  },[periods,month]);

  if(view==="landing") return <LandingPage onEnter={()=>setView("app")}/>;

  const navItems=[{id:"dashboard",label:"Dashboard",icon:LayoutDashboard},{id:"sheets",label:"Spreadsheets",icon:Table2},{id:"coach",label:"AI Coach",icon:MessageCircle,locked:tier==="starter"},{id:"settings",label:"Settings",icon:Settings}];

  return(<div style={{display:"flex",minHeight:"100vh",fontFamily:"-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif"}}>
    <div style={{width:220,background:C.white,borderRight:`1px solid ${C.faint}`,display:"flex",flexDirection:"column",flexShrink:0,position:"sticky",top:0,height:"100vh"}}>
      <div style={{padding:"20px 20px 24px",display:"flex",alignItems:"center",gap:10}}><div style={{width:32,height:32,borderRadius:8,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:14}}>O</div><span style={{fontWeight:700,fontSize:18,color:C.dark}}>OVAL</span></div>
      <nav style={{flex:1,padding:"0 12px"}}>{navItems.map(item=><button key={item.id} onClick={()=>setPage(item.id)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:8,border:"none",background:page===item.id?C.brandLight:"transparent",color:page===item.id?C.brand:C.mid,fontSize:14,fontWeight:page===item.id?600:400,cursor:"pointer",marginBottom:4,textAlign:"left"}}><item.icon size={18}/><span style={{flex:1}}>{item.label}</span>{item.locked&&<Lock size={13} color={C.light}/>}</button>)}</nav>
      <div style={{padding:"16px 20px",borderTop:`1px solid ${C.faint}`}}><div style={{display:"flex",alignItems:"center",gap:8}}><div style={{width:8,height:8,borderRadius:4,background:TIERS[tier].color}}/><span style={{fontSize:12,fontWeight:600,color:C.mid}}>{TIERS[tier].label}</span><span style={{fontSize:11,color:C.light,marginLeft:"auto"}}>{TIERS[tier].price}/mo</span></div><button onClick={()=>setView("landing")} style={{marginTop:10,fontSize:12,color:C.light,background:"none",border:"none",cursor:"pointer",padding:0}}>← Landing Page</button></div>
    </div>
    <div style={{flex:1,background:C.bg,padding:"24px 32px 48px",overflowY:"auto"}}>
      {page==="dashboard"&&<DashboardPage month={month} setMonth={setMonth} year={year} setYear={setYear} periods={periods} profile={profile}/>}
      {page==="sheets"&&<SpreadsheetPage sheets={sheets} setSheets={setSheets}/>}
      {page==="coach"&&<CoachPage tier={tier} profile={profile} d={periods[month]} apiKey={apiKey}/>}
      {page==="settings"&&<SettingsPage profile={profile} setProfile={setProfile} tier={tier} setTier={setTier} apiKey={apiKey} setApiKey={setApiKey}/>}
    </div>
  </div>);
}
