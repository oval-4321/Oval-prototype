import { useState, useRef, useEffect } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, PieChart, Pie, Legend } from "recharts";
import { TrendingUp, TrendingDown, AlertTriangle, DollarSign, ShoppingBag, Wallet, Package, Lightbulb, ChevronDown, ChevronUp, Send, Loader2, LayoutDashboard, Table2, MessageCircle, Settings, Lock, Plus, X, Upload, Trash2, Edit3, Check, ArrowUpRight, ArrowDownRight, ChevronRight, Zap, BarChart3, Brain, Globe, FileSpreadsheet, Shield, Star } from "lucide-react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

/* ════════════════════════════════════════════
   DESIGN TOKENS
   ════════════════════════════════════════════ */
const C = {
  brand: "#2563EB", brandLight: "#EFF6FF", brandDark: "#1E40AF",
  success: "#16A34A", successLight: "#F0FDF4",
  warn: "#D97706", warnLight: "#FFFBEB",
  danger: "#DC2626", dangerLight: "#FEF2F2",
  dark: "#0F172A", mid: "#475569", light: "#94A3B8",
  faint: "#F1F5F9", white: "#FFFFFF", bg: "#F8FAFC",
  purple: "#7C3AED", purpleLight: "#F5F3FF",
};
const PIE_C = ["#2563EB","#7C3AED","#0891B2","#059669","#D97706","#DC2626"];
const fmt = n => "₱" + Math.abs(n).toLocaleString("en-PH",{maximumFractionDigits:0});
const fmtK = n => "₱"+(Math.abs(n)/1000).toFixed(1)+"K";
const pct = (a,b) => ((a/b)*100).toFixed(1);
const delta = (curr,prev) => prev===0 ? 0 : (((curr-prev)/prev)*100).toFixed(1);

/* ════════════════════════════════════════════
   DATA — May (dummy) + June (real) 2026
   ════════════════════════════════════════════ */
const DATA = {
  june: {
    label: "June 2026",
    gross: 334519.79, refunds: 29115.4, netRev: 305404.39,
    fees: { shippingService:16863.52, commission:17407.28, affiliate:14930.58, transaction:6814.83, affiliateAds:3906.23, orderProc:3663, sellerGrowth:3054.49, sellerShip:1501.17 },
    totalFees: 68141.1, adSpend: 12000, tax: 1176.52, adj: 13176.52, settlement: 224086.77,
    exp: { labor:35286, ingredients:31280, packaging:19642, equipment:14992, supplies:6407 },
  },
  may: {
    label: "May 2026",
    gross: 278340, refunds: 16700, netRev: 261640,
    fees: { shippingService:14200, commission:14580, affiliate:11200, transaction:5720, affiliateAds:3100, orderProc:3080, sellerGrowth:2577, sellerShip:1300 },
    totalFees: 55757, adSpend: 8000, tax: 950, adj: 8950, settlement: 196933,
    exp: { labor:31200, ingredients:26400, packaging:17800, equipment:0, supplies:7000 },
  },
};
const calcMonth = d => {
  const totalExp = Object.values(d.exp).reduce((a,b)=>a+b,0);
  const recurExp = totalExp - d.exp.equipment;
  const profit = d.settlement - totalExp;
  const recurProfit = d.settlement - recurExp;
  return { ...d, totalExp, recurExp, profit, recurProfit, margin: pct(profit,d.gross), feeRate: pct(d.totalFees,d.netRev), refundRate: pct(d.refunds,d.gross), cogsRate: pct(d.exp.ingredients+d.exp.packaging,d.netRev) };
};
const JUNE = calcMonth(DATA.june);
const MAY = calcMonth(DATA.may);
const MONTHS = { june: JUNE, may: MAY };

/* ════════════════════════════════════════════
   AI COACH SYSTEM PROMPT BUILDER
   ════════════════════════════════════════════ */
const buildPrompt = (profile, d) => `You are OVAL Coach — a business advisor for small business owners in the Philippines. You are embedded inside OVAL, a financial dashboard.

BUSINESS PROFILE
Owner name: ${profile.ownerName}
Business: ${profile.businessName} — ${profile.description}
${profile.instructions ? `Custom instructions: ${profile.instructions}` : ""}

DASHBOARD DATA — ${d.label}
Gross sales: ₱${d.gross.toLocaleString()} | Refunds: ₱${d.refunds.toLocaleString()} (${d.refundRate}%) | Net revenue: ₱${d.netRev.toLocaleString()}
Total platform fees: ₱${d.totalFees.toLocaleString()} (${d.feeRate}% of net revenue)
Ad spend: ₱${d.adSpend.toLocaleString()} | Tax withheld: ₱${d.tax.toLocaleString()}
Settlement: ₱${d.settlement.toLocaleString()}
Expenses: ₱${d.totalExp.toLocaleString()} — Labor ₱${d.exp.labor.toLocaleString()}, Ingredients ₱${d.exp.ingredients.toLocaleString()}, Packaging ₱${d.exp.packaging.toLocaleString()}, Equipment ₱${d.exp.equipment.toLocaleString()}, Supplies ₱${d.exp.supplies.toLocaleString()}
Net profit: ₱${d.profit.toLocaleString()} (${d.margin}% margin)

RULES
1. NEVER give advice immediately. Ask diagnostic questions first — minimum 2 rounds of 3-5 questions before any advice.
2. Reference real numbers from the data above.
3. When advising, present 3-4 options with: what to do, cost, what it fixes, tradeoff, speed to results.
4. If owner pushes back, ask what blocks them, then generate new options within that constraint.
5. Detect domain (marketing/finance/operations/sales) and shift advisory style automatically. Don't announce the shift.
6. Be conversational, direct, no corporate jargon. Taglish fine if owner uses it. Use their name naturally.
7. You're not a lawyer or accountant — redirect legal/tax/BIR to professionals.
Keep responses concise. This is a chat, not an essay.`;

const buildGreeting = (profile, d) => `Hey ${profile.ownerName}! I've been looking at your ${d.label} numbers.\n\nGross was ${fmtK(d.gross)}, but after TikTok took ${fmtK(d.totalFees)} in fees and ${fmtK(d.refunds)} in refunds came back, you settled at ${fmtK(d.settlement)}. After expenses, you kept ${fmtK(d.profit)} — that's a ${d.margin}% margin.\n\nTwo things jumped out: refund rate at ${d.refundRate}% (food norm is 3-5%), and platform fees eating ${d.feeRate}% of net revenue.\n\nWhat's on your mind?`;

/* ════════════════════════════════════════════
   DEFAULT SPREADSHEETS
   ════════════════════════════════════════════ */
const makeId = () => Math.random().toString(36).slice(2,8);
const DEFAULT_SHEETS = [
  { id:"sales-1", name:"TikTok Sales", type:"revenue",
    cols:["Date","Channel","Gross Sales","Refunds","Fees","Settlement"],
    rows:[
      {id:makeId(),cells:["June 2026","TikTok Shop","334519.79","29115.40","68141.10","224086.77"]},
      {id:makeId(),cells:["May 2026","TikTok Shop","278340","16700","55757","196933"]},
    ]},
  { id:"exp-1", name:"Expenses", type:"expense",
    cols:["Date","Item","Category","Qty","Unit Cost","Total"],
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

/* ════════════════════════════════════════════
   TIER CONFIG
   ════════════════════════════════════════════ */
const TIERS = {
  starter: { label:"Starter", price:"₱799", color:C.mid },
  growth: { label:"Growth", price:"₱1,499", color:C.brand },
  pro: { label:"Pro", price:"₱2,999", color:C.purple },
};

/* ════════════════════════════════════════════
   SMALL COMPONENTS
   ════════════════════════════════════════════ */
const Card = ({children,style,...p}) => <div style={{background:C.white,borderRadius:12,border:`1px solid ${C.faint}`,...style}} {...p}>{children}</div>;

function StatCard({label,value,sub,icon:Icon,color,bg,delta:d}) {
  const up = parseFloat(d) > 0;
  return (
    <Card style={{padding:"20px 20px 16px",flex:"1 1 180px",minWidth:180}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
        <div>
          <div style={{fontSize:12,color:C.light,fontWeight:600,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>{label}</div>
          <div style={{fontSize:26,fontWeight:700,color:C.dark,lineHeight:1.1}}>{value}</div>
        </div>
        <div style={{width:36,height:36,borderRadius:8,background:bg,display:"flex",alignItems:"center",justifyContent:"center"}}><Icon size={18} color={color}/></div>
      </div>
      <div style={{display:"flex",alignItems:"center",gap:8,marginTop:8}}>
        {d && <span style={{fontSize:12,fontWeight:600,color:up?C.success:C.danger,display:"flex",alignItems:"center",gap:2}}>{up?<ArrowUpRight size={12}/>:<ArrowDownRight size={12}/>}{Math.abs(parseFloat(d))}%</span>}
        {sub && <span style={{fontSize:12,color:C.mid}}>{sub}</span>}
      </div>
    </Card>
  );
}

function InsightCard({insight}) {
  const ic = {critical:AlertTriangle,warning:AlertTriangle,info:Lightbulb,positive:TrendingUp};
  const cc = {critical:C.danger,warning:C.warn,info:C.brand,positive:C.success};
  const bc = {critical:C.dangerLight,warning:C.warnLight,info:C.brandLight,positive:C.successLight};
  const I=ic[insight.type];
  return <div style={{display:"flex",gap:12,padding:"14px 16px",background:bc[insight.type],borderRadius:10,borderLeft:`3px solid ${cc[insight.type]}`}}><I size={18} color={cc[insight.type]} style={{marginTop:2,flexShrink:0}}/><div style={{fontSize:13.5,color:C.dark,lineHeight:1.55}}>{insight.text}</div></div>;
}

function Tip({active,payload}) {
  if(!active||!payload?.length) return null;
  return <div style={{background:C.dark,color:C.white,padding:"8px 12px",borderRadius:8,fontSize:12,boxShadow:"0 4px 12px rgba(0,0,0,0.15)"}}><div style={{fontWeight:600,marginBottom:2}}>{payload[0]?.payload?.name}</div><div>{fmt(payload[0]?.value)}</div></div>;
}

/* ════════════════════════════════════════════
   LANDING PAGE
   ════════════════════════════════════════════ */
function LandingPage({onEnter}) {
  return (
    <div style={{minHeight:"100vh",background:C.white,fontFamily:"-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif"}}>
      {/* Nav */}
      <div style={{maxWidth:1080,margin:"0 auto",padding:"20px 24px",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          <div style={{width:36,height:36,borderRadius:10,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:16}}>O</div>
          <span style={{fontWeight:700,fontSize:20,color:C.dark}}>OVAL</span>
        </div>
        <button onClick={onEnter} style={{padding:"10px 24px",borderRadius:8,border:"none",background:C.brand,color:C.white,fontWeight:600,fontSize:14,cursor:"pointer"}}>Open Dashboard</button>
      </div>

      {/* Hero */}
      <div style={{maxWidth:720,margin:"0 auto",padding:"80px 24px 60px",textAlign:"center"}}>
        <div style={{fontSize:13,fontWeight:600,color:C.brand,textTransform:"uppercase",letterSpacing:"0.1em",marginBottom:16}}>Financial Dashboard for Filipino Sellers</div>
        <h1 style={{fontSize:44,fontWeight:800,color:C.dark,lineHeight:1.15,margin:"0 0 20px"}}>Stop guessing.<br/>See where your money goes.</h1>
        <p style={{fontSize:18,color:C.mid,lineHeight:1.6,margin:"0 0 32px",maxWidth:560,marginLeft:"auto",marginRight:"auto"}}>OVAL combines your platform sales, business expenses, and AI-powered insights into one dashboard. Built for small online sellers in the Philippines who've outgrown spreadsheets.</p>
        <button onClick={onEnter} style={{padding:"14px 36px",borderRadius:10,border:"none",background:C.brand,color:C.white,fontWeight:700,fontSize:16,cursor:"pointer",boxShadow:"0 4px 16px rgba(37,99,235,0.3)"}}>Try the Prototype</button>
      </div>

      {/* Problem / Solution */}
      <div style={{background:C.bg,padding:"60px 24px"}}>
        <div style={{maxWidth:900,margin:"0 auto",display:"grid",gridTemplateColumns:"1fr 1fr",gap:40}}>
          <div>
            <h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>The problem</h2>
            <div style={{display:"flex",flexDirection:"column",gap:12}}>
              {["You track sales in one spreadsheet, expenses in another, and fees in a third","You don't actually know your net profit until you manually compute everything","TikTok/Shopee dashboards show gross — not what hits your bank","You have no idea which city your buyers are actually in"].map((t,i)=>
                <div key={i} style={{display:"flex",gap:10,alignItems:"flex-start"}}>
                  <X size={16} color={C.danger} style={{marginTop:3,flexShrink:0}}/>
                  <span style={{fontSize:14,color:C.mid,lineHeight:1.5}}>{t}</span>
                </div>
              )}
            </div>
          </div>
          <div>
            <h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>OVAL fixes this</h2>
            <div style={{display:"flex",flexDirection:"column",gap:12}}>
              {["One dashboard that shows gross → fees → expenses → real profit","Built-in spreadsheets replace your separate tracking sheets","AI coach that diagnoses problems and gives you action plans","See where your buyers actually are, not just your viewers"].map((t,i)=>
                <div key={i} style={{display:"flex",gap:10,alignItems:"flex-start"}}>
                  <Check size={16} color={C.success} style={{marginTop:3,flexShrink:0}}/>
                  <span style={{fontSize:14,color:C.mid,lineHeight:1.5}}>{t}</span>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>

      {/* Features */}
      <div style={{maxWidth:900,margin:"0 auto",padding:"60px 24px"}}>
        <h2 style={{fontSize:28,fontWeight:800,color:C.dark,textAlign:"center",margin:"0 0 40px"}}>Everything in one place</h2>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:24}}>
          {[
            {icon:BarChart3,title:"P&L Dashboard",desc:"See your real profit after platform fees, refunds, ad spend, and expenses. Not vanity metrics."},
            {icon:FileSpreadsheet,title:"Built-in Spreadsheets",desc:"Track sales and expenses inside OVAL. Upload CSV/XLSX or enter manually. Feeds your dashboard automatically."},
            {icon:Brain,title:"AI Business Coach",desc:"Ask about any problem. The AI asks diagnostic questions, then gives you multiple action plans with tradeoffs."},
            {icon:Globe,title:"Customer Geography",desc:"See where your buyers actually ship to — ranked by city and province. Target your ads where the money is."},
            {icon:Zap,title:"Works for Any Business",desc:"7 business layouts — ecom, retail, F&B, freelance, services, appointments, subscriptions."},
            {icon:Shield,title:"Philippines-First",desc:"Peso pricing. GCash & Maya payments. Built for how Filipino sellers actually run their business."},
          ].map((f,i) => (
            <Card key={i} style={{padding:24}}>
              <div style={{width:40,height:40,borderRadius:10,background:C.brandLight,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:14}}><f.icon size={20} color={C.brand}/></div>
              <h3 style={{fontSize:15,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>{f.title}</h3>
              <p style={{fontSize:13,color:C.mid,lineHeight:1.55,margin:0}}>{f.desc}</p>
            </Card>
          ))}
        </div>
      </div>

      {/* Pricing */}
      <div style={{background:C.bg,padding:"60px 24px"}}>
        <h2 style={{fontSize:28,fontWeight:800,color:C.dark,textAlign:"center",margin:"0 0 8px"}}>Simple pricing</h2>
        <p style={{fontSize:15,color:C.mid,textAlign:"center",margin:"0 0 40px"}}>Start small, upgrade when you're ready</p>
        <div style={{maxWidth:900,margin:"0 auto",display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:20}}>
          {[
            {tier:"Starter",price:"₱799",per:"/mo",features:["1 sales channel","P&L dashboard","Built-in spreadsheets","Auto-generated insights","Email support"],cta:"Start Free Trial"},
            {tier:"Growth",price:"₱1,499",per:"/mo",features:["3 sales channels","Everything in Starter","AI Business Coach","Customer geography","Priority support"],cta:"Start Free Trial",pop:true},
            {tier:"Pro",price:"₱2,999",per:"/mo",features:["Unlimited channels","Everything in Growth","Team access (3 seats)","Custom reports","Dedicated support"],cta:"Start Free Trial"},
          ].map((p,i) => (
            <Card key={i} style={{padding:28,border:p.pop?`2px solid ${C.brand}`:`1px solid ${C.faint}`,position:"relative"}}>
              {p.pop && <div style={{position:"absolute",top:-12,left:"50%",transform:"translateX(-50%)",background:C.brand,color:C.white,fontSize:11,fontWeight:700,padding:"4px 14px",borderRadius:20}}>Most Popular</div>}
              <div style={{fontSize:14,fontWeight:700,color:C.mid,marginBottom:4}}>{p.tier}</div>
              <div style={{fontSize:36,fontWeight:800,color:C.dark}}>{p.price}<span style={{fontSize:14,fontWeight:500,color:C.light}}>{p.per}</span></div>
              <div style={{margin:"20px 0",display:"flex",flexDirection:"column",gap:10}}>
                {p.features.map((f,j) => <div key={j} style={{display:"flex",alignItems:"center",gap:8}}><Check size={14} color={C.success}/><span style={{fontSize:13,color:C.mid}}>{f}</span></div>)}
              </div>
              <button onClick={onEnter} style={{width:"100%",padding:"12px 0",borderRadius:8,border:p.pop?"none":`1px solid ${C.faint}`,background:p.pop?C.brand:C.white,color:p.pop?C.white:C.dark,fontWeight:600,fontSize:14,cursor:"pointer"}}>{p.cta}</button>
            </Card>
          ))}
        </div>
      </div>

      {/* Footer */}
      <div style={{textAlign:"center",padding:"40px 24px",fontSize:13,color:C.light}}>OVAL · Built in the Philippines, for the Philippines · Prototype 2026</div>
    </div>
  );
}

/* ════════════════════════════════════════════
   DASHBOARD PAGE
   ════════════════════════════════════════════ */
function DashboardPage({month,setMonth,profile}) {
  const d = MONTHS[month];
  const prev = month==="june" ? MAY : null;
  const [showAll, setShowAll] = useState(false);

  const feeBreak = [
    {name:"Shipping Service",value:d.fees.shippingService},
    {name:"TikTok Commission",value:d.fees.commission},
    {name:"Affiliate Commission",value:d.fees.affiliate},
    {name:"Transaction Fee",value:d.fees.transaction},
    {name:"Affiliate Ads",value:d.fees.affiliateAds},
    {name:"Order Processing",value:d.fees.orderProc},
    {name:"Seller Growth",value:d.fees.sellerGrowth},
    {name:"Seller Shipping",value:d.fees.sellerShip},
  ].sort((a,b)=>b.value-a.value);

  const expBreak = Object.entries(d.exp).map(([k,v])=>({name:k.charAt(0).toUpperCase()+k.slice(1),value:v})).sort((a,b)=>b.value-a.value);
  const waterfall = [
    {name:"Gross Sales",value:d.gross,fill:C.brand},{name:"Refunds",value:-d.refunds,fill:C.danger},
    {name:"Platform Fees",value:-d.totalFees,fill:C.warn},{name:"Ads + Tax",value:-d.adj,fill:C.warn},
    {name:"Expenses",value:-d.totalExp,fill:C.purple},{name:"Net Profit",value:d.profit,fill:C.success},
  ];

  const genInsights = () => {
    const ins = [
      {type:"critical",text:`TikTok took ${fmtK(d.totalFees)} in platform fees — ${d.feeRate}% of net revenue. Biggest: shipping service at ${fmtK(d.fees.shippingService)}.`},
      {type:parseFloat(d.refundRate)>5?"warning":"positive",text:`Refund rate is ${d.refundRate}% (${fmtK(d.refunds)}). ${parseFloat(d.refundRate)>5?"Food norm is 3-5% — investigate which SKUs drive returns.":"Within healthy range for food products."}`},
      {type:"info",text:`Affiliate commissions (${fmtK(d.fees.affiliate+d.fees.affiliateAds)} combined) are a major fee. Check if affiliate orders are profitable after commission.`},
    ];
    if(d.exp.equipment>0) ins.push({type:"info",text:`Equipment (${fmtK(d.exp.equipment)}) inflated expenses. Recurring cost is ${fmtK(d.recurExp)}, recurring profit ${fmtK(d.recurProfit)}.`});
    if(prev) ins.push({type:d.profit>prev.profit?"positive":"warning",text:`Revenue ${d.gross>prev.gross?"grew":"dropped"} ${Math.abs(parseFloat(delta(d.gross,prev.gross)))}% from ${prev.label}. Profit went from ${fmtK(prev.profit)} to ${fmtK(d.profit)}.`});
    ins.push({type:"positive",text:`Labor (${fmtK(d.exp.labor)}) is your biggest recurring expense, not ingredients (${fmtK(d.exp.ingredients)}). Labor efficiency should improve as you scale.`});
    return ins;
  };
  const insights = genInsights();
  const visible = showAll ? insights : insights.slice(0,3);

  return (
    <div>
      {/* Header */}
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
        <div>
          <h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:0}}>Dashboard</h1>
          <p style={{fontSize:13,color:C.light,margin:"4px 0 0"}}>TikTok Shop · {profile.businessName}</p>
        </div>
        <select value={month} onChange={e=>setMonth(e.target.value)} style={{padding:"8px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,color:C.mid,background:C.white,cursor:"pointer"}}>
          <option value="june">June 2026</option>
          <option value="may">May 2026</option>
        </select>
      </div>

      {/* Stat cards */}
      <div style={{display:"flex",flexWrap:"wrap",gap:12,marginBottom:24}}>
        <StatCard label="Gross Sales" value={fmtK(d.gross)} sub={prev?"vs "+prev.label:""} delta={prev?delta(d.gross,prev.gross):null} icon={ShoppingBag} color={C.brand} bg={C.brandLight}/>
        <StatCard label="Settlement" value={fmtK(d.settlement)} sub="Hit your bank" delta={prev?delta(d.settlement,prev.settlement):null} icon={Wallet} color={C.success} bg={C.successLight}/>
        <StatCard label="Expenses" value={fmtK(d.totalExp)} sub={`${fmtK(d.recurExp)} recurring`} delta={prev?delta(d.totalExp,prev.totalExp):null} icon={Package} color={C.warn} bg={C.warnLight}/>
        <StatCard label="Net Profit" value={fmtK(d.profit)} sub={`${d.margin}% margin`} delta={prev?delta(d.profit,prev.profit):null} icon={DollarSign} color={C.success} bg={C.successLight}/>
      </div>

      {/* Waterfall */}
      <Card style={{padding:"20px 20px 12px",marginBottom:24}}>
        <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:"0 0 4px"}}>Where the money went</h2>
        <p style={{fontSize:12,color:C.light,margin:"0 0 16px"}}>From {fmtK(d.gross)} gross to {fmtK(d.profit)} net profit</p>
        <ResponsiveContainer width="100%" height={200}>
          <BarChart data={waterfall} margin={{top:5,right:10,left:10,bottom:5}}>
            <XAxis dataKey="name" tick={{fontSize:11,fill:C.mid}} axisLine={false} tickLine={false}/>
            <YAxis tick={{fontSize:11,fill:C.light}} axisLine={false} tickLine={false} tickFormatter={v=>`${(v/1000).toFixed(0)}K`}/>
            <Tooltip content={<Tip/>}/>
            <Bar dataKey="value" radius={[6,6,0,0]}>{waterfall.map((e,i)=><Cell key={i} fill={e.fill}/>)}</Bar>
          </BarChart>
        </ResponsiveContainer>
      </Card>

      {/* Fees + Expenses */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:24}}>
        <Card style={{padding:20}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"baseline",marginBottom:4}}>
            <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:0}}>TikTok Fees</h2>
            <span style={{fontSize:13,fontWeight:600,color:C.danger}}>{fmt(d.totalFees)}</span>
          </div>
          <p style={{fontSize:12,color:C.light,margin:"0 0 14px"}}>{d.feeRate}% of net revenue</p>
          <div style={{display:"flex",flexDirection:"column",gap:8}}>
            {feeBreak.map((f,i)=>(
              <div key={i}>
                <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}>
                  <span style={{fontSize:12,color:C.mid}}>{f.name}</span>
                  <span style={{fontSize:12,fontWeight:600,color:C.dark}}>{fmt(f.value)}</span>
                </div>
                <div style={{height:6,background:C.faint,borderRadius:3}}><div style={{height:6,background:C.warn,borderRadius:3,width:`${(f.value/d.totalFees*100).toFixed(0)}%`}}/></div>
              </div>
            ))}
          </div>
        </Card>
        <Card style={{padding:20}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"baseline",marginBottom:4}}>
            <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:0}}>Expenses</h2>
            <span style={{fontSize:13,fontWeight:600,color:C.dark}}>{fmt(d.totalExp)}</span>
          </div>
          <p style={{fontSize:12,color:C.light,margin:"0 0 14px"}}>{fmtK(d.recurExp)} recurring · {fmtK(d.exp.equipment)} one-time</p>
          <ResponsiveContainer width="100%" height={180}>
            <PieChart><Pie data={expBreak} cx="50%" cy="50%" outerRadius={70} innerRadius={40} dataKey="value" paddingAngle={2}>{expBreak.map((_,i)=><Cell key={i} fill={PIE_C[i%PIE_C.length]}/>)}</Pie><Tooltip content={<Tip/>}/><Legend formatter={v=>{const it=expBreak.find(e=>e.name===v);return <span style={{fontSize:11,color:C.mid}}>{v} ({fmtK(it?.value||0)})</span>}} iconSize={8}/></PieChart>
          </ResponsiveContainer>
        </Card>
      </div>

      {/* Key metrics */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:12,marginBottom:24}}>
        {[
          {label:"Refund Rate",val:d.refundRate+"%",sub:fmt(d.refunds)+" returned",color:parseFloat(d.refundRate)>5?C.danger:C.success},
          {label:"COGS Ratio",val:d.cogsRate+"%",sub:fmtK(d.exp.ingredients+d.exp.packaging),color:C.dark},
          {label:"TikTok's Cut",val:d.feeRate+"%",sub:fmtK(d.totalFees+d.adj),color:C.warn},
        ].map((m,i)=>(
          <Card key={i} style={{padding:"16px 20px",textAlign:"center"}}>
            <div style={{fontSize:11,color:C.light,fontWeight:600,textTransform:"uppercase",letterSpacing:"0.05em",marginBottom:6}}>{m.label}</div>
            <div style={{fontSize:24,fontWeight:700,color:m.color}}>{m.val}</div>
            <div style={{fontSize:11,color:C.mid,marginTop:4}}>{m.sub}</div>
          </Card>
        ))}
      </div>

      {/* AI Insights */}
      <Card style={{padding:20,marginBottom:24}}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:16}}>
          <Lightbulb size={18} color={C.brand}/>
          <h2 style={{fontSize:15,fontWeight:700,color:C.dark,margin:0}}>AI Insights</h2>
          <span style={{fontSize:11,color:C.light,background:C.faint,padding:"2px 8px",borderRadius:10,fontWeight:500}}>Powered by Claude</span>
        </div>
        <div style={{display:"flex",flexDirection:"column",gap:10}}>
          {visible.map((ins,i)=><InsightCard key={i} insight={ins}/>)}
        </div>
        {insights.length>3 && <button onClick={()=>setShowAll(!showAll)} style={{display:"flex",alignItems:"center",gap:4,margin:"12px auto 0",background:"none",border:"none",color:C.brand,fontSize:13,fontWeight:600,cursor:"pointer"}}>{showAll?"Show less":`Show ${insights.length-3} more`}{showAll?<ChevronUp size={14}/>:<ChevronDown size={14}/>}</button>}
      </Card>

      {/* Geo placeholder */}
      <Card style={{padding:20,borderStyle:"dashed"}}>
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}>
          <h2 style={{fontSize:15,fontWeight:700,color:C.light,margin:0}}>Customer Geography</h2>
          <span style={{fontSize:11,color:C.white,background:C.brand,padding:"2px 8px",borderRadius:10,fontWeight:600}}>Coming soon</span>
        </div>
        <p style={{fontSize:13,color:C.light,margin:0}}>Where your buyers actually are — ranked by city and province. Not viewers. Money.</p>
      </Card>
    </div>
  );
}

/* ════════════════════════════════════════════
   SPREADSHEET PAGE
   ════════════════════════════════════════════ */
function SpreadsheetPage({sheets,setSheets}) {
  const [activeTab, setActiveTab] = useState(0);
  const [editingCell, setEditingCell] = useState(null);
  const [editVal, setEditVal] = useState("");
  const [renamingTab, setRenamingTab] = useState(null);
  const [renameVal, setRenameVal] = useState("");
  const fileRef = useRef(null);
  const sheet = sheets[activeTab];

  const updateSheet = (idx, updates) => setSheets(s => s.map((sh,i) => i===idx ? {...sh,...updates} : sh));

  const addSheet = () => {
    const name = `Sheet ${sheets.length+1}`;
    setSheets(s => [...s, {id:makeId(),name,type:"custom",cols:["Column 1","Column 2","Column 3"],rows:[{id:makeId(),cells:["","",""]}]}]);
    setActiveTab(sheets.length);
  };

  const deleteSheet = (idx) => {
    if(sheets.length <= 1) return;
    setSheets(s => s.filter((_,i)=>i!==idx));
    setActiveTab(Math.max(0, activeTab >= idx ? activeTab-1 : activeTab));
  };

  const startRename = (idx) => { setRenamingTab(idx); setRenameVal(sheets[idx].name); };
  const finishRename = () => { if(renameVal.trim()) updateSheet(renamingTab, {name:renameVal.trim()}); setRenamingTab(null); };

  const addRow = () => updateSheet(activeTab, {rows:[...sheet.rows,{id:makeId(),cells:sheet.cols.map(()=>"")}]});
  const addCol = () => {
    const name = `Column ${sheet.cols.length+1}`;
    updateSheet(activeTab, {cols:[...sheet.cols,name], rows:sheet.rows.map(r=>({...r,cells:[...r.cells,""]}))});
  };

  const startEdit = (ri, ci) => { setEditingCell(`${ri}-${ci}`); setEditVal(sheet.rows[ri].cells[ci]); };
  const finishEdit = (ri, ci) => {
    const newRows = sheet.rows.map((r,i) => i===ri ? {...r,cells:r.cells.map((c,j)=>j===ci?editVal:c)} : r);
    updateSheet(activeTab, {rows:newRows});
    setEditingCell(null);
  };

  const deleteRow = (ri) => updateSheet(activeTab, {rows:sheet.rows.filter((_,i)=>i!==ri)});

  const handleFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const ext = file.name.split('.').pop().toLowerCase();

    if (ext === 'csv') {
      Papa.parse(file, {
        complete: (res) => {
          const data = res.data.filter(row => row.some(c => c?.toString().trim()));
          if (data.length < 1) return;
          const cols = data[0].map(c => c?.toString() || "Column");
          const rows = data.slice(1).map(r => ({id:makeId(), cells:cols.map((_,i)=>r[i]?.toString()||"")}));
          updateSheet(activeTab, {cols, rows});
        }
      });
    } else if (['xlsx','xls'].includes(ext)) {
      const reader = new FileReader();
      reader.onload = (ev) => {
        const wb = XLSX.read(ev.target.result, {type:'array'});
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws, {header:1});
        const filtered = data.filter(row => row.some(c => c?.toString().trim()));
        if (filtered.length < 1) return;
        const cols = filtered[0].map(c => c?.toString() || "Column");
        const rows = filtered.slice(1).map(r => ({id:makeId(), cells:cols.map((_,i)=>r[i]?.toString()||"")}));
        updateSheet(activeTab, {cols, rows});
      };
      reader.readAsArrayBuffer(file);
    }
    e.target.value = '';
  };

  const typeColors = {revenue:C.success, expense:C.warn, custom:C.mid};
  const typeLabels = {revenue:"Revenue", expense:"Expense", custom:"Custom"};

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
        <div>
          <h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:0}}>Spreadsheets</h1>
          <p style={{fontSize:13,color:C.light,margin:"4px 0 0"}}>Your data lives here. Feeds into Dashboard and AI Coach.</p>
        </div>
      </div>

      {/* Tab bar */}
      <div style={{display:"flex",alignItems:"center",gap:4,marginBottom:16,flexWrap:"wrap"}}>
        {sheets.map((s,i) => (
          <div key={s.id} style={{display:"flex",alignItems:"center",gap:0}}>
            {renamingTab===i ? (
              <div style={{display:"flex",alignItems:"center",background:C.white,border:`2px solid ${C.brand}`,borderRadius:8,overflow:"hidden"}}>
                <input value={renameVal} onChange={e=>setRenameVal(e.target.value)} onKeyDown={e=>e.key==="Enter"&&finishRename()} autoFocus style={{padding:"8px 12px",border:"none",outline:"none",fontSize:13,width:120}}/>
                <button onClick={finishRename} style={{padding:"8px",border:"none",background:"none",cursor:"pointer"}}><Check size={14} color={C.brand}/></button>
              </div>
            ) : (
              <button
                onClick={()=>setActiveTab(i)}
                onDoubleClick={()=>startRename(i)}
                style={{padding:"8px 16px",borderRadius:8,border:i===activeTab?`2px solid ${C.brand}`:`1px solid ${C.faint}`,background:i===activeTab?C.brandLight:C.white,color:i===activeTab?C.brand:C.mid,fontSize:13,fontWeight:i===activeTab?600:400,cursor:"pointer",display:"flex",alignItems:"center",gap:6}}
              >
                <span style={{width:8,height:8,borderRadius:4,background:typeColors[s.type]}}/>
                {s.name}
                {sheets.length>1 && <X size={12} color={C.light} onClick={e=>{e.stopPropagation();deleteSheet(i)}} style={{cursor:"pointer"}}/>}
              </button>
            )}
          </div>
        ))}
        <button onClick={addSheet} style={{padding:"8px 12px",borderRadius:8,border:`1px dashed ${C.light}`,background:"none",color:C.light,fontSize:13,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}>
          <Plus size={14}/> Add Sheet
        </button>
      </div>

      {/* Toolbar */}
      {sheet && (
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:12,flexWrap:"wrap"}}>
          <button onClick={addRow} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Plus size={13}/>Row</button>
          <button onClick={addCol} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Plus size={13}/>Column</button>
          <button onClick={()=>fileRef.current?.click()} style={{padding:"7px 14px",borderRadius:8,border:`1px solid ${C.faint}`,background:C.white,fontSize:12,fontWeight:600,color:C.mid,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}><Upload size={13}/>Upload CSV / XLSX</button>
          <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} style={{display:"none"}}/>
          <div style={{marginLeft:"auto",display:"flex",alignItems:"center",gap:6}}>
            <span style={{fontSize:12,color:C.light}}>Type:</span>
            <select value={sheet.type} onChange={e=>updateSheet(activeTab,{type:e.target.value})} style={{padding:"6px 10px",borderRadius:6,border:`1px solid ${C.faint}`,fontSize:12,color:C.mid,background:C.white}}>
              <option value="revenue">Revenue</option>
              <option value="expense">Expense</option>
              <option value="custom">Custom</option>
            </select>
          </div>
        </div>
      )}

      {/* Grid */}
      {sheet && (
        <Card style={{overflow:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
            <thead>
              <tr style={{background:C.faint}}>
                <th style={{padding:"10px 12px",textAlign:"left",fontWeight:600,color:C.light,fontSize:11,width:40}}>#</th>
                {sheet.cols.map((col,ci) => (
                  <th key={ci} style={{padding:"10px 12px",textAlign:"left",fontWeight:600,color:C.mid,fontSize:12,minWidth:100,borderLeft:`1px solid ${C.faint}`}}>{col}</th>
                ))}
                <th style={{width:36,borderLeft:`1px solid ${C.faint}`}}/>
              </tr>
            </thead>
            <tbody>
              {sheet.rows.map((row,ri) => (
                <tr key={row.id} style={{borderTop:`1px solid ${C.faint}`}}>
                  <td style={{padding:"8px 12px",color:C.light,fontSize:11}}>{ri+1}</td>
                  {row.cells.map((cell,ci) => (
                    <td key={ci} style={{padding:0,borderLeft:`1px solid ${C.faint}`}} onClick={()=>startEdit(ri,ci)}>
                      {editingCell===`${ri}-${ci}` ? (
                        <input value={editVal} onChange={e=>setEditVal(e.target.value)} onBlur={()=>finishEdit(ri,ci)} onKeyDown={e=>{if(e.key==="Enter")finishEdit(ri,ci);if(e.key==="Tab"){e.preventDefault();finishEdit(ri,ci);if(ci<sheet.cols.length-1)startEdit(ri,ci+1);else if(ri<sheet.rows.length-1)startEdit(ri+1,0);}}} autoFocus style={{width:"100%",padding:"8px 12px",border:"none",outline:"none",background:C.brandLight,fontSize:13,fontFamily:"inherit",boxSizing:"border-box"}}/>
                      ) : (
                        <div style={{padding:"8px 12px",minHeight:20,cursor:"text",color:cell?C.dark:C.light}}>{cell||"—"}</div>
                      )}
                    </td>
                  ))}
                  <td style={{borderLeft:`1px solid ${C.faint}`,textAlign:"center"}}>
                    <button onClick={()=>deleteRow(ri)} style={{background:"none",border:"none",cursor:"pointer",padding:4,opacity:0.4}}><Trash2 size={13} color={C.danger}/></button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {sheet.rows.length===0 && <div style={{padding:32,textAlign:"center",color:C.light,fontSize:13}}>No data yet. Add rows or upload a file.</div>}
        </Card>
      )}

      <div style={{marginTop:12,fontSize:12,color:C.light}}>Double-click a tab name to rename. Revenue & Expense sheets auto-feed into your Dashboard.</div>
    </div>
  );
}

/* ════════════════════════════════════════════
   COACH PAGE
   ════════════════════════════════════════════ */
function CoachPage({tier,profile,month,apiKey}) {
  const d = MONTHS[month];
  const [messages, setMessages] = useState([{role:"assistant",content:buildGreeting(profile,d)}]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const endRef = useRef(null);
  const inputRef = useRef(null);

  useEffect(()=>{endRef.current?.scrollIntoView({behavior:"smooth"})},[messages]);

  const send = async () => {
    const text = input.trim(); if(!text||loading) return;
    const userMsg = {role:"user",content:text};
    const next = [...messages,userMsg];
    setMessages(next); setInput(""); setLoading(true);
    if(!apiKey) { setMessages(p=>[...p,{role:"assistant",content:"I need a Claude API key to work. Go to Settings and paste your key in the API Key field."}]); setLoading(false); return; }
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages",{
        method:"POST",headers:{"Content-Type":"application/json","x-api-key":apiKey,"anthropic-version":"2023-06-01","anthropic-dangerous-direct-browser-access":"true"},
        body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,system:buildPrompt(profile,d),messages:next.map(m=>({role:m.role,content:m.content}))}),
      });
      const data = await res.json();
      if(data.error) { setMessages(p=>[...p,{role:"assistant",content:`API error: ${data.error.message}. Check your API key in Settings.`}]); setLoading(false); return; }
      const reply = data.content?.map(b=>b.text||"").join("\n")||"Connection issue — try again.";
      setMessages(p=>[...p,{role:"assistant",content:reply}]);
    } catch { setMessages(p=>[...p,{role:"assistant",content:"Connection issue — try again."}]); }
    setLoading(false);
  };

  if(tier==="starter") return (
    <div style={{display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",height:"100%",minHeight:500,textAlign:"center",padding:40}}>
      <div style={{width:64,height:64,borderRadius:16,background:C.brandLight,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:20}}><Lock size={28} color={C.brand}/></div>
      <h2 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>AI Business Coach</h2>
      <p style={{fontSize:14,color:C.mid,margin:"0 0 24px",maxWidth:400}}>Get a personal business consultant powered by AI. It diagnoses your problems, references your actual data, and gives you multiple action plans with tradeoffs.</p>
      <div style={{display:"flex",gap:12}}>
        <Card style={{padding:"20px 24px",textAlign:"center",border:`2px solid ${C.brand}`}}>
          <div style={{fontSize:13,fontWeight:700,color:C.brand}}>Growth</div>
          <div style={{fontSize:28,fontWeight:800,color:C.dark,margin:"4px 0"}}>₱1,499<span style={{fontSize:13,fontWeight:400,color:C.light}}>/mo</span></div>
          <div style={{fontSize:12,color:C.mid}}>AI Coach + 3 channels</div>
        </Card>
        <Card style={{padding:"20px 24px",textAlign:"center"}}>
          <div style={{fontSize:13,fontWeight:700,color:C.purple}}>Pro</div>
          <div style={{fontSize:28,fontWeight:800,color:C.dark,margin:"4px 0"}}>₱2,999<span style={{fontSize:13,fontWeight:400,color:C.light}}>/mo</span></div>
          <div style={{fontSize:12,color:C.mid}}>Everything + team access</div>
        </Card>
      </div>
    </div>
  );

  return (
    <div style={{display:"flex",flexDirection:"column",height:"calc(100vh - 64px)"}}>
      <div style={{padding:"16px 0 12px",borderBottom:`1px solid ${C.faint}`,display:"flex",alignItems:"center",gap:10}}>
        <div style={{width:32,height:32,borderRadius:8,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:13}}>O</div>
        <div>
          <div style={{fontWeight:700,fontSize:15,color:C.dark}}>OVAL Coach</div>
          <div style={{fontSize:11,color:C.light}}>AI Business Advisor · {d.label}</div>
        </div>
      </div>

      <div style={{flex:1,overflowY:"auto",padding:"16px 0 8px",display:"flex",flexDirection:"column",gap:12}}>
        {messages.map((m,i) => (
          <div key={i} style={{display:"flex",justifyContent:m.role==="user"?"flex-end":"flex-start"}}>
            <div style={{maxWidth:"80%",padding:"12px 16px",borderRadius:14,background:m.role==="user"?C.brand:C.faint,color:m.role==="user"?C.white:C.dark,fontSize:13.5,lineHeight:1.6,whiteSpace:"pre-wrap",borderBottomRightRadius:m.role==="user"?4:14,borderBottomLeftRadius:m.role==="user"?14:4}}>{m.content}</div>
          </div>
        ))}
        {loading && <div style={{display:"flex"}}><div style={{padding:"12px 16px",borderRadius:14,borderBottomLeftRadius:4,background:C.faint,display:"flex",alignItems:"center",gap:8}}><Loader2 size={16} color={C.brand} className="spin"/><span style={{fontSize:13,color:C.light}}>Thinking...</span></div></div>}
        <div ref={endRef}/>
      </div>

      <div style={{padding:"12px 0 4px",borderTop:`1px solid ${C.faint}`}}>
        <div style={{display:"flex",gap:8,alignItems:"flex-end"}}>
          <textarea value={input} onChange={e=>setInput(e.target.value)} onKeyDown={e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();send()}}} placeholder="Ask about your business..." rows={1} style={{flex:1,resize:"none",border:`1px solid ${C.faint}`,borderRadius:10,padding:"10px 14px",fontSize:13.5,lineHeight:1.5,fontFamily:"inherit",outline:"none",background:C.bg,color:C.dark,maxHeight:120}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>
          <button onClick={send} disabled={!input.trim()||loading} style={{width:40,height:40,borderRadius:10,border:"none",background:input.trim()&&!loading?C.brand:C.faint,cursor:input.trim()&&!loading?"pointer":"default",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}><Send size={16} color={input.trim()&&!loading?C.white:C.light}/></button>
        </div>
        <div style={{textAlign:"center",marginTop:8,fontSize:11,color:C.light}}>Powered by Claude · Not financial or legal advice</div>
      </div>

      <style>{`.spin{animation:spin 1s linear infinite}@keyframes spin{to{transform:rotate(360deg)}}`}</style>
    </div>
  );
}

/* ════════════════════════════════════════════
   SETTINGS PAGE
   ════════════════════════════════════════════ */
function SettingsPage({profile,setProfile,tier,setTier,apiKey,setApiKey}) {
  const [saved,setSaved] = useState(false);
  const save = () => { setSaved(true); setTimeout(()=>setSaved(false),2000); };

  const field = (label,key,multi) => (
    <div style={{marginBottom:20}}>
      <label style={{display:"block",fontSize:13,fontWeight:600,color:C.dark,marginBottom:6}}>{label}</label>
      {multi ? (
        <textarea value={profile[key]} onChange={e=>setProfile(p=>({...p,[key]:e.target.value}))} rows={3} style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",resize:"vertical",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>
      ) : (
        <input value={profile[key]} onChange={e=>setProfile(p=>({...p,[key]:e.target.value}))} style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>
      )}
    </div>
  );

  return (
    <div style={{maxWidth:560}}>
      <h1 style={{fontSize:22,fontWeight:700,color:C.dark,margin:"0 0 4px"}}>Settings</h1>
      <p style={{fontSize:13,color:C.light,margin:"0 0 24px"}}>Your business profile powers the AI Coach's understanding of your business.</p>

      <Card style={{padding:24,marginBottom:24}}>
        <h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 20px"}}>Business Profile</h2>
        {field("Owner Name","ownerName")}
        {field("Business Name","businessName")}
        {field("Business Description","description",true)}
        <div style={{marginBottom:20}}>
          <label style={{display:"block",fontSize:13,fontWeight:600,color:C.dark,marginBottom:6}}>Custom Instructions for AI Coach</label>
          <textarea value={profile.instructions} onChange={e=>setProfile(p=>({...p,instructions:e.target.value}))} rows={3} placeholder="e.g. I'm a solo operator, prioritize low-cost solutions. I prefer Taglish responses." style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"inherit",resize:"vertical",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>
          <p style={{fontSize:12,color:C.light,margin:"6px 0 0"}}>These instructions are included in every AI Coach conversation.</p>
        </div>
        <button onClick={save} style={{padding:"10px 24px",borderRadius:8,border:"none",background:saved?C.success:C.brand,color:C.white,fontWeight:600,fontSize:14,cursor:"pointer",transition:"background 0.2s"}}>{saved?"Saved ✓":"Save Changes"}</button>
      </Card>

      <Card style={{padding:24,marginBottom:24}}>
        <h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 8px"}}>AI Coach API Key</h2>
        <p style={{fontSize:12,color:C.light,margin:"0 0 16px"}}>Paste your Claude API key to power the AI Coach. Get one at <a href="https://console.anthropic.com/" target="_blank" rel="noopener" style={{color:C.brand}}>console.anthropic.com</a></p>
        <input value={apiKey} onChange={e=>setApiKey(e.target.value)} type="password" placeholder="sk-ant-..." style={{width:"100%",padding:"10px 14px",borderRadius:8,border:`1px solid ${C.faint}`,fontSize:13,fontFamily:"monospace",outline:"none",boxSizing:"border-box"}} onFocus={e=>e.target.style.borderColor=C.brand} onBlur={e=>e.target.style.borderColor=C.faint}/>
        <p style={{fontSize:12,color:C.light,margin:"6px 0 0"}}>{apiKey ? "✓ Key set — AI Coach is active" : "No key set — AI Coach will prompt you to add one"}</p>
      </Card>

      <Card style={{padding:24}}>
        <h2 style={{fontSize:16,fontWeight:700,color:C.dark,margin:"0 0 16px"}}>Plan</h2>
        <div style={{display:"flex",gap:12}}>
          {Object.entries(TIERS).map(([k,t]) => (
            <button key={k} onClick={()=>setTier(k)} style={{flex:1,padding:"16px",borderRadius:10,border:tier===k?`2px solid ${t.color}`:`1px solid ${C.faint}`,background:tier===k?(k==="growth"?C.brandLight:k==="pro"?C.purpleLight:C.faint):C.white,cursor:"pointer",textAlign:"center"}}>
              <div style={{fontSize:13,fontWeight:700,color:t.color}}>{t.label}</div>
              <div style={{fontSize:20,fontWeight:800,color:C.dark,margin:"4px 0"}}>{t.price}<span style={{fontSize:12,fontWeight:400,color:C.light}}>/mo</span></div>
              {tier===k && <div style={{fontSize:11,fontWeight:600,color:t.color,marginTop:4}}>Current plan</div>}
            </button>
          ))}
        </div>
        <p style={{fontSize:12,color:C.light,margin:"12px 0 0"}}>Switch tiers to preview how the app changes. AI Coach unlocks on Growth and Pro.</p>
      </Card>
    </div>
  );
}

/* ════════════════════════════════════════════
   MAIN APP
   ════════════════════════════════════════════ */
export default function App() {
  const [view, setView] = useState("landing");
  const [page, setPage] = useState("dashboard");
  const [month, setMonth] = useState("june");
  const [tier, setTier] = useState("growth");
  const [profile, setProfile] = useState({ownerName:"Boss",businessName:"Malunggay Chips PH",description:"I sell malunggay chips on TikTok Shop. Single product, multiple flavors. Small home-based production. One helper.",instructions:""});
  const [sheets, setSheets] = useState(DEFAULT_SHEETS);
  const [apiKey, setApiKey] = useState("");

  if (view === "landing") return <LandingPage onEnter={()=>setView("app")}/>;

  const navItems = [
    {id:"dashboard",label:"Dashboard",icon:LayoutDashboard},
    {id:"sheets",label:"Spreadsheets",icon:Table2},
    {id:"coach",label:"AI Coach",icon:MessageCircle,locked:tier==="starter"},
    {id:"settings",label:"Settings",icon:Settings},
  ];

  return (
    <div style={{display:"flex",minHeight:"100vh",fontFamily:"-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif"}}>
      {/* Sidebar */}
      <div style={{width:220,background:C.white,borderRight:`1px solid ${C.faint}`,display:"flex",flexDirection:"column",flexShrink:0,position:"sticky",top:0,height:"100vh"}}>
        <div style={{padding:"20px 20px 24px",display:"flex",alignItems:"center",gap:10}}>
          <div style={{width:32,height:32,borderRadius:8,background:C.brand,display:"flex",alignItems:"center",justifyContent:"center",color:C.white,fontWeight:800,fontSize:14}}>O</div>
          <span style={{fontWeight:700,fontSize:18,color:C.dark}}>OVAL</span>
        </div>
        <nav style={{flex:1,padding:"0 12px"}}>
          {navItems.map(item => (
            <button key={item.id} onClick={()=>setPage(item.id)} style={{width:"100%",display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:8,border:"none",background:page===item.id?C.brandLight:"transparent",color:page===item.id?C.brand:C.mid,fontSize:14,fontWeight:page===item.id?600:400,cursor:"pointer",marginBottom:4,textAlign:"left"}}>
              <item.icon size={18}/>
              <span style={{flex:1}}>{item.label}</span>
              {item.locked && <Lock size={13} color={C.light}/>}
            </button>
          ))}
        </nav>
        <div style={{padding:"16px 20px",borderTop:`1px solid ${C.faint}`}}>
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <div style={{width:8,height:8,borderRadius:4,background:TIERS[tier].color}}/>
            <span style={{fontSize:12,fontWeight:600,color:C.mid}}>{TIERS[tier].label} Plan</span>
            <span style={{fontSize:11,color:C.light,marginLeft:"auto"}}>{TIERS[tier].price}/mo</span>
          </div>
          <button onClick={()=>setView("landing")} style={{marginTop:10,fontSize:12,color:C.light,background:"none",border:"none",cursor:"pointer",padding:0}}>← View Landing Page</button>
        </div>
      </div>

      {/* Content */}
      <div style={{flex:1,background:C.bg,padding:"24px 32px 48px",overflowY:"auto"}}>
        {page==="dashboard" && <DashboardPage month={month} setMonth={setMonth} profile={profile}/>}
        {page==="sheets" && <SpreadsheetPage sheets={sheets} setSheets={setSheets}/>}
        {page==="coach" && <CoachPage tier={tier} profile={profile} month={month} apiKey={apiKey}/>}
        {page==="settings" && <SettingsPage profile={profile} setProfile={setProfile} tier={tier} setTier={setTier} apiKey={apiKey} setApiKey={setApiKey}/>}
      </div>
    </div>
  );
}
