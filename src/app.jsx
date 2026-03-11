import { useState, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  LineChart, Line, BarChart, Bar, AreaChart, Area,
  PieChart, Pie, Cell, RadarChart, Radar, PolarGrid,
  PolarAngleAxis, PolarRadiusAxis,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer
} from "recharts";

/* ── PALETTE ─────────────────────────────────────────────────────────────── */
const C = {
  bg:"#0b0d10", surface:"#111418", panel:"#161b22", border:"#222a36",
  gold:"#d4a843", goldDim:"#7a5e1a", amber:"#f08020",
  teal:"#2ec4b6", red:"#e05252", green:"#4ade80", blue:"#4a9eff",
  muted:"#4e5a70", text:"#e8eaf0", textDim:"#8b93a8",
};

/* ── COLUMN SCHEMAS ───────────────────────────────────────────────────────── */
const SCHEMAS = {
  business:  ["month","revenue","profit","expenses","roi"],
  employee:  ["name","department","performance_score","attendance","attrition_risk"],
  sales:     ["month","actual_sales","forecast_sales"],
  customer:  ["segment","count","clv","churn_risk"],
  expense:   ["category","budget","actual"],
  inventory: ["product","stock","reorder_point","turnover","status"],
};

/* ── SAMPLE TEMPLATE DATA ─────────────────────────────────────────────────── */
const SAMPLE_DATA = {
  business: [
    {month:"Jan",revenue:4.2,profit:1.1,expenses:3.1,roi:26},
    {month:"Feb",revenue:3.9,profit:0.9,expenses:3.0,roi:23},
    {month:"Mar",revenue:5.1,profit:1.6,expenses:3.5,roi:31},
    {month:"Apr",revenue:4.7,profit:1.4,expenses:3.3,roi:30},
    {month:"May",revenue:5.8,profit:2.0,expenses:3.8,roi:34},
    {month:"Jun",revenue:6.2,profit:2.3,expenses:3.9,roi:37},
  ],
  employee: [
    {name:"Alice Chen",department:"Tech",performance_score:97,attendance:98,attrition_risk:"Low"},
    {name:"Marcus Webb",department:"Sales",performance_score:89,attendance:94,attrition_risk:"Low"},
    {name:"Priya Sharma",department:"Finance",performance_score:84,attendance:91,attrition_risk:"Medium"},
    {name:"James Okafor",department:"Ops",performance_score:71,attendance:79,attrition_risk:"High"},
    {name:"Sofia Diaz",department:"Mktg",performance_score:88,attendance:95,attrition_risk:"Low"},
  ],
  sales: [
    {month:"Jan",actual_sales:4.2,forecast_sales:""},
    {month:"Feb",actual_sales:3.9,forecast_sales:""},
    {month:"Mar",actual_sales:5.1,forecast_sales:""},
    {month:"Apr",actual_sales:"",forecast_sales:5.5},
    {month:"May",actual_sales:"",forecast_sales:6.0},
    {month:"Jun",actual_sales:"",forecast_sales:6.8},
  ],
  customer: [
    {segment:"VIP",count:1200,clv:8500,churn_risk:"Low"},
    {segment:"Loyal",count:2800,clv:3200,churn_risk:"Low"},
    {segment:"At Risk",count:1800,clv:1400,churn_risk:"High"},
    {segment:"New",count:2500,clv:600,churn_risk:"Medium"},
    {segment:"Dormant",count:1700,clv:200,churn_risk:"High"},
  ],
  expense: [
    {category:"Payroll",budget:4.5,actual:4.3},
    {category:"Marketing",budget:1.2,actual:1.5},
    {category:"Operations",budget:2.0,actual:1.9},
    {category:"Tech",budget:0.9,actual:0.8},
    {category:"Logistics",budget:1.1,actual:1.3},
  ],
  inventory: [
    {product:"Widget A",stock:1240,reorder_point:300,turnover:4.2,status:"OK"},
    {product:"Widget B",stock:87,reorder_point:200,turnover:8.1,status:"LOW"},
    {product:"Module X",stock:432,reorder_point:150,turnover:3.3,status:"OK"},
    {product:"Unit Y",stock:23,reorder_point:100,turnover:9.7,status:"CRIT"},
  ],
};

/* ── TABS ─────────────────────────────────────────────────────────────────── */
const TABS = [
  {id:"business",  label:"Business",  icon:"◈", color:C.gold},
  {id:"employee",  label:"Workforce", icon:"◎", color:C.teal},
  {id:"sales",     label:"Sales",     icon:"◆", color:C.blue},
  {id:"customer",  label:"Customers", icon:"◉", color:C.amber},
  {id:"expense",   label:"Finance",   icon:"◇", color:C.green},
  {id:"inventory", label:"Inventory", icon:"◐", color:C.red},
];

/* ── UTILS ────────────────────────────────────────────────────────────────── */
const downloadTemplate = (moduleId) => {
  const ws = XLSX.utils.json_to_sheet(SAMPLE_DATA[moduleId]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, moduleId);
  ws["!cols"] = SCHEMAS[moduleId].map(() => ({ wch: 20 }));
  XLSX.writeFile(wb, `template_${moduleId}.xlsx`);
};

const parseFile = (file) => new Promise((resolve, reject) => {
  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const ext = file.name.split(".").pop().toLowerCase();
      const wb = ext === "csv"
        ? XLSX.read(e.target.result, { type: "string" })
        : XLSX.read(new Uint8Array(e.target.result), { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      resolve(XLSX.utils.sheet_to_json(ws, { defval: null }));
    } catch { reject(new Error("Could not parse file.")); }
  };
  reader.onerror = () => reject(new Error("File read error."));
  file.name.split(".").pop().toLowerCase() === "csv"
    ? reader.readAsText(file)
    : reader.readAsArrayBuffer(file);
});

const normalize = (rows) =>
  rows.map(r => Object.fromEntries(
    Object.entries(r).map(([k,v]) => [k.toLowerCase().trim().replace(/\s+/g,"_"), v])
  ));

  const cleanData = (rows) => {

  // remove completely empty rows
  let cleaned = rows.filter(row =>
    Object.values(row).some(v => v !== null && v !== "" && v !== undefined)
  );

  // remove duplicates
  const unique = [];
  const seen = new Set();

  cleaned.forEach(row => {
    const key = JSON.stringify(row);
    if (!seen.has(key)) {
      seen.add(key);
      unique.push(row);
    }
  });

  // handle null values and convert numbers
  const finalData = unique.map(row => {
    let obj = {};

    for (let key in row) {
      let value = row[key];

      // trim strings
      if (typeof value === "string") {
        value = value.trim();
      }

      // convert numeric strings
      if (!isNaN(value) && value !== "") {
        value = Number(value);
      }

      // handle null values
      if (value === null || value === "" || value === undefined) {
        value = 0;  // default replacement
      }

      obj[key] = value;
    }

    return obj;
  });

  return finalData;
};

const validate = (rows, moduleId) => {
  if (!rows?.length) return { ok:false, msg:"File appears to be empty." };
  const keys = Object.keys(rows[0]).map(k=>k.toLowerCase().trim().replace(/\s+/g,"_"));
  const missing = SCHEMAS[moduleId].filter(r => !keys.includes(r));
  if (missing.length) return { ok:false, msg:`Missing columns: ${missing.join(", ")}` };
  return { ok:true };
};

/* ── ATOMS ────────────────────────────────────────────────────────────────── */
const KPICard = ({ label, value, sub, delta, accent }) => (
  <div style={{
    background:C.surface, border:`1px solid ${C.border}`,
    borderTop:`2px solid ${accent||C.gold}`, borderRadius:6, padding:"16px 18px",
  }}>
    <div style={{color:C.muted,fontSize:10,letterSpacing:"0.12em",textTransform:"uppercase",marginBottom:5}}>{label}</div>
    <div style={{color:C.text,fontSize:24,fontFamily:"'DM Mono',monospace",fontWeight:600,lineHeight:1}}>{value}</div>
    {sub && <div style={{color:C.muted,fontSize:11,marginTop:3}}>{sub}</div>}
    {delta !== undefined && delta !== null && (
      <div style={{marginTop:6,color:delta>=0?C.green:C.red,fontSize:11,fontFamily:"'DM Mono',monospace"}}>
        {delta>=0?"▲":"▼"} {Math.abs(delta).toFixed(1)}%
      </div>
    )}
  </div>
);

const SHead = ({title, sub}) => (
  <div style={{marginBottom:18}}>
    <div style={{display:"flex",alignItems:"center",gap:10}}>
      <div style={{width:3,height:18,background:C.gold,borderRadius:2}}/>
      <h2 style={{margin:0,color:C.text,fontSize:15,fontFamily:"'Bebas Neue',cursive",letterSpacing:"0.1em"}}>{title}</h2>
    </div>
    {sub && <div style={{color:C.muted,fontSize:10,marginTop:3,marginLeft:13}}>{sub}</div>}
  </div>
);

const Badge = ({v}) => {
  const m = {Low:[C.green,"#1a3426"],Medium:[C.amber,"#3a2a10"],High:[C.red,"#3a1a1a"],
    OK:[C.green,"#1a3426"],LOW:[C.amber,"#3a2a10"],WARN:[C.amber,"#3a2a10"],CRIT:[C.red,"#3a1a1a"]};
  const [fg,bg] = m[v]||[C.muted,C.panel];
  return <span style={{background:bg,color:fg,padding:"2px 7px",borderRadius:3,fontSize:10,
    fontFamily:"'DM Mono',monospace",border:`1px solid ${fg}44`}}>{v}</span>;
};

const CT = ({active,payload,label}) => {
  if (!active||!payload?.length) return null;
  return (
    <div style={{background:C.panel,border:`1px solid ${C.border}`,borderRadius:4,padding:"8px 12px",fontSize:12}}>
      <div style={{color:C.muted,fontSize:10,marginBottom:4}}>{label}</div>
      {payload.map((p,i)=>(
        <div key={i} style={{color:p.color||C.text,fontFamily:"'DM Mono',monospace"}}>{p.name}: {p.value}</div>
      ))}
    </div>
  );
};

/* ── UPLOAD PANEL ─────────────────────────────────────────────────────────── */
const UploadPanel = ({ moduleId, onData, accent }) => {
  const [drag,  setDrag]  = useState(false);
  const [msg,   setMsg]   = useState(null);
  const [busy,  setBusy]  = useState(false);

  const handle = useCallback(async (file) => {
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();
    if (!["xlsx","xls","csv"].includes(ext)) {
      setMsg({ok:false, text:"Only .xlsx, .xls, or .csv files accepted."}); return;
    }
    setBusy(true); setMsg(null);
    try {
      const raw  = await parseFile(file);
      const norm = normalize(raw);
      const clean = cleanData(norm);
      const chk  = validate(clean, moduleId);
      if (!chk.ok) { setMsg({ok:false, text:chk.msg}); setBusy(false); return; }
      setMsg({ok:true, text:`✓ ${clean.length} rows loaded — rendering charts…`});
      setTimeout(() => onData(clean), 700);
    } catch(e) { setMsg({ok:false, text:e.message}); }
    setBusy(false);
  }, [moduleId, onData]);

  const schema = SCHEMAS[moduleId];
  const label  = moduleId.charAt(0).toUpperCase() + moduleId.slice(1);

  return (
    <div style={{maxWidth:660, margin:"0 auto", padding:"16px 0"}}>
      <SHead title={`Upload ${label} Data`} sub={`Expected columns: ${schema.join("  ·  ")}`} />

      {/* Drop Zone */}
      <div
        onDragOver={e=>{e.preventDefault();setDrag(true)}}
        onDragLeave={()=>setDrag(false)}
        onDrop={e=>{e.preventDefault();setDrag(false);handle(e.dataTransfer.files[0])}}
        onClick={()=>document.getElementById(`fi-${moduleId}`).click()}
        style={{
          border:`2px dashed ${drag?accent:C.border}`,
          borderRadius:8, padding:"52px 24px", textAlign:"center",
          background:drag?`${accent}0a`:C.surface,
          cursor:"pointer", transition:"all 0.2s", marginBottom:14,
        }}
      >
        <input id={`fi-${moduleId}`} type="file" accept=".xlsx,.xls,.csv"
          style={{display:"none"}} onChange={e=>handle(e.target.files[0])} />
        <div style={{fontSize:38, marginBottom:12, opacity:0.35}}>📂</div>
        <div style={{color:C.text,fontSize:15,fontWeight:600,marginBottom:6}}>
          Drop your Excel or CSV file here
        </div>
        <div style={{color:C.muted,fontSize:12}}>or click to browse · .xlsx · .xls · .csv</div>
        {busy && <div style={{marginTop:14,color:accent,fontSize:12,fontFamily:"'DM Mono',monospace",letterSpacing:"0.08em"}}>
          ◌ Parsing…
        </div>}
      </div>

      {/* Status message */}
      {msg && (
        <div style={{
          padding:"10px 14px", borderRadius:5, marginBottom:14, fontSize:12,
          background:msg.ok?"#1a3426":"#3a1a1a",
          border:`1px solid ${msg.ok?C.green:C.red}44`,
          color:msg.ok?C.green:C.red,
          fontFamily:"'DM Mono',monospace",
        }}>{msg.text}</div>
      )}

      {/* Template download */}
      <div style={{
        display:"flex", alignItems:"center", justifyContent:"space-between",
        background:C.panel, border:`1px solid ${C.border}`, borderRadius:6,
        padding:"14px 18px", marginBottom:14,
      }}>
        <div>
          <div style={{color:C.text,fontSize:13,fontWeight:500,marginBottom:2}}>Download Template</div>
          <div style={{color:C.muted,fontSize:11}}>Sample .xlsx with correct headers and example rows</div>
        </div>
        <button onClick={e=>{e.stopPropagation();downloadTemplate(moduleId)}} style={{
          background:`${accent}15`, border:`1px solid ${accent}50`,
          color:accent, padding:"8px 18px", borderRadius:5, fontSize:11,
          fontFamily:"'DM Mono',monospace", cursor:"pointer", fontWeight:500,
          transition:"all 0.15s", whiteSpace:"nowrap",
        }}
          onMouseEnter={e=>e.target.style.background=`${accent}28`}
          onMouseLeave={e=>e.target.style.background=`${accent}15`}
        >⬇ template_{moduleId}.xlsx</button>
      </div>

      {/* Column guide */}
      <div style={{background:C.panel,border:`1px solid ${C.border}`,borderLeft:`3px solid ${accent}`,borderRadius:5,padding:"12px 16px"}}>
        <div style={{color:accent,fontSize:10,letterSpacing:"0.1em",marginBottom:8,fontWeight:600}}>REQUIRED COLUMNS</div>
        <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
          {schema.map(col=>(
            <span key={col} style={{
              background:C.surface, border:`1px solid ${C.border}`,
              color:C.textDim, padding:"3px 10px", borderRadius:4,
              fontSize:11, fontFamily:"'DM Mono',monospace",
            }}>{col}</span>
          ))}
        </div>
        <div style={{color:C.muted,fontSize:10,marginTop:10}}>
          Column names are case-insensitive. Extra columns are ignored.
        </div>
      </div>
    </div>
  );
};

/* ── MODULE CHART VIEWS ───────────────────────────────────────────────────── */

const BusinessCharts = ({ data }) => {
  const sum = k => data.reduce((s,r)=>s+(+r[k]||0),0).toFixed(1);
  const avg = k => (data.reduce((s,r)=>s+(+r[k]||0),0)/data.length).toFixed(1);
  return (
    <div>
      <SHead title="Business Performance" sub={`${data.length} periods · from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Total Revenue"  value={`$${sum("revenue")}M`}  accent={C.gold}  />
        <KPICard label="Total Profit"   value={`$${sum("profit")}M`}   accent={C.green} />
        <KPICard label="Total Expenses" value={`$${sum("expenses")}M`} accent={C.red}   />
        <KPICard label="Avg ROI"        value={`${avg("roi")}%`}       accent={C.teal}  />
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20,marginBottom:12}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>REVENUE · PROFIT · EXPENSES</div>
        <ResponsiveContainer width="100%" height={220}>
          <AreaChart data={data}>
            <defs>
              <linearGradient id="gRev" x1="0" y1="0" x2="0" y2="1">
                <stop offset="5%"  stopColor={C.gold} stopOpacity={0.35}/>
                <stop offset="95%" stopColor={C.gold} stopOpacity={0}/>
              </linearGradient>
            </defs>
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis dataKey="month"    tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis                    tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <Tooltip content={<CT/>}/>
            <Legend wrapperStyle={{fontSize:11,color:C.muted}}/>
            <Area type="monotone" dataKey="revenue"  name="Revenue"  stroke={C.gold}  fill="url(#gRev)" strokeWidth={2}/>
            <Line type="monotone" dataKey="profit"   name="Profit"   stroke={C.teal}  strokeWidth={2} dot={false}/>
            <Line type="monotone" dataKey="expenses" name="Expenses" stroke={C.red}   strokeWidth={2} dot={false}/>
          </AreaChart>
        </ResponsiveContainer>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>ROI BY PERIOD</div>
        <ResponsiveContainer width="100%" height={150}>
          <BarChart data={data}>
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis dataKey="month" tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <Tooltip content={<CT/>}/>
            <Bar dataKey="roi" name="ROI %" fill={C.gold} radius={[3,3,0,0]}/>
          </BarChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
};

const EmployeeCharts = ({ data }) => {
  const avg = k => (data.reduce((s,r)=>s+(+r[k]||0),0)/data.length).toFixed(1);
  const highRisk = data.filter(r=>r.attrition_risk==="High").length;
  const depts = [...new Set(data.map(r=>r.department))];
  const deptData = depts.map(d=>{
    const rows = data.filter(r=>r.department===d);
    return { dept:d, avg_score:+(rows.reduce((s,r)=>s+(+r.performance_score||0),0)/rows.length).toFixed(1), count:rows.length };
  });
  return (
    <div>
      <SHead title="Workforce Performance & Attendance" sub={`${data.length} employees from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Employees"       value={data.length}          accent={C.teal}  />
        <KPICard label="Avg Performance" value={`${avg("performance_score")}%`} accent={C.gold}  />
        <KPICard label="Avg Attendance"  value={`${avg("attendance")}%`}        accent={C.blue}  />
        <KPICard label="High Attrition Risk" value={highRisk}                   accent={C.red}   />
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20,marginBottom:12}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>EMPLOYEE SCORECARD</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:560}}>
            <thead>
              <tr style={{borderBottom:`1px solid ${C.border}`}}>
                {["Name","Department","Performance","Attendance","Risk"].map(h=>(
                  <th key={h} style={{textAlign:"left",padding:"7px 10px",color:C.muted,fontSize:9,letterSpacing:"0.1em"}}>{h.toUpperCase()}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.map((e,i)=>(
                <tr key={i} style={{borderBottom:`1px solid ${C.border}22`}}
                  onMouseEnter={ev=>ev.currentTarget.style.background=C.panel}
                  onMouseLeave={ev=>ev.currentTarget.style.background="transparent"}>
                  <td style={{padding:"9px 10px",color:C.text,fontWeight:500}}>{e.name}</td>
                  <td style={{padding:"9px 10px",color:C.textDim}}>{e.department}</td>
                  <td style={{padding:"9px 10px"}}>
                    <div style={{display:"flex",alignItems:"center",gap:8}}>
                      <div style={{width:70,height:4,background:C.border,borderRadius:2}}>
                        <div style={{width:`${Math.min(100,+e.performance_score||0)}%`,height:"100%",borderRadius:2,
                          background:(+e.performance_score||0)>88?C.green:(+e.performance_score||0)>74?C.gold:C.red}}/>
                      </div>
                      <span style={{fontFamily:"'DM Mono',monospace",fontSize:11}}>{e.performance_score}</span>
                    </div>
                  </td>
                  <td style={{padding:"9px 10px",fontFamily:"'DM Mono',monospace",color:C.textDim}}>{e.attendance}%</td>
                  <td style={{padding:"9px 10px"}}><Badge v={e.attrition_risk}/></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>AVG SCORE BY DEPARTMENT</div>
        <ResponsiveContainer width="100%" height={160}>
          <BarChart data={deptData}>
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis dataKey="dept" tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis domain={[0,100]} tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <Tooltip content={<CT/>}/>
            <Bar dataKey="avg_score" name="Avg Score" fill={C.teal} radius={[3,3,0,0]}/>
          </BarChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
};

const SalesCharts = ({ data }) => {
  const totalA = data.reduce((s,r)=>s+(+r.actual_sales||0),0).toFixed(1);
  const totalF = data.reduce((s,r)=>s+(+r.forecast_sales||0),0).toFixed(1);
  return (
    <div>
      <SHead title="Sales Forecasting & Trend Analysis" sub={`${data.length} periods from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Total Actuals"  value={`$${totalA}M`} accent={C.gold} />
        <KPICard label="Total Forecast" value={`$${totalF}M`} accent={C.teal} />
        <KPICard label="Periods"        value={data.length}   accent={C.blue} />
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:4}}>ACTUALS + FORECAST ($M)</div>
        <div style={{color:C.muted,fontSize:9,marginBottom:12}}>Dashed line = forecast values</div>
        <ResponsiveContainer width="100%" height={260}>
          <AreaChart data={data}>
            <defs>
              <linearGradient id="gAct2" x1="0" y1="0" x2="0" y2="1">
                <stop offset="5%"  stopColor={C.gold} stopOpacity={0.35}/>
                <stop offset="95%" stopColor={C.gold} stopOpacity={0}/>
              </linearGradient>
              <linearGradient id="gFrc2" x1="0" y1="0" x2="0" y2="1">
                <stop offset="5%"  stopColor={C.teal} stopOpacity={0.25}/>
                <stop offset="95%" stopColor={C.teal} stopOpacity={0}/>
              </linearGradient>
            </defs>
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis dataKey="month" tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <Tooltip content={<CT/>}/>
            <Legend wrapperStyle={{fontSize:11,color:C.muted}}/>
            <Area type="monotone" dataKey="actual_sales"   name="Actual"   stroke={C.gold} fill="url(#gAct2)" strokeWidth={2.5} connectNulls/>
            <Area type="monotone" dataKey="forecast_sales" name="Forecast" stroke={C.teal} fill="url(#gFrc2)" strokeWidth={2.5} strokeDasharray="6 3" connectNulls/>
          </AreaChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
};

const CustomerCharts = ({ data }) => {
  const PIE_COLORS = [C.gold,C.teal,C.red,C.blue,C.muted,C.amber,C.green];
  const totalCust = data.reduce((s,r)=>s+(+r.count||0),0);
  const avgCLV    = (data.reduce((s,r)=>s+(+r.clv||0),0)/data.length).toFixed(0);
  const highChurn = data.filter(r=>r.churn_risk==="High").length;
  return (
    <div>
      <SHead title="Customer Segmentation & Retention" sub={`${data.length} segments from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Total Customers" value={totalCust.toLocaleString()} accent={C.teal}/>
        <KPICard label="Avg CLV"         value={`$${Number(avgCLV).toLocaleString()}`} accent={C.gold}/>
        <KPICard label="High-Churn Segs" value={highChurn} accent={C.red}/>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1.4fr",gap:12,marginBottom:12}}>
        <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
          <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>SEGMENT SHARE</div>
          <ResponsiveContainer width="100%" height={200}>
            <PieChart>
              <Pie data={data} cx="50%" cy="50%" innerRadius={50} outerRadius={80}
                   dataKey="count" nameKey="segment" paddingAngle={3}>
                {data.map((_,i)=><Cell key={i} fill={PIE_COLORS[i%PIE_COLORS.length]}/>)}
              </Pie>
              <Tooltip content={<CT/>}/>
              <Legend wrapperStyle={{fontSize:10,color:C.muted}}/>
            </PieChart>
          </ResponsiveContainer>
        </div>
        <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
          <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>CLV BY SEGMENT</div>
          <ResponsiveContainer width="100%" height={200}>
            <BarChart data={data}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
              <XAxis dataKey="segment" tick={{fill:C.muted,fontSize:10}} axisLine={false} tickLine={false}/>
              <YAxis tick={{fill:C.muted,fontSize:10}} axisLine={false} tickLine={false}/>
              <Tooltip content={<CT/>}/>
              <Bar dataKey="clv" name="Avg CLV $" fill={C.gold} radius={[3,3,0,0]}/>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:16}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:10}}>CHURN RISK BY SEGMENT</div>
        <div style={{display:"flex",gap:10,flexWrap:"wrap"}}>
          {data.map((s,i)=>(
            <div key={i} style={{background:C.panel,border:`1px solid ${C.border}`,borderRadius:5,padding:"10px 14px",minWidth:130}}>
              <div style={{color:C.textDim,fontSize:11,marginBottom:4}}>{s.segment}</div>
              <div style={{color:PIE_COLORS[i%PIE_COLORS.length],fontFamily:"'DM Mono',monospace",fontSize:14,fontWeight:600,marginBottom:6}}>
                {(+s.count||0).toLocaleString()}
              </div>
              <Badge v={s.churn_risk}/>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};

const ExpenseCharts = ({ data }) => {
  const tBudget  = data.reduce((s,r)=>s+(+r.budget||0),0).toFixed(1);
  const tActual  = data.reduce((s,r)=>s+(+r.actual||0),0).toFixed(1);
  const over     = data.filter(r=>(+r.actual||0)>(+r.budget||0));
  const variance = ((+tActual)-(+tBudget)).toFixed(2);
  return (
    <div>
      <SHead title="Expense & Budget Optimization" sub={`${data.length} categories from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Total Budget"  value={`$${tBudget}M`}  accent={C.gold}/>
        <KPICard label="Actual Spend"  value={`$${tActual}M`}  accent={C.amber}/>
        <KPICard label="Over Budget"   value={`${over.length} cats`} accent={C.red}/>
        <KPICard label="Net Variance"  value={`${variance>=0?"+":""}${variance}M`} accent={+variance<=0?C.green:C.red}/>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20,marginBottom:12}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>BUDGET VS ACTUAL ($M)</div>
        <ResponsiveContainer width="100%" height={220}>
          <BarChart data={data} barGap={4}>
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis dataKey="category" tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <Tooltip content={<CT/>}/>
            <Legend wrapperStyle={{fontSize:11,color:C.muted}}/>
            <Bar dataKey="budget" name="Budget" fill={C.border}  radius={[3,3,0,0]}/>
            <Bar dataKey="actual" name="Actual" fill={C.gold}    radius={[3,3,0,0]}/>
          </BarChart>
        </ResponsiveContainer>
      </div>
      {over.length > 0 && (
        <div style={{background:C.surface,border:`1px solid ${C.border}`,borderLeft:`3px solid ${C.red}`,borderRadius:6,padding:16}}>
          <div style={{color:C.red,fontSize:10,fontWeight:600,letterSpacing:"0.1em",marginBottom:10}}>⚠ OVER-BUDGET CATEGORIES</div>
          {over.map((r,i)=>(
            <div key={i} style={{display:"flex",justifyContent:"space-between",padding:"7px 0",borderBottom:`1px solid ${C.border}22`,fontSize:12}}>
              <span style={{color:C.text}}>{r.category}</span>
              <span style={{color:C.red,fontFamily:"'DM Mono',monospace"}}>+${((+r.actual||0)-(+r.budget||0)).toFixed(2)}M over budget</span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

const InventoryCharts = ({ data }) => {
  const crit     = data.filter(r=>r.status==="CRIT"||r.status==="LOW").length;
  const avgTurn  = (data.reduce((s,r)=>s+(+r.turnover||0),0)/data.length).toFixed(1);
  const maxStock = Math.max(...data.map(r=>+r.stock||0));
  return (
    <div>
      <SHead title="Supply Chain & Inventory Management" sub={`${data.length} SKUs from your file`} />
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12,marginBottom:20}}>
        <KPICard label="Total SKUs"    value={data.length}  accent={C.teal}/>
        <KPICard label="Avg Turnover"  value={`${avgTurn}x`} accent={C.gold}/>
        <KPICard label="Critical/Low"  value={crit}         accent={C.red}/>
        <KPICard label="OK Items"      value={data.filter(r=>r.status==="OK").length} accent={C.green}/>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20,marginBottom:12}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>STOCK LEVELS vs REORDER POINT</div>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,minWidth:520}}>
            <thead>
              <tr style={{borderBottom:`1px solid ${C.border}`}}>
                {["Product","Stock Level","Reorder Point","Turnover","Status"].map(h=>(
                  <th key={h} style={{textAlign:"left",padding:"7px 10px",color:C.muted,fontSize:9,letterSpacing:"0.1em"}}>{h.toUpperCase()}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.map((item,i)=>(
                <tr key={i} style={{borderBottom:`1px solid ${C.border}22`}}
                  onMouseEnter={ev=>ev.currentTarget.style.background=C.panel}
                  onMouseLeave={ev=>ev.currentTarget.style.background="transparent"}>
                  <td style={{padding:"9px 10px",color:C.text,fontWeight:500}}>{item.product}</td>
                  <td style={{padding:"9px 10px"}}>
                    <div style={{display:"flex",alignItems:"center",gap:8}}>
                      <div style={{width:70,height:4,background:C.border,borderRadius:2}}>
                        <div style={{width:`${Math.min(100,((+item.stock||0)/maxStock)*100)}%`,height:"100%",borderRadius:2,
                          background:item.status==="CRIT"?C.red:item.status==="LOW"||item.status==="WARN"?C.amber:C.green}}/>
                      </div>
                      <span style={{fontFamily:"'DM Mono',monospace",fontSize:11}}>{(+item.stock||0).toLocaleString()}</span>
                    </div>
                  </td>
                  <td style={{padding:"9px 10px",fontFamily:"'DM Mono',monospace",color:C.textDim}}>{item.reorder_point}</td>
                  <td style={{padding:"9px 10px",fontFamily:"'DM Mono',monospace",color:C.textDim}}>{item.turnover}</td>
                  <td style={{padding:"9px 10px"}}><Badge v={item.status}/></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
      <div style={{background:C.surface,border:`1px solid ${C.border}`,borderRadius:6,padding:20}}>
        <div style={{color:C.muted,fontSize:10,letterSpacing:"0.1em",marginBottom:12}}>TURNOVER RATE BY PRODUCT</div>
        <ResponsiveContainer width="100%" height={Math.max(150, data.length * 32)}>
          <BarChart data={data} layout="vertical">
            <CartesianGrid strokeDasharray="3 3" stroke={C.border}/>
            <XAxis type="number" tick={{fill:C.muted,fontSize:11}} axisLine={false} tickLine={false}/>
            <YAxis type="category" dataKey="product" tick={{fill:C.muted,fontSize:10}} axisLine={false} tickLine={false} width={80}/>
            <Tooltip content={<CT/>}/>
            <Bar dataKey="turnover" name="Turnover x/yr" fill={C.teal} radius={[0,3,3,0]}/>
          </BarChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
};

const CHARTS = {
  business: BusinessCharts,
  employee: EmployeeCharts,
  sales:    SalesCharts,
  customer: CustomerCharts,
  expense:  ExpenseCharts,
  inventory:InventoryCharts,
};

/* ── ROOT ─────────────────────────────────────────────────────────────────── */
export default function App() {
  const [active,   setActive]   = useState("business");
  const [datasets, setDatasets] = useState({});

  const handleData = useCallback((id, rows) =>
    setDatasets(p => ({...p, [id]:rows})), []);

  const clearModule = (id) =>
    setDatasets(p => { const n={...p}; delete n[id]; return n; });

  const tab      = TABS.find(t=>t.id===active);
  const data     = datasets[active];
  const ChartView = CHARTS[active];
  const loadedCount = Object.keys(datasets).length;

  return (
    <div style={{background:C.bg,minHeight:"100vh",fontFamily:"'DM Sans','Segoe UI',sans-serif",color:C.text}}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Bebas+Neue&family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600&display=swap');
        * { box-sizing:border-box; }
        ::-webkit-scrollbar { width:5px; height:5px; }
        ::-webkit-scrollbar-track { background:${C.bg}; }
        ::-webkit-scrollbar-thumb { background:${C.border}; border-radius:3px; }
        body { margin:0; }
      `}</style>

      {/* HEADER */}
      <header style={{
        background:C.surface, borderBottom:`1px solid ${C.border}`,
        padding:"0 24px", display:"flex", alignItems:"center",
        justifyContent:"space-between", height:54,
        position:"sticky", top:0, zIndex:100,
      }}>
        <div style={{display:"flex",alignItems:"center",gap:12}}>
          <div style={{
            width:30,height:30,borderRadius:4,
            background:`linear-gradient(135deg,${C.gold},${C.amber})`,
            display:"flex",alignItems:"center",justifyContent:"center",
            fontSize:13,fontWeight:700,color:"#0b0d10",
          }}>BI</div>
          <div>
            <div style={{fontFamily:"'Bebas Neue',cursive",fontSize:16,letterSpacing:"0.12em",lineHeight:1}}>
              ENTERPRISE ANALYTICS
            </div>
            <div style={{fontSize:9,color:C.muted,letterSpacing:"0.14em"}}>EXCEL-POWERED MANAGEMENT PLATFORM</div>
          </div>
        </div>

        <div style={{display:"flex",alignItems:"center",gap:16}}>
          {/* dots showing loaded modules */}
          <div style={{display:"flex",gap:5,alignItems:"center"}}>
            {TABS.map(t=>(
              <div key={t.id} title={`${t.label}: ${datasets[t.id]?`${datasets[t.id].length} rows`:"not loaded"}`} style={{
                width:8,height:8,borderRadius:"50%",
                background:datasets[t.id]?t.color:C.border,
                transition:"background 0.3s", cursor:"help",
              }}/>
            ))}
          </div>
          <div style={{
            background:C.panel, border:`1px solid ${C.border}`, borderRadius:4,
            padding:"4px 10px", fontSize:10, fontFamily:"'DM Mono',monospace",
            color: loadedCount===6?C.green:loadedCount>0?C.gold:C.muted,
          }}>
            {loadedCount}/6 MODULES
          </div>
        </div>
      </header>

      {/* NAV */}
      <nav style={{
        background:C.surface, borderBottom:`1px solid ${C.border}`,
        padding:"0 24px", display:"flex", gap:1, overflowX:"auto",
      }}>
        {TABS.map(t=>(
          <button key={t.id} onClick={()=>setActive(t.id)} style={{
            background:active===t.id?C.panel:"transparent",
            border:"none",
            borderBottom:active===t.id?`2px solid ${t.color}`:"2px solid transparent",
            color:active===t.id?t.color:C.muted,
            padding:"11px 15px", fontSize:10,
            fontFamily:"'DM Sans',sans-serif", fontWeight:500,
            letterSpacing:"0.08em", cursor:"pointer",
            display:"flex", alignItems:"center", gap:5,
            whiteSpace:"nowrap", transition:"all 0.15s",
          }}>
            <span style={{fontSize:12}}>{t.icon}</span>
            {t.label.toUpperCase()}
            {datasets[t.id] && (
              <span style={{
                background:t.color,color:C.bg,
                fontSize:8,padding:"1px 5px",borderRadius:10,
                fontFamily:"'DM Mono',monospace",fontWeight:700,
              }}>{datasets[t.id].length}</span>
            )}
          </button>
        ))}
      </nav>

      {/* MAIN */}
      <main style={{padding:"22px 40px",width:"100vw"}}> 
        {data ? (
          <>
            <div style={{display:"flex",justifyContent:"flex-end",marginBottom:12}}>
              <button onClick={()=>clearModule(active)} style={{
                background:"transparent", border:`1px solid ${C.border}`,
                color:C.muted, padding:"5px 14px", borderRadius:4, fontSize:11,
                cursor:"pointer", fontFamily:"'DM Mono',monospace", transition:"all 0.15s",
              }}
                onMouseEnter={e=>e.target.style.borderColor=C.red}
                onMouseLeave={e=>e.target.style.borderColor=C.border}
              >✕ Clear &amp; Re-upload</button>
            </div>
            <ChartView data={data} />
          </>
        ) : (
          <UploadPanel moduleId={active} onData={(rows)=>handleData(active,rows)} accent={tab.color} />
        )}
      </main>

      {/* FOOTER */}
      <footer style={{
        borderTop:`1px solid ${C.border}`, padding:"10px 24px",
        display:"flex", justifyContent:"space-between", marginTop:24,
      }}>
        <div style={{color:C.muted,fontSize:9,letterSpacing:"0.1em"}}>
          ENTERPRISE ANALYTICS · EXCEL INPUT EDITION
        </div>
        <div style={{color:C.muted,fontSize:9,letterSpacing:"0.1em"}}>
          .XLSX · .XLS · .CSV SUPPORTED
        </div>
      </footer>
    </div>
  );
}