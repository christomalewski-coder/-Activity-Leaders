
import React, {useEffect, useMemo, useState} from "react";
import {createRoot} from "react-dom/client";
import * as XLSX from "xlsx";
import {RefreshCw, Trophy, Target, DollarSign, Flame, Users, Medal, Quote, Handshake, PhoneCall} from "lucide-react";
import "./style.css";

const excelPath="/master-pipeline.xlsx";
const goalsPath="/sales-goals.json";
const activityPath="/activity-kpis.json";
const boardAddsPath="/board-adds.json";

const money=n=>(Number(n)||0).toLocaleString("en-US",{style:"currency",currency:"USD",maximumFractionDigits:0});
const pct=n=>`${Math.round((Number(n)||0)*100)}%`;
const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));

function normalizePerson(v,sheet){
  const s=String(v||sheet||"").trim().toLowerCase();
  if(s.includes("chris")) return "Chris";
  if(s.includes("karla")||s==="kb") return "Karla";
  if(s.includes("bob")) return "Bob";
  if(s.includes("jay")) return "Jay";
  if(s.includes("simran")) return "Simran";
  if(s.includes("sid")||s.includes("sidharth")) return "Sidharth";
  if(s.includes("inder")) return "Inderpreet";
  if(s.includes("rodrigo")||s.includes("rod")) return "Rodrigo";
  if(s.includes("jeremy")) return "Jeremy";
  return String(sheet||"Unassigned").trim();
}
function parseMoney(v){
  if(v==null||v==="") return 0;
  if(typeof v==="number") return v;
  const m=String(v).replace(/[$,\s]/g,"").match(/-?\d+(\.\d+)?/);
  return m?Number(m[0]):0;
}
function probability(v,status,active){
  if(typeof v==="number") return v>1?v/100:v;
  const t=`${status||""} ${active||""}`.toLowerCase();
  if(/won|awarded|po received|po recieved|sold|signed/.test(t)) return 1;
  if(/lost|dead/.test(t)) return 0;
  if(/negotiat/.test(t)) return .65;
  if(/quoted|submitted|rfp/.test(t)) return .45;
  if(/hold/.test(t)) return .25;
  if(/process|ongoing|on going/.test(t)) return .5;
  return .3;
}
function stage(status,active){
  const t=`${active||""} ${status||""}`.toLowerCase();
  if(/won|awarded|po received|po recieved|sold|signed/.test(t)) return "Won";
  if(/lost|dead/.test(t)) return "Lost/Dead";
  if(/hold/.test(t)) return "On Hold";
  if(/negotiat/.test(t)) return "Negotiation";
  if(/quoted|submitted|rfp/.test(t)) return "Proposal/Quoted";
  return "Active";
}
function parseWorkbook(wb){
  const deals=[];
  wb.SheetNames.forEach(sheetName=>{
    if(sheetName.trim().toLowerCase()==="master") return;
    const rows=XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{header:1,defval:null});
    const hidx=rows.findIndex(row=>row&&row.some(v=>String(v).trim().toUpperCase()==="CLIENT")&&row.some(v=>String(v).trim().toUpperCase()==="COST"));
    if(hidx<0) return;
    const headers=rows[hidx].map(v=>String(v||"").trim());
    const index=name=>headers.findIndex(h=>h.toUpperCase()===name.toUpperCase());
    const i={resource:index("RESOURCE"),status:index("STATUS"),genesis:index("GENESIS"),client:index("CLIENT"),state:index("STATE"),project:index("PROJECT NAME"),description:index("DESCRIPTION"),updates:index("UPDATES"),cost:index("COST"),prob:index("Probability %"),active:index("Active/Dead/Won/Lost")};
    rows.slice(hidx+1).forEach(row=>{
      const client=row[i.client], amount=parseMoney(row[i.cost]);
      if(!client&&!amount) return;
      const stat=row[i.status]||"", act=row[i.active]||"", p=probability(row[i.prob],stat,act);
      deals.push({
        salesperson:normalizePerson(row[i.resource],sheetName), status:String(stat||"").trim(), stage:stage(stat,act),
        genesis:String(row[i.genesis]||"").trim(), client:String(client||"").trim(), state:String(row[i.state]||"").trim(),
        project:String(row[i.project]||"").trim(), description:String(row[i.description]||"").trim(), updates:String(row[i.updates]||"").trim(),
        amount, probability:p, weighted:amount*p, source:"master-pipeline.xlsx"
      });
    });
  });
  return deals;
}
function calcPeople(deals,goals,activity){
  const goalMap=Object.fromEntries((goals.people||[]).map(g=>[g.person,g]));
  const actMap=Object.fromEntries((activity||[]).map(a=>[a.person,a]));
  const names=new Set([...Object.keys(goalMap),...deals.map(d=>d.salesperson)]);
  const people=[...names].map(name=>{
    const ds=deals.filter(d=>d.salesperson===name);
    const g=goalMap[name]||{person:name,annualTarget:0,stretchTarget:0,closedYTD:0,meetingGoalWeekly:5,quoteGoalWeekly:5,role:""};
    const a=actMap[name]||{meetingsThisWeek:0,quotesThisWeek:0,callsThisWeek:0,winsThisWeek:0};
    const wonFromWorkbook=ds.filter(d=>d.stage==="Won").reduce((s,d)=>s+d.amount,0);
    const closed=Math.max(Number(g.closedYTD)||0,wonFromWorkbook);
    const total=ds.reduce((s,d)=>s+d.amount,0), weighted=ds.reduce((s,d)=>s+d.weighted,0);
    const active=ds.filter(d=>!["Won","Lost/Dead"].includes(d.stage)).reduce((s,d)=>s+d.amount,0);
    const hot=ds.filter(d=>d.probability>=.6&&!["Won","Lost/Dead"].includes(d.stage)).reduce((s,d)=>s+d.amount,0);
    const target=Number(g.annualTarget)||0;
    const goalProgress=target?closed/target:0;
    const weightedCoverage=target?weighted/target:0;
    const meetingScore=(a.meetingsThisWeek||0)/(g.meetingGoalWeekly||5);
    const quoteScore=(a.quotesThisWeek||0)/(g.quoteGoalWeekly||5);
    const activityScore=(clamp(meetingScore,0,1)*10)+(clamp(quoteScore,0,1)*10);
    const score=Math.round((clamp(goalProgress,0,1.25)*50)+(clamp(weightedCoverage,0,1.5)*30)+activityScore);
    return {...g,...a,person:name,total,weighted,active,hot,closed,target,goalProgress,weightedCoverage,score,dealCount:ds.length};
  });
  return people.sort((a,b)=>b.score-a.score);
}
function Kpi({icon,label,value,sub}){return <div className="card"><div className="kpiLabel">{icon}{label}</div><div className="kpiValue">{value}</div><div className="kpiSub">{sub}</div></div>}
function App(){
  const [deals,setDeals]=useState([]);
  const [goals,setGoals]=useState({company:{companyTarget:10000000,stretchTarget:25000000},people:[]});
  const [activity,setActivity]=useState([]);
  const [metric,setMetric]=useState("score");
  const [view,setView]=useState("All");
  const [last,setLast]=useState(new Date().toLocaleString());
  async function load(){
    const [buf,goalData,acts,adds]=await Promise.all([
      fetch(excelPath,{cache:"no-store"}).then(r=>r.arrayBuffer()),
      fetch(goalsPath,{cache:"no-store"}).then(r=>r.json()),
      fetch(activityPath,{cache:"no-store"}).then(r=>r.json()).catch(()=>[]),
      fetch(boardAddsPath,{cache:"no-store"}).then(r=>r.json()).catch(()=>[])
    ]);
    const wb=XLSX.read(buf,{type:"array",cellDates:true});
    setDeals([...parseWorkbook(wb),...adds]);
    setGoals(goalData); setActivity(acts); setLast(new Date().toLocaleString());
  }
  useEffect(()=>{load().catch(console.error); const id=setInterval(()=>load().catch(console.error),300000); return()=>clearInterval(id)},[]);
  const people=useMemo(()=>calcPeople(deals,goals,activity),[deals,goals,activity]);
  const sortedPeople=useMemo(()=>[...people].sort((a,b)=>(b[metric]||0)-(a[metric]||0)),[people,metric]);
  const filtered=view==="All"?deals:deals.filter(d=>d.salesperson===view);
  const activeDeals=deals.filter(d=>!["Won","Lost/Dead"].includes(d.stage));
  const wonDeals=deals.filter(d=>d.stage==="Won");
  const companyTarget=Number(goals.company?.companyTarget)||10000000;
  const companyStretch=Number(goals.company?.stretchTarget)||25000000;
  const closed=people.reduce((s,p)=>s+p.closed,0), weighted=deals.reduce((s,d)=>s+d.weighted,0), total=deals.reduce((s,d)=>s+d.amount,0);
  const companyProgress=closed/companyTarget;
  const maxMetric=Math.max(...sortedPeople.map(p=>p[metric]||0),1);
  const topDeals=[...activeDeals].sort((a,b)=>b.weighted-a.weighted).slice(0,10);
  const stages=["Won","Negotiation","Proposal/Quoted","Active","On Hold","Lost/Dead"].map(name=>({name,count:deals.filter(d=>d.stage===name).length,total:deals.filter(d=>d.stage===name).reduce((s,d)=>s+d.amount,0)}));
  return <div className="screen">
    <div className="topbar">
      <div><div className="eyebrow">{goals.company?.theme||"Office Sales League"}</div><h1>IKIO Sales League Dashboard</h1><div className="subline">TV-ready scoreboard with sales goals, pipeline, weighted forecast, weekly meetings, weekly quotes, and competitive scoring.</div></div>
      <div className="controlRow">
        <select value={metric} onChange={e=>setMetric(e.target.value)}>
          <option value="score">Rank by Gamified Score</option><option value="closed">Rank by Closed Revenue</option><option value="weighted">Rank by Weighted Forecast</option><option value="total">Rank by Total Pipeline</option><option value="dealCount">Rank by Deal Count</option>
        </select>
        <select value={view} onChange={e=>setView(e.target.value)}><option>All</option>{people.map(p=><option key={p.person}>{p.person}</option>)}</select>
        <button onClick={()=>load()}><RefreshCw size={15}/> Refresh</button>
      </div>
    </div>
    <div className="goalBar">
      <div className="goalTitle">Company Target: {money(companyTarget)}</div>
      <div className="goalMeter"><div style={{width:`${clamp(companyProgress*100,2,100)}%`}}/></div>
      <div className="goalRight">{pct(companyProgress)} to target<br/>Stretch: {money(companyStretch)}</div>
    </div>
    <div className="kpiGrid">
      <Kpi icon={<Trophy size={16}/>} label="Closed / Won" value={money(closed)} sub={`${wonDeals.length} wins tracked`} />
      <Kpi icon={<Target size={16}/>} label="Weighted Forecast" value={money(weighted)} sub="Probability-adjusted pipeline" />
      <Kpi icon={<DollarSign size={16}/>} label="Total Quoted" value={money(total)} sub={`${deals.length} total opportunities`} />
      <Kpi icon={<Flame size={16}/>} label="Active Pipeline" value={money(activeDeals.reduce((s,d)=>s+d.amount,0))} sub={`${activeDeals.length} active deals`} />
      <Kpi icon={<Handshake size={16}/>} label="Meetings This Week" value={people.reduce((s,p)=>s+(p.meetingsThisWeek||0),0)} sub="edit activity-kpis.json" />
      <Kpi icon={<Quote size={16}/>} label="Quotes This Week" value={people.reduce((s,p)=>s+(p.quotesThisWeek||0),0)} sub="edit activity-kpis.json" />
    </div>
    <div className="layout">
      <div className="card">
        <div className="sectionTitle"><h2>Leaderboard</h2><span className="badge">Score = Closed + Forecast + Activity</span></div>
        <div className="leaderRows">
          {sortedPeople.map((p,i)=><div className="leaderRow" key={p.person}>
            <div className={`rank ${i===0?"gold":i===1?"silver":i===2?"bronze":""}`}>{i+1}</div>
            <div><div className="person">{p.person}</div><div className="role">{p.role||"Sales"}</div></div>
            <div><div className="statLabel">Score</div><div className="score">{p.score}</div></div>
            <div><div className="statLabel">Goal Progress</div><div className="money">{p.target?pct(p.goalProgress):"Pending"}</div><div className="progress"><div style={{width:`${clamp(p.goalProgress*100,2,100)}%`}}/></div></div>
            <div><div className="statLabel">Weighted</div><div className="money">{money(p.weighted)}</div></div>
            <div className="hideSmall"><div className="statLabel">Weekly Activity</div><div className="money">{p.meetingsThisWeek||0} mtgs / {p.quotesThisWeek||0} quotes</div><div className="progress"><div style={{width:`${clamp((((p.meetingsThisWeek||0)/(p.meetingGoalWeekly||5)+(p.quotesThisWeek||0)/(p.quoteGoalWeekly||5))/2)*100,2,100)}%`}}/></div></div>
          </div>)}
        </div>
      </div>
      <div className="rightCol">
        <div className="card">
          <div className="sectionTitle"><h2>Stage Snapshot</h2><span className="statLabel">Quoted $</span></div>
          <div className="miniGrid">{stages.map(s=><div className="mini" key={s.name}><div className="miniLabel">{s.name} | {s.count}</div><div className="miniValue">{money(s.total)}</div></div>)}</div>
        </div>
        <div className="card">
          <div className="sectionTitle"><h2>Highest Leverage Deals</h2><span className="statLabel">Top weighted active</span></div>
          <div className="focusList">{topDeals.map((d,i)=><div className="focusItem" key={`${d.client}-${i}`}><div><div className="focusClient">{d.client}</div><div className="focusMeta">{d.salesperson} | {d.stage} | {d.project||d.description||d.genesis}</div></div><div className="money">{money(d.weighted)}</div></div>)}</div>
        </div>
      </div>
    </div>
    <div className="card tableCard">
      <div className="sectionTitle"><h2>{view==="All"?"Top Opportunities":"Opportunities for "+view}</h2><span className="statLabel">Sorted by weighted value</span></div>
      <table><thead><tr><th>Owner</th><th>Client</th><th>Project</th><th>Stage</th><th>Prob.</th><th>Quoted</th><th>Weighted</th></tr></thead>
        <tbody>{[...filtered].sort((a,b)=>b.weighted-a.weighted).slice(0,12).map((d,i)=><tr key={i}><td>{d.salesperson}</td><td>{d.client}</td><td>{d.project||d.description||d.genesis}</td><td>{d.stage}</td><td>{pct(d.probability)}</td><td className="num">{money(d.amount)}</td><td className="num">{money(d.weighted)}</td></tr>)}</tbody>
      </table>
    </div>
    <div className="ticker"><span>{topDeals.map(d=>`${d.salesperson}: ${d.client} | ${money(d.amount)} quoted | ${pct(d.probability)} confidence`).join("    •    ")}</span></div>
    <div className="footer"><div>Data files: public/master-pipeline.xlsx, public/sales-goals.json, public/activity-kpis.json. Last refreshed: {last}</div><div>IKIO Sales League v2</div></div>
  </div>
}
createRoot(document.getElementById("root")).render(<App/>);
