// QualityGuard Pro — Factory QC Platform
// Inspector · GM · Admin views | PDF Export | Excel Export | AppSheet guide
// Libraries: jsPDF + autoTable (CDN), SheetJS/xlsx (CDN)
import { useState, useRef, useEffect } from "react";

// ── CDN loaders ──────────────────────────────────────────────────────────
function useLibraries() {
  const [ready, setReady] = useState(false);
  useEffect(() => {
    let loaded = 0;
    const check = () => { loaded++; if (loaded === 3) setReady(true); };
    if (!window.jspdf) {
      const s1 = document.createElement("script");
      s1.src = "https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js";
      s1.onload = check; document.head.appendChild(s1);
      const s2 = document.createElement("script");
      s2.src = "https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js";
      s2.onload = check; document.head.appendChild(s2);
    } else { check(); check(); }
    if (!window.XLSX) {
      const s3 = document.createElement("script");
      s3.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
      s3.onload = check; document.head.appendChild(s3);
    } else { check(); }
  }, []);
  return ready;
}

// ── DATA ─────────────────────────────────────────────────────────────────
const ITYPES = [
  { id:"fabric",     label:"Fabric Inspection",    icon:"🧵", color:"#E8A045" },
  { id:"cutting",    label:"Cutting Inspection",   icon:"✂️", color:"#4EAFD4" },
  { id:"stitching",  label:"Stitching Inspection", icon:"🪡", color:"#7E6FD8" },
  { id:"embroidery", label:"Embroidery Inspection",icon:"🌸", color:"#D46FA0" },
  { id:"finishing",  label:"Finishing Inspection", icon:"✅", color:"#4BAF7E" },
];
const STAGES  = ["Size Set","Pre-PPM","PPM","Post-PPM","Bulk Production"];
const LEVELS  = ["Inline","Midline","Pre-Final","Final"];
const DLVLS   = ["Critical","Major","Minor"];
const CPS = {
  fabric:    ["Shade variation (roll-to-roll)","Width consistency","GSM/weight check","Shrinkage (warp & weft)","Pilling resistance","Colour fastness","Weave/knit defects","Hand feel","4-point scoring"],
  cutting:   ["Pattern alignment","Size marking","Notch positions","Grain line","Cutting edge quality","Bundle numbering","Fabric utilisation","Fusing quality"],
  stitching: ["SPI count","Seam strength & tension","Stitch type","Seam allowance","Thread colour match","Label placement","Button/snap","Zipper quality","Inseam/outseam","Hem depth"],
  embroidery:["Design placement","Thread colour match","Stitch density","Registration","Bobbin visibility","Jump stitches","Backing quality","Size conformity"],
  finishing: ["Final measurements","Pressing quality","Stain check","Button function","Packing/folding","Hang tag placement","Poly bag/carton","AQL result","Overall workmanship"],
};
const SC = { Pending:"#E8A045", Approved:"#4BAF7E", Rejected:"#E05555", "Revision Needed":"#A87FD4" };

const INIT_RECORDS = [
  { id:"QR-001",date:"2024-05-20",type:"Stitching Inspection",typeId:"stitching",stage:"Inline",level:"Midline",style:"ST-4821",buyer:"H&M",inspector:"Arjun Mehta",status:"Approved",photos:6,defects:[{description:"Stitch skip at side seam",level:"Major",qty:3}],checkpoints:{},notes:"All major checkpoints cleared. Minor stitch skip resolved.",passCount:9,failCount:1,orderQty:"1200",inspectedQty:"80" },
  { id:"QR-002",date:"2024-05-25",type:"Fabric Inspection",typeId:"fabric",stage:"Pre-PPM",level:"Inline",style:"FB-1102",buyer:"Zara",inspector:"Priya Sharma",status:"Pending",photos:4,defects:[],checkpoints:{},notes:"Awaiting shade band approval from buyer.",passCount:7,failCount:2,orderQty:"3000",inspectedQty:"120" },
  { id:"QR-003",date:"2024-05-28",type:"Cutting Inspection",typeId:"cutting",stage:"PPM",level:"Pre-Final",style:"CT-3390",buyer:"Next",inspector:"Rajesh Kumar",status:"Rejected",photos:8,defects:[{description:"Pattern misalignment",level:"Critical",qty:1}],checkpoints:{},notes:"Pattern needs re-checking before cutting resumes.",passCount:5,failCount:3,orderQty:"800",inspectedQty:"60",gmNote:"Critical defect found — halt production until resolved." },
  { id:"QR-004",date:"2024-06-01",type:"Embroidery Inspection",typeId:"embroidery",stage:"Post-PPM",level:"Midline",style:"EM-2210",buyer:"M&S",inspector:"Arjun Mehta",status:"Approved",photos:5,defects:[],checkpoints:{},notes:"Design placement confirmed against approved sample.",passCount:8,failCount:0,orderQty:"2000",inspectedQty:"100" },
  { id:"QR-005",date:"2024-06-02",type:"Finishing Inspection",typeId:"finishing",stage:"Bulk Production",level:"Final",style:"FN-9981",buyer:"Primark",inspector:"Divya Nair",status:"Pending",photos:10,defects:[{description:"Iron marks on collar",level:"Minor",qty:5}],checkpoints:{},notes:"Iron marks visible on collar area — batch 7.",passCount:7,failCount:2,orderQty:"5000",inspectedQty:"200" },
  { id:"QR-006",date:"2024-06-03",type:"Stitching Inspection",typeId:"stitching",stage:"Bulk Production",level:"Final",style:"ST-4821",buyer:"H&M",inspector:"Priya Sharma",status:"Revision Needed",photos:7,defects:[{description:"Thread colour mismatch",level:"Major",qty:2}],checkpoints:{},notes:"Thread colour mismatch in batch 3 only.",passCount:6,failCount:4,gmNote:"Please re-inspect batch 3 separately and resubmit." },
];

// ── TOKENS ───────────────────────────────────────────────────────────────
const T = {
  bg:"#0B0D13",bg2:"#10131C",bg3:"#161922",card:"#161922",
  border:"#1E2235",borderH:"#2A3050",
  text:"#E2E5F0",muted:"#5A6285",dim:"#2E3450",
  blue:"#4EAFD4",green:"#4BAF7E",amber:"#E8A045",red:"#E05555",purple:"#7E6FD8",pink:"#D46FA0",
  font:"'DM Sans','Segoe UI',system-ui,sans-serif",
};

// ── STYLE HELPERS ─────────────────────────────────────────────────────────
const S = {
  app:    {fontFamily:T.font,background:T.bg,minHeight:"100vh",color:T.text,maxWidth:500,margin:"0 auto"},
  hdr:    {background:T.bg2,borderBottom:`1px solid ${T.border}`,padding:"13px 18px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:20},
  body:   {padding:"16px 16px 110px"},
  card:   {background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:15,marginBottom:11},
  lbl:    {fontSize:11,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",color:T.muted,marginBottom:5,display:"block"},
  inp:    {background:T.bg2,border:`1px solid ${T.border}`,borderRadius:8,padding:"10px 12px",fontSize:14,color:T.text,width:"100%",boxSizing:"border-box",outline:"none",colorScheme:"dark"},
  btn:    (c=T.blue)=>({background:c,color:"#fff",border:"none",borderRadius:10,padding:"12px 18px",fontSize:14,fontWeight:700,cursor:"pointer",width:"100%",letterSpacing:"0.02em",transition:"opacity .15s"}),
  btnO:   (c=T.blue)=>({background:"transparent",color:c,border:`1.5px solid ${c}`,borderRadius:10,padding:"11px 18px",fontSize:14,fontWeight:600,cursor:"pointer",width:"100%"}),
  pill:   (c=T.blue)=>({background:`${c}20`,border:`1px solid ${c}44`,borderRadius:8,padding:"6px 12px",cursor:"pointer",fontSize:12,fontWeight:600,color:c,transition:"all .15s"}),
  seg:    (a,c=T.blue)=>({background:a?`${c}20`:"transparent",border:`1px solid ${a?c:T.border}`,borderRadius:8,padding:"7px 13px",fontSize:12,fontWeight:600,color:a?c:T.muted,cursor:"pointer",transition:"all .15s"}),
  badge:  (s)=>({display:"inline-block",padding:"3px 10px",borderRadius:20,fontSize:10,fontWeight:700,letterSpacing:"0.05em",textTransform:"uppercase",background:`${SC[s]||"#888"}20`,color:SC[s]||"#888",border:`1px solid ${SC[s]||"#888"}44`}),
  row:    {display:"flex",gap:10},
  secLbl: {fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",color:T.dim,marginBottom:9},
  nav:    {position:"fixed",bottom:0,left:"50%",transform:"translateX(-50%)",width:"100%",maxWidth:500,background:T.bg2,borderTop:`1px solid ${T.border}`,display:"flex",zIndex:20},
  navBtn: (a)=>({flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:2,background:"none",border:"none",cursor:"pointer",color:a?T.blue:T.dim,fontSize:9,fontWeight:700,letterSpacing:"0.06em",padding:"9px 0",transition:"color .15s"}),
};

// ── SMALL COMPONENTS ──────────────────────────────────────────────────────
function Badge({s}){ return <span style={S.badge(s)}>{s}</span>; }
function Dot({n,a,d}){ return <div style={{width:26,height:26,borderRadius:"50%",display:"flex",alignItems:"center",justifyContent:"center",fontWeight:700,fontSize:11,flexShrink:0,background:d?"#4BAF7E":a?"#4EAFD4":"transparent",color:d||a?"#fff":T.muted,border:d||a?"none":`2px solid ${T.border}`,transition:"all .2s"}}>{d?"✓":n}</div>; }
function Divider({lbl}){ return <div style={{display:"flex",alignItems:"center",gap:8,margin:"6px 0 10px"}}><div style={{flex:1,height:1,background:T.border}}/><span style={{fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",color:T.dim}}>{lbl}</span><div style={{flex:1,height:1,background:T.border}}/></div>; }

// ── PDF EXPORT ────────────────────────────────────────────────────────────
function exportPDF(rec) {
  if (!window.jspdf) { alert("PDF library still loading, try again in a moment."); return; }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({orientation:"portrait",unit:"mm",format:"a4"});
  const W=210, M=14;

  doc.setFillColor(16,19,28); doc.rect(0,0,W,30,"F");
  doc.setTextColor(78,175,212); doc.setFontSize(20); doc.setFont("helvetica","bold");
  doc.text("QualityGuard",M,13);
  doc.setTextColor(160,165,185); doc.setFontSize(8.5); doc.setFont("helvetica","normal");
  doc.text("Factory Quality Inspection Report",M,20);
  doc.setTextColor(90,98,133);
  doc.text(`ID: ${rec.id}   |   Date: ${rec.date}`,W-M,20,{align:"right"});
  const sc=SC[rec.status]||"#888";
  const [r,g,b]=[parseInt(sc.slice(1,3),16),parseInt(sc.slice(3,5),16),parseInt(sc.slice(5,7),16)];
  doc.setFillColor(r,g,b); doc.roundedRect(W-M-28,6,30,10,2,2,"F");
  doc.setTextColor(255,255,255); doc.setFontSize(7.5); doc.setFont("helvetica","bold");
  doc.text(rec.status,W-M-13,12,{align:"center"});

  let y=38;
  doc.setFontSize(8); doc.setFont("helvetica","bold"); doc.setTextColor(90,98,133);
  doc.text("INSPECTION DETAILS",M,y); y+=5;
  doc.autoTable({startY:y,margin:{left:M,right:M},
    body:[["Type",rec.type],["Stage",rec.stage],["Level",rec.level],["Style",rec.style||"—"],["Buyer",rec.buyer||"—"],["Inspector",rec.inspector||"—"],["Order Qty",rec.orderQty||"—"],["Inspected Qty",rec.inspectedQty||"—"]],
    columnStyles:{0:{fontStyle:"bold",cellWidth:50,fillColor:[20,24,36],textColor:[140,150,175]},1:{fillColor:[16,20,30],textColor:[210,215,230]}},
    styles:{fontSize:9.5,cellPadding:2.8,lineColor:[30,35,55],lineWidth:0.3},alternateRowStyles:{fillColor:[18,22,33]},theme:"grid",
  });
  y=doc.lastAutoTable.finalY+9;

  const cps=CPS[rec.typeId]||[];
  if(cps.length){
    doc.setFontSize(8); doc.setFont("helvetica","bold"); doc.setTextColor(90,98,133);
    doc.text("CHECKPOINTS",M,y); y+=5;
    doc.autoTable({startY:y,margin:{left:M,right:M},
      head:[["#","Checkpoint","Result"]],
      body:cps.map((c,i)=>{const v=rec.checkpoints?.[c]||"pending";return[i+1,c,v==="pass"?"✓ PASS":v==="fail"?"✗ FAIL":"— N/A"];}),
      headStyles:{fillColor:[78,175,212],textColor:[255,255,255],fontSize:8.5,fontStyle:"bold"},
      columnStyles:{0:{cellWidth:9},2:{cellWidth:22,halign:"center"}},
      styles:{fontSize:9,cellPadding:2.5,lineColor:[30,35,55],lineWidth:0.3},
      alternateRowStyles:{fillColor:[18,22,33]},bodyStyles:{fillColor:[16,20,30],textColor:[190,196,215]},theme:"grid",
      didParseCell:(d)=>{if(d.section==="body"&&d.column.index===2){if(d.cell.raw.includes("PASS"))d.cell.styles.textColor=[75,175,126];else if(d.cell.raw.includes("FAIL"))d.cell.styles.textColor=[224,85,85];else d.cell.styles.textColor=[90,98,133];}},
    });
    y=doc.lastAutoTable.finalY+9;
  }

  if(rec.defects?.length){
    doc.setFontSize(8); doc.setFont("helvetica","bold"); doc.setTextColor(90,98,133);
    doc.text("DEFECT LOG",M,y); y+=5;
    doc.autoTable({startY:y,margin:{left:M,right:M},
      head:[["#","Description","Level","Qty"]],
      body:rec.defects.map((d,i)=>[i+1,d.description,d.level,d.qty]),
      headStyles:{fillColor:[224,85,85],textColor:[255,255,255],fontSize:8.5,fontStyle:"bold"},
      styles:{fontSize:9,cellPadding:2.5,lineColor:[30,35,55],lineWidth:0.3},
      alternateRowStyles:{fillColor:[18,22,33]},bodyStyles:{fillColor:[16,20,30],textColor:[190,196,215]},theme:"grid",
    });
    y=doc.lastAutoTable.finalY+9;
  }

  if(rec.notes){
    doc.setFontSize(8); doc.setFont("helvetica","bold"); doc.setTextColor(90,98,133);
    doc.text("INSPECTOR NOTES",M,y); y+=5;
    doc.setFillColor(16,20,30); doc.roundedRect(M,y,W-M*2,18,2,2,"F");
    doc.setTextColor(190,196,215); doc.setFont("helvetica","normal"); doc.setFontSize(9);
    doc.text(rec.notes,M+4,y+7,{maxWidth:W-M*2-8});
    y+=24;
  }
  if(rec.gmNote){
    doc.setFillColor(60,40,90); doc.roundedRect(M,y,W-M*2,16,2,2,"F");
    doc.setTextColor(180,160,220); doc.setFontSize(7.5); doc.setFont("helvetica","bold");
    doc.text("GM NOTE",M+4,y+5);
    doc.setFont("helvetica","normal"); doc.setFontSize(9); doc.setTextColor(200,185,240);
    doc.text(rec.gmNote,M+4,y+12,{maxWidth:W-M*2-8});
  }

  doc.setDrawColor(30,35,55); doc.line(M,284,W-M,284);
  doc.setFontSize(7.5); doc.setTextColor(70,80,110);
  doc.text("QualityGuard Pro — Confidential Quality Inspection Report",M,289);
  doc.text(`Generated: ${new Date().toLocaleString("en-IN")}`,W-M,289,{align:"right"});
  doc.save(`${rec.id}_${rec.style||"report"}.pdf`);
}

// ── EXCEL EXPORT ──────────────────────────────────────────────────────────
function exportExcel(records, sortBy="date") {
  if (!window.XLSX) { alert("Excel library still loading, try again in a moment."); return; }
  const XLSX = window.XLSX;
  const wb = XLSX.utils.book_new();
  const sorted = [...records].sort((a,b)=>{
    if(sortBy==="date")      return new Date(b.date)-new Date(a.date);
    if(sortBy==="style")     return (a.style||"").localeCompare(b.style||"");
    if(sortBy==="inspector") return (a.inspector||"").localeCompare(b.inspector||"");
    if(sortBy==="buyer")     return (a.buyer||"").localeCompare(b.buyer||"");
    if(sortBy==="status")    return (a.status||"").localeCompare(b.status||"");
    return 0;
  });

  // Sheet 1 – Summary
  const ws1 = XLSX.utils.aoa_to_sheet([
    ["QualityGuard Pro — Inspection Summary"],
    [`Generated: ${new Date().toLocaleString("en-IN")}  |  Sorted by: ${sortBy}`],
    [],
    ["Report ID","Date","Type","Stage","Level","Style","Buyer","Inspector","Status","Pass","Fail","Defects","Photos","Notes"],
    ...sorted.map(r=>[r.id,r.date,r.type,r.stage,r.level,r.style||"",r.buyer||"",r.inspector||"",r.status,r.passCount||0,r.failCount||0,r.defects?.length||0,r.photos||0,r.notes||""])
  ]);
  ws1["!cols"]=[10,12,22,14,12,12,12,18,16,8,8,10,8,35].map(w=>({wch:w}));
  ws1["!merges"]=[{s:{r:0,c:0},e:{r:0,c:13}},{s:{r:1,c:0},e:{r:1,c:13}}];
  XLSX.utils.book_append_sheet(wb,"Summary",ws1);

  // Sheet 2 – By Style
  const styleMap={};
  records.forEach(r=>{if(!styleMap[r.style])styleMap[r.style]=[];styleMap[r.style].push(r);});
  const ws2=XLSX.utils.aoa_to_sheet([
    ["Style-wise Summary"],[]
    ,["Style","Buyer","Total","Approved","Pending","Rejected","Total Defects","Latest Date"],
    ...Object.entries(styleMap).map(([st,rs])=>[st,rs[0].buyer||"",rs.length,rs.filter(r=>r.status==="Approved").length,rs.filter(r=>r.status==="Pending").length,rs.filter(r=>r.status==="Rejected"||r.status==="Revision Needed").length,rs.reduce((s,r)=>s+(r.defects?.length||0),0),rs.sort((a,b)=>new Date(b.date)-new Date(a.date))[0].date])
  ]);
  ws2["!cols"]=[12,12,10,12,10,12,14,12].map(w=>({wch:w}));
  XLSX.utils.book_append_sheet(wb,"By Style",ws2);

  // Sheet 3 – By Inspector
  const inspMap={};
  records.forEach(r=>{if(!inspMap[r.inspector])inspMap[r.inspector]=[];inspMap[r.inspector].push(r);});
  const ws3=XLSX.utils.aoa_to_sheet([
    ["Inspector Performance"],[]
    ,["Inspector","Reports","Approved","Pending","Rejected","Avg Pass Rate","Total Defects"],
    ...Object.entries(inspMap).map(([insp,rs])=>{
      const tp=rs.reduce((s,r)=>s+(r.passCount||0),0),tf=rs.reduce((s,r)=>s+(r.failCount||0),0);
      return[insp,rs.length,rs.filter(r=>r.status==="Approved").length,rs.filter(r=>r.status==="Pending").length,rs.filter(r=>r.status==="Rejected"||r.status==="Revision Needed").length,tp+tf?Math.round(tp/(tp+tf)*100)+"%":"—",rs.reduce((s,r)=>s+(r.defects?.length||0),0)];
    })
  ]);
  ws3["!cols"]=[20,12,12,10,10,14,14].map(w=>({wch:w}));
  XLSX.utils.book_append_sheet(wb,"By Inspector",ws3);

  // Sheet 4 – Defect Log
  const allD=records.flatMap(r=>(r.defects||[]).map(d=>[r.id,r.date,r.type,r.style||"",r.buyer||"",r.inspector||"",d.description,d.level,d.qty]));
  const ws4=XLSX.utils.aoa_to_sheet([["Defect Log"],[]
    ,["Report ID","Date","Type","Style","Buyer","Inspector","Description","Level","Qty"],...allD]);
  ws4["!cols"]=[10,12,22,12,12,18,30,12,8].map(w=>({wch:w}));
  XLSX.utils.book_append_sheet(wb,"Defect Log",ws4);

  XLSX.writeFile(wb,`QualityGuard_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// ══════════════════════════════════════════════════════════════════════════
// ROOT APP
// ══════════════════════════════════════════════════════════════════════════
export default function App() {
  const libsReady = useLibraries();
  const [role, setRole]     = useState(null);
  const [screen, setScreen] = useState("home");
  const [step, setStep]     = useState(1);
  const [records, setRecords] = useState(INIT_RECORDS);
  const [viewRec, setViewRec] = useState(null);
  const [submitted, setSubmitted] = useState(false);
  const [xlsSort, setXlsSort]   = useState("date");
  const [fStatus, setFStatus]   = useState("All");
  const [fInsp, setFInsp]       = useState("All");
  const [fStyle, setFStyle]     = useState("");
  const [gmNote, setGmNote]     = useState("");
  const [adminTab, setAdminTab] = useState("dashboard");
  const fileRef = useRef();

  const EMPTY_FORM = {type:null,stage:"",level:"",style:"",buyer:"",inspector:"",date:"",orderQty:"",inspectedQty:"",checkpoints:{},defects:[],notes:"",photos:[]};
  const [form, setForm] = useState(EMPTY_FORM);
  const setF = (k,v) => setForm(f=>({...f,[k]:v}));

  const selType = ITYPES.find(t=>t.id===form.type);
  const cpList  = form.type ? CPS[form.type] : [];
  const passN   = cpList.filter(cp=>form.checkpoints[cp]==="pass").length;
  const failN   = cpList.filter(cp=>form.checkpoints[cp]==="fail").length;

  const inspectors = ["All",...new Set(records.map(r=>r.inspector).filter(Boolean))];
  const fRecs = records.filter(r=>{
    if(fStatus!=="All"&&r.status!==fStatus) return false;
    if(fInsp!=="All"&&r.inspector!==fInsp) return false;
    if(fStyle&&!r.style?.toLowerCase().includes(fStyle.toLowerCase())) return false;
    return true;
  });

  const submitReport = () => {
    setRecords(rs=>[{
      id:`QR-${String(Math.floor(Math.random()*9000)+1000)}`,
      date:form.date||new Date().toISOString().slice(0,10),
      type:selType?.label||"",typeId:form.type,
      stage:form.stage,level:form.level,style:form.style,buyer:form.buyer,
      inspector:form.inspector,status:"Pending",
      photos:form.photos.length,defects:form.defects,
      checkpoints:form.checkpoints,notes:form.notes,
      orderQty:form.orderQty,inspectedQty:form.inspectedQty,
      passCount:passN,failCount:failN,
    },...rs]);
    setSubmitted(true);
  };
  const resetForm = () => { setForm(EMPTY_FORM); setStep(1); setSubmitted(false); setScreen("home"); };
  const updStatus = (id,status,note="") => {
    setRecords(rs=>rs.map(r=>r.id===id?{...r,status,gmNote:note}:r));
    setViewRec(v=>v?.id===id?{...v,status,gmNote:note}:v);
  };
  const goDetail = (r) => { setViewRec(r); setScreen("detail"); };
  const fmtD = d => d?new Date(d).toLocaleDateString("en-IN",{day:"2-digit",month:"short",year:"numeric"}):"—";

  // ── RECORD DETAIL ─────────────────────────────────────────────────────
  if(screen==="detail"&&viewRec) return (
    <div style={S.app}>
      <div style={S.hdr}>
        <button style={{background:"none",border:"none",color:T.muted,cursor:"pointer",fontSize:20}} onClick={()=>setScreen("records")}>←</button>
        <span style={{fontSize:13,fontWeight:700}}>{viewRec.id}</span>
        <Badge s={viewRec.status}/>
      </div>
      <div style={S.body}>
        <div style={{fontSize:18,fontWeight:800,marginBottom:2}}>{viewRec.type}</div>
        <div style={{fontSize:12,color:T.muted,marginBottom:14}}>{fmtD(viewRec.date)}</div>
        {[["Style",viewRec.style],["Buyer",viewRec.buyer],["Inspector",viewRec.inspector],["Stage",viewRec.stage],["Level",viewRec.level],["Order Qty",viewRec.orderQty],["Inspected Qty",viewRec.inspectedQty],["Photos",`${viewRec.photos} uploaded`],["Checkpoints",`${viewRec.passCount||0} pass · ${viewRec.failCount||0} fail`],["Defects",`${viewRec.defects?.length||0} logged`]].map(([k,v])=>v?(
          <div key={k} style={{display:"flex",justifyContent:"space-between",padding:"8px 0",borderBottom:`1px solid ${T.border}`,fontSize:13}}>
            <span style={{color:T.muted}}>{k}</span><span style={{fontWeight:600}}>{v}</span>
          </div>
        ):null)}
        {viewRec.defects?.length>0&&<div style={{...S.card,marginTop:14}}>
          <div style={S.secLbl}>Defects</div>
          {viewRec.defects.map((d,i)=>(
            <div key={i} style={{display:"flex",gap:8,padding:"7px 0",borderBottom:`1px solid ${T.border}`,fontSize:12,alignItems:"center"}}>
              <span style={{flex:1}}>{d.description}</span>
              <span style={{color:d.level==="Critical"?T.red:d.level==="Major"?T.amber:T.muted,fontSize:10,fontWeight:700}}>{d.level}</span>
              <span style={{color:T.muted}}>×{d.qty}</span>
            </div>
          ))}
        </div>}
        {viewRec.notes&&<div style={{...S.card,marginTop:12,background:T.bg2}}><div style={S.secLbl}>Notes</div><div style={{fontSize:13,lineHeight:1.6,color:T.text}}>{viewRec.notes}</div></div>}
        {viewRec.gmNote&&<div style={{...S.card,marginTop:12,background:"#1A1028",borderColor:"#7E6FD844"}}><div style={{fontSize:10,color:T.purple,fontWeight:700,letterSpacing:"0.07em",marginBottom:4}}>GM NOTE</div><div style={{fontSize:13,color:"#C8B8F0",lineHeight:1.5}}>{viewRec.gmNote}</div></div>}

        {(role==="gm"||role==="admin")&&viewRec.status==="Pending"&&<div style={{marginTop:18}}>
          <Divider lbl="GM Action"/>
          <textarea style={{...S.inp,minHeight:58,resize:"vertical",marginBottom:10}} placeholder="Add comment (optional)" value={gmNote} onChange={e=>setGmNote(e.target.value)}/>
          <div style={{display:"flex",gap:8,marginBottom:8}}>
            <button style={{...S.btn(T.green),flex:2}} onClick={()=>{updStatus(viewRec.id,"Approved",gmNote);setGmNote("");}}>✓ Approve</button>
            <button style={{...S.btn("#A87FD4"),flex:2}} onClick={()=>{updStatus(viewRec.id,"Revision Needed",gmNote);setGmNote("");}}>↩ Revision</button>
          </div>
          <button style={S.btn(T.red)} onClick={()=>{updStatus(viewRec.id,"Rejected",gmNote);setGmNote("");}}>✗ Reject</button>
        </div>}

        <button style={{...S.btnO(),marginTop:14,opacity:libsReady?1:0.5}} onClick={()=>exportPDF(viewRec)}>
          {libsReady?"⬇ Export PDF Report":"⏳ Loading PDF library…"}
        </button>
      </div>
    </div>
  );

  // ── LOGIN ─────────────────────────────────────────────────────────────
  if(!role) return (
    <div style={{...S.app,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",minHeight:"100vh",padding:"0 22px"}}>
      <div style={{fontSize:30,fontWeight:800,letterSpacing:"-0.02em",marginBottom:2}}>Quality<span style={{color:T.blue}}>Guard</span> <span style={{fontSize:14,fontWeight:400,color:T.muted}}>Pro</span></div>
      <div style={{fontSize:11,color:T.muted,marginBottom:40,letterSpacing:"0.08em",textTransform:"uppercase"}}>Factory QC Platform</div>
      {[{role:"inspector",label:"QC Inspector",icon:"🔍",sub:"File reports · Upload photos · Track status"},{role:"gm",label:"Quality GM",icon:"👔",sub:"Review & approve · Add notes · Monitor KPIs"},{role:"admin",label:"Admin",icon:"⚙️",sub:"Full access · Export PDF & Excel · AppSheet guide"}].map(r=>(
        <div key={r.role} onClick={()=>{setRole(r.role);setScreen("home");}} style={{...S.card,width:"100%",maxWidth:380,cursor:"pointer",display:"flex",alignItems:"center",gap:14,transition:"border-color .15s"}} onMouseEnter={e=>e.currentTarget.style.borderColor=T.blue} onMouseLeave={e=>e.currentTarget.style.borderColor=T.border}>
          <div style={{fontSize:26}}>{r.icon}</div>
          <div style={{flex:1}}><div style={{fontSize:15,fontWeight:700}}>{r.label}</div><div style={{fontSize:12,color:T.muted}}>{r.sub}</div></div>
          <div style={{color:T.dim,fontSize:18}}>›</div>
        </div>
      ))}
    </div>
  );

  // ══════════════════════════════════════════════════════════════════════
  // INSPECTOR
  // ══════════════════════════════════════════════════════════════════════
  if(role==="inspector") {
    const STEPS=["Type & Details","Checkpoints","Defects","Photos & Submit"];

    if(screen==="new") {
      if(submitted) return (
        <div style={{...S.app,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",minHeight:"100vh",padding:"40px 20px",textAlign:"center"}}>
          <div style={{fontSize:56,marginBottom:14}}>📬</div>
          <div style={{fontSize:20,fontWeight:800,marginBottom:6}}>Report Submitted!</div>
          <div style={{fontSize:13,color:T.muted,marginBottom:24,lineHeight:1.6}}>Sent to Quality GM for approval.</div>
          <div style={{...S.card,width:"100%",textAlign:"left"}}>
            {[["Type",selType?.label],["Stage",form.stage],["Level",form.level],["Style",form.style],["Inspector",form.inspector],["Checkpoints",`${passN} pass · ${failN} fail`],["Defects",form.defects.length],["Photos",form.photos.length]].map(([k,v])=>v?(
              <div key={k} style={{display:"flex",justifyContent:"space-between",padding:"7px 0",borderBottom:`1px solid ${T.border}`,fontSize:13}}>
                <span style={{color:T.muted}}>{k}</span><span style={{fontWeight:600}}>{v}</span>
              </div>
            ):null)}
          </div>
          <button style={{...S.btn(),marginTop:16,maxWidth:300}} onClick={resetForm}>← Back to Home</button>
        </div>
      );

      return (
        <div style={S.app}>
          <div style={S.hdr}>
            <button style={{background:"none",border:"none",color:T.muted,cursor:"pointer",fontSize:20}} onClick={()=>step>1?setStep(s=>s-1):setScreen("home")}>←</button>
            <span style={{fontSize:13,fontWeight:700}}>New Inspection</span>
            <span style={{fontSize:11,color:T.muted}}>{step}/{STEPS.length}</span>
          </div>
          {/* Step bar */}
          <div style={{background:T.bg2,borderBottom:`1px solid ${T.border}`,padding:"11px 16px"}}>
            <div style={{display:"flex",alignItems:"center"}}>
              {STEPS.map((s,i)=>(
                <div key={s} style={{display:"flex",alignItems:"center",flex:i<STEPS.length-1?1:"none"}}>
                  <div style={{display:"flex",flexDirection:"column",alignItems:"center"}}>
                    <Dot n={i+1} a={step===i+1} d={step>i+1}/>
                    <div style={{fontSize:8,color:step===i+1?T.blue:T.dim,fontWeight:700,letterSpacing:"0.03em",marginTop:2,textAlign:"center",maxWidth:50}}>{s}</div>
                  </div>
                  {i<STEPS.length-1&&<div style={{flex:1,height:1,background:step>i+1?T.green:T.border,margin:"0 2px",marginBottom:13}}/>}
                </div>
              ))}
            </div>
          </div>
          <div style={S.body}>

            {/* STEP 1 */}
            {step===1&&<>
              <div style={S.secLbl}>Inspection Type</div>
              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:9,marginBottom:16}}>
                {ITYPES.map(t=>(
                  <button key={t.id} onClick={()=>setF("type",t.id)} style={{background:form.type===t.id?`${t.color}18`:T.card,border:`1.5px solid ${form.type===t.id?t.color:T.border}`,borderRadius:11,padding:"13px 10px",cursor:"pointer",textAlign:"left",color:T.text,transition:"all .15s"}}>
                    <div style={{fontSize:20,marginBottom:5}}>{t.icon}</div>
                    <div style={{fontSize:12,fontWeight:700,color:form.type===t.id?t.color:"#CCC"}}>{t.label}</div>
                  </button>
                ))}
              </div>
              <div style={S.secLbl}>Production Stage</div>
              <div style={{display:"flex",flexWrap:"wrap",gap:7,marginBottom:16}}>
                {STAGES.map(s=><button key={s} onClick={()=>setF("stage",s)} style={S.seg(form.stage===s,T.blue)}>{s}</button>)}
              </div>
              <div style={S.secLbl}>Inspection Level</div>
              <div style={{display:"flex",gap:7,marginBottom:16}}>
                {LEVELS.map(l=><button key={l} onClick={()=>setF("level",l)} style={{...S.seg(form.level===l,T.purple),flex:1,textAlign:"center"}}>{l}</button>)}
              </div>
              <div style={S.secLbl}>Report Details</div>
              <div style={S.card}>
                <div style={{...S.row,marginBottom:10}}>
                  <div style={{flex:1}}><label style={S.lbl}>Style No.</label><input style={S.inp} placeholder="e.g. ST-4821" value={form.style} onChange={e=>setF("style",e.target.value)}/></div>
                  <div style={{flex:1}}><label style={S.lbl}>Buyer</label><input style={S.inp} placeholder="e.g. H&M" value={form.buyer} onChange={e=>setF("buyer",e.target.value)}/></div>
                </div>
                <div style={{...S.row,marginBottom:10}}>
                  <div style={{flex:1}}><label style={S.lbl}>Inspector</label><input style={S.inp} placeholder="Your name" value={form.inspector} onChange={e=>setF("inspector",e.target.value)}/></div>
                  <div style={{flex:1}}><label style={S.lbl}>Date</label><input style={S.inp} type="date" value={form.date} onChange={e=>setF("date",e.target.value)}/></div>
                </div>
                <div style={S.row}>
                  <div style={{flex:1}}><label style={S.lbl}>Order Qty</label><input style={S.inp} type="number" placeholder="0" value={form.orderQty} onChange={e=>setF("orderQty",e.target.value)}/></div>
                  <div style={{flex:1}}><label style={S.lbl}>Inspected Qty</label><input style={S.inp} type="number" placeholder="0" value={form.inspectedQty} onChange={e=>setF("inspectedQty",e.target.value)}/></div>
                </div>
              </div>
              <button style={{...S.btn(),opacity:form.type&&form.stage&&form.level?1:0.4}} onClick={()=>{if(form.type&&form.stage&&form.level)setStep(2);}}>Next: Checkpoints →</button>
            </>}

            {/* STEP 2 */}
            {step===2&&<>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:4}}>
                <div style={{fontSize:15,fontWeight:700}}>{selType?.label}</div>
                <div><span style={{color:T.green,fontWeight:700,fontSize:13}}>{passN}✓  </span><span style={{color:T.red,fontWeight:700,fontSize:13}}>{failN}✗</span></div>
              </div>
              <div style={{background:T.bg3,borderRadius:4,height:4,marginBottom:14}}>
                <div style={{background:T.green,height:4,borderRadius:4,width:`${cpList.length?((passN+failN)/cpList.length)*100:0}%`,transition:"width .3s"}}/>
              </div>
              {cpList.map((cp,i)=>{
                const v=form.checkpoints[cp];
                return <div key={cp} style={{...S.card,padding:"11px 13px"}}>
                  <div style={{fontSize:12,fontWeight:600,marginBottom:8,color:"#CCC",lineHeight:1.4}}>{i+1}. {cp}</div>
                  <div style={{display:"flex",gap:7}}>
                    {[["pass",T.green,"✓ Pass"],["fail",T.red,"✗ Fail"],["na",T.muted,"N/A"]].map(([val,c,lbl])=>(
                      <button key={val} onClick={()=>setF("checkpoints",{...form.checkpoints,[cp]:val})} style={{flex:1,padding:"7px 0",borderRadius:8,border:`1.5px solid ${v===val?c:T.border}`,background:v===val?`${c}20`:T.bg2,color:v===val?c:T.dim,fontSize:12,fontWeight:700,cursor:"pointer",transition:"all .15s"}}>{lbl}</button>
                    ))}
                  </div>
                </div>;
              })}
              <button style={S.btn()} onClick={()=>setStep(3)}>Next: Defects →</button>
            </>}

            {/* STEP 3 */}
            {step===3&&<>
              <div style={{fontSize:15,fontWeight:700,marginBottom:3}}>Defect Log</div>
              <div style={{fontSize:12,color:T.muted,marginBottom:14}}>Log any defects found</div>
              {form.defects.length===0&&<div style={{textAlign:"center",padding:"28px 0",color:T.dim,fontSize:13}}>No defects added yet</div>}
              {form.defects.map((d,i)=>(
                <div key={i} style={S.card}>
                  <div style={{display:"flex",justifyContent:"space-between",marginBottom:8}}><div style={{fontSize:11,fontWeight:700,color:T.muted}}>Defect #{i+1}</div><button onClick={()=>setF("defects",form.defects.filter((_,j)=>j!==i))} style={{background:"none",border:"none",color:T.red,cursor:"pointer",fontSize:15}}>✕</button></div>
                  <label style={S.lbl}>Description</label>
                  <input style={{...S.inp,marginBottom:10}} placeholder="e.g. Stitch skip at side seam" value={d.description} onChange={e=>{const dd=[...form.defects];dd[i]={...dd[i],description:e.target.value};setF("defects",dd);}}/>
                  <div style={S.row}>
                    <div style={{flex:2}}><label style={S.lbl}>Level</label><select style={S.inp} value={d.level} onChange={e=>{const dd=[...form.defects];dd[i]={...dd[i],level:e.target.value};setF("defects",dd);}}>{DLVLS.map(l=><option key={l}>{l}</option>)}</select></div>
                    <div style={{flex:1}}><label style={S.lbl}>Qty</label><input style={S.inp} type="number" min={1} value={d.qty} onChange={e=>{const dd=[...form.defects];dd[i]={...dd[i],qty:e.target.value};setF("defects",dd);}}/></div>
                  </div>
                </div>
              ))}
              <button style={{...S.btnO(),marginBottom:11}} onClick={()=>setF("defects",[...form.defects,{description:"",level:"Major",qty:1}])}>+ Add Defect</button>
              <button style={S.btn()} onClick={()=>setStep(4)}>Next: Photos & Submit →</button>
            </>}

            {/* STEP 4 */}
            {step===4&&<>
              <div style={{fontSize:15,fontWeight:700,marginBottom:3}}>Photos & Notes</div>
              <div style={{fontSize:12,color:T.muted,marginBottom:12}}>Upload up to 10 inspection photos</div>
              {form.photos.length>0&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:7,marginBottom:11}}>
                {form.photos.map((p,i)=>(
                  <div key={i} style={{position:"relative",aspectRatio:"1",borderRadius:8,overflow:"hidden",background:T.bg3}}>
                    <img src={p.url} alt="" style={{width:"100%",height:"100%",objectFit:"cover"}}/>
                    <button onClick={()=>setF("photos",form.photos.filter((_,j)=>j!==i))} style={{position:"absolute",top:4,right:4,background:"#00000088",border:"none",borderRadius:"50%",width:20,height:20,color:"#fff",cursor:"pointer",fontSize:11,display:"flex",alignItems:"center",justifyContent:"center"}}>✕</button>
                  </div>
                ))}
              </div>}
              {form.photos.length<10&&<><input ref={fileRef} type="file" multiple accept="image/*" style={{display:"none"}} onChange={e=>{const files=Array.from(e.target.files).slice(0,10-form.photos.length);setF("photos",[...form.photos,...files.map(f=>({name:f.name,url:URL.createObjectURL(f)}))]);}}/>
              <button style={{...S.btnO(),marginBottom:13}} onClick={()=>fileRef.current.click()}>📷 {form.photos.length===0?"Upload Photos":`Add More (${form.photos.length}/10)`}</button></>}
              <label style={S.lbl}>Notes</label>
              <textarea style={{...S.inp,minHeight:65,resize:"vertical",marginBottom:14}} placeholder="Additional observations, follow-up…" value={form.notes} onChange={e=>setF("notes",e.target.value)}/>
              <div style={S.card}>
                <div style={S.secLbl}>Summary</div>
                {[["Type",selType?.label],["Stage",form.stage],["Level",form.level],["Style",form.style||"—"],["Buyer",form.buyer||"—"],["Inspector",form.inspector||"—"],["Checkpoints",`${passN} pass · ${failN} fail`],["Defects",form.defects.length],["Photos",form.photos.length]].map(([k,v])=>(
                  <div key={k} style={{display:"flex",justifyContent:"space-between",padding:"6px 0",borderBottom:`1px solid ${T.border}`,fontSize:12}}>
                    <span style={{color:T.muted}}>{k}</span><span style={{fontWeight:600}}>{v}</span>
                  </div>
                ))}
              </div>
              <button style={{...S.btn(T.green),marginBottom:8}} onClick={submitReport}>📤 Submit for GM Approval</button>
              <div style={{fontSize:11,color:T.dim,textAlign:"center"}}>GM will be notified for review</div>
            </>}
          </div>
        </div>
      );
    }

    // Inspector home / records
    return (
      <div style={S.app}>
        <div style={S.hdr}>
          <span style={{fontSize:15,fontWeight:800}}>Quality<span style={{color:T.blue}}>Guard</span></span>
          <div style={{display:"flex",gap:8,alignItems:"center"}}>
            <span style={{fontSize:11,color:T.muted,background:T.bg3,padding:"4px 10px",borderRadius:20}}>Inspector</span>
            <button style={{background:"none",border:"none",color:T.muted,cursor:"pointer",fontSize:11}} onClick={()=>setRole(null)}>Logout</button>
          </div>
        </div>
        <div style={S.body}>
          {screen==="home"&&<>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8,marginBottom:16}}>
              {[{l:"Total",v:records.length,c:T.blue},{l:"Pending",v:records.filter(r=>r.status==="Pending").length,c:T.amber},{l:"Approved",v:records.filter(r=>r.status==="Approved").length,c:T.green}].map(s=>(
                <div key={s.l} style={{...S.card,padding:"13px 10px",marginBottom:0,textAlign:"center"}}>
                  <div style={{fontSize:22,fontWeight:800,color:s.c}}>{s.v}</div>
                  <div style={{fontSize:9,color:T.dim,fontWeight:700,letterSpacing:"0.05em",textTransform:"uppercase",marginTop:2}}>{s.l}</div>
                </div>
              ))}
            </div>
            <div style={{...S.card,background:"#12192A",border:`1px solid #1E3045`,marginBottom:16}}>
              <div style={{fontSize:15,fontWeight:700,marginBottom:3}}>New Inspection</div>
              <div style={{fontSize:12,color:T.muted,marginBottom:12}}>Fabric · Cutting · Stitching · Embroidery · Finishing</div>
              <button style={S.btn()} onClick={()=>{setScreen("new");setStep(1);}}>+ New Report</button>
            </div>
            <div style={S.secLbl}>Recent Reports</div>
            {records.slice(0,5).map(r=>(
              <div key={r.id} style={{...S.card,cursor:"pointer"}} onClick={()=>goDetail(r)}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                  <div><div style={{fontSize:13,fontWeight:700,marginBottom:2}}>{r.type}</div><div style={{fontSize:11,color:T.muted}}>{r.style} · {r.buyer} · {r.stage}</div><div style={{fontSize:11,color:T.dim,marginTop:2}}>{r.inspector} · {fmtD(r.date)}</div></div>
                  <Badge s={r.status}/>
                </div>
              </div>
            ))}
          </>}
          {screen==="records"&&<>
            <div style={{display:"flex",flexWrap:"wrap",gap:7,marginBottom:13}}>
              {["All","Pending","Approved","Rejected"].map(s=><button key={s} onClick={()=>setFStatus(s)} style={S.seg(fStatus===s,SC[s]||T.blue)}>{s}</button>)}
            </div>
            {fRecs.map(r=>(
              <div key={r.id} style={{...S.card,cursor:"pointer"}} onClick={()=>goDetail(r)}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                  <div><div style={{fontSize:11,color:T.blue,fontWeight:700,marginBottom:1}}>{r.id}</div><div style={{fontSize:13,fontWeight:700}}>{r.type}</div><div style={{fontSize:11,color:T.muted}}>{r.style} · {r.buyer}</div><div style={{fontSize:11,color:T.dim}}>{fmtD(r.date)}</div></div>
                  <Badge s={r.status}/>
                </div>
              </div>
            ))}
          </>}
        </div>
        <div style={S.nav}>
          <button style={S.navBtn(screen==="home")} onClick={()=>setScreen("home")}><span style={{fontSize:17}}>🏠</span>HOME</button>
          <button style={S.navBtn(screen==="records")} onClick={()=>setScreen("records")}><span style={{fontSize:17}}>📋</span>REPORTS</button>
          <button style={{...S.navBtn(screen==="new"),color:T.blue}} onClick={()=>{setScreen("new");setStep(1);}}><span style={{fontSize:20}}>＋</span>NEW</button>
        </div>
      </div>
    );
  }

  // ══════════════════════════════════════════════════════════════════════
  // GM VIEW
  // ══════════════════════════════════════════════════════════════════════
  if(role==="gm") {
    const pending  = records.filter(r=>r.status==="Pending");
    const approved = records.filter(r=>r.status==="Approved");
    const rejected = records.filter(r=>r.status==="Rejected"||r.status==="Revision Needed");

    return (
      <div style={S.app}>
        <div style={S.hdr}>
          <span style={{fontSize:15,fontWeight:800}}>Quality<span style={{color:T.blue}}>Guard</span></span>
          <div style={{display:"flex",gap:8,alignItems:"center"}}>
            <span style={{fontSize:11,background:`${T.purple}20`,color:T.purple,border:`1px solid ${T.purple}44`,padding:"4px 10px",borderRadius:20,fontWeight:700}}>GM</span>
            <button style={{background:"none",border:"none",color:T.muted,cursor:"pointer",fontSize:11}} onClick={()=>setRole(null)}>Logout</button>
          </div>
        </div>
        <div style={S.body}>
          {screen==="home"&&<>
            {/* KPIs */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:8,marginBottom:16}}>
              {[{l:"Total",v:records.length,c:T.blue},{l:"Pending",v:pending.length,c:T.amber},{l:"Approved",v:approved.length,c:T.green},{l:"Rejected",v:rejected.length,c:T.red}].map(s=>(
                <div key={s.l} style={{...S.card,padding:"11px 6px",marginBottom:0,textAlign:"center"}}>
                  <div style={{fontSize:20,fontWeight:800,color:s.c}}>{s.v}</div>
                  <div style={{fontSize:8,color:T.dim,fontWeight:700,letterSpacing:"0.05em",textTransform:"uppercase",marginTop:2}}>{s.l}</div>
                </div>
              ))}
            </div>

            {pending.length>0&&<>
              <div style={{...S.secLbl,color:T.amber}}>⚠ Pending Approval ({pending.length})</div>
              {pending.map(r=>(
                <div key={r.id} style={{...S.card,borderColor:`${T.amber}44`,cursor:"pointer"}} onClick={()=>goDetail(r)}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                    <div>
                      <div style={{fontSize:10,color:T.amber,fontWeight:700,marginBottom:2}}>{r.id} · {fmtD(r.date)}</div>
                      <div style={{fontSize:14,fontWeight:700}}>{r.type}</div>
                      <div style={{fontSize:11,color:T.muted}}>{r.style} · {r.buyer} · {r.stage} · {r.level}</div>
                      <div style={{fontSize:11,color:T.dim}}>by {r.inspector} · {r.photos} photos · {r.defects?.length||0} defects</div>
                    </div>
                    <div style={{display:"flex",flexDirection:"column",gap:5,marginLeft:8}}>
                      <button style={{...S.btn(T.green),width:"auto",padding:"5px 12px",fontSize:12}} onClick={e=>{e.stopPropagation();updStatus(r.id,"Approved","");}}>✓</button>
                      <button style={{...S.btn(T.red),width:"auto",padding:"5px 12px",fontSize:12}} onClick={e=>{e.stopPropagation();updStatus(r.id,"Rejected","");}}>✗</button>
                    </div>
                  </div>
                </div>
              ))}
            </>}

            <div style={S.secLbl}>All Reports</div>
            <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:12}}>
              {["All","Pending","Approved","Rejected","Revision Needed"].map(s=><button key={s} onClick={()=>setFStatus(s)} style={{...S.seg(fStatus===s,SC[s]||T.blue),padding:"5px 11px",fontSize:11}}>{s}</button>)}
            </div>
            {fRecs.map(r=>(
              <div key={r.id} style={{...S.card,cursor:"pointer"}} onClick={()=>goDetail(r)}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                  <div><div style={{fontSize:10,color:T.blue,fontWeight:700,marginBottom:1}}>{r.id}</div><div style={{fontSize:13,fontWeight:700}}>{r.type}</div><div style={{fontSize:11,color:T.muted}}>{r.style} · {r.buyer} · {r.inspector}</div><div style={{fontSize:11,color:T.dim}}>{fmtD(r.date)}</div></div>
                  <Badge s={r.status}/>
                </div>
              </div>
            ))}
          </>}
        </div>
        <div style={S.nav}>
          <button style={S.navBtn(true)}><span style={{fontSize:17}}>📊</span>DASHBOARD</button>
          <button style={{...S.navBtn(false),color:T.textMuted}}><span style={{fontSize:17}}>💬</span>REVIEW</button>
        </div>
      </div>
    );
  }

  // ══════════════════════════════════════════════════════════════════════
  // ADMIN VIEW
  // ══════════════════════════════════════════════════════════════════════
  if(role==="admin") {
    const totalD   = records.reduce((s,r)=>s+(r.defects?.length||0),0);
    const tp = records.reduce((s,r)=>s+(r.passCount||0),0);
    const tf = records.reduce((s,r)=>s+(r.failCount||0),0);
    const passRate = tp+tf ? Math.round(tp/(tp+tf)*100) : 0;
    const byType   = ITYPES.map(t=>({...t,count:records.filter(r=>r.typeId===t.id).length}));
    const byInsp   = [...new Set(records.map(r=>r.inspector).filter(Boolean))].map(insp=>{
      const rs=records.filter(r=>r.inspector===insp);
      const p=rs.reduce((s,r)=>s+(r.passCount||0),0),f=rs.reduce((s,r)=>s+(r.failCount||0),0);
      return{insp,count:rs.length,approved:rs.filter(r=>r.status==="Approved").length,rate:p+f?Math.round(p/(p+f)*100):0};
    });

    const APPSHEET_STEPS = [
      {n:"1",title:"Set up Google Sheets backend",c:T.green,lines:[
        "Create a Google Sheet named 'QualityGuard'\n",
        "Add these 4 tabs:",
        "  Reports  |  Defects  |  Checkpoints  |  Users\n",
        "Reports columns:",
        "  ReportID · Date · InspType · TypeID · Stage",
        "  Level · StyleNo · Buyer · Inspector · Status",
        "  OrderQty · InspQty · PassCount · FailCount",
        "  Photos · Notes · GMNote",
      ]},
      {n:"2",title:"Connect to AppSheet",c:T.blue,lines:[
        "Go to appsheet.com → New App → Start from data",
        "Select Google Sheets → choose your sheet",
        "AppSheet auto-detects all columns\n",
        "Configure column types:",
        "  ReportID    → Text (key)",
        "  Date        → Date",
        "  Status      → Enum: Pending/Approved/Rejected/Revision Needed",
        "  Photos      → Image list (up to 10)",
        "  DefectID.ReportID → Ref → Reports",
      ]},
      {n:"3",title:"Configure roles & views",c:T.purple,lines:[
        "Inspector role:",
        "  Form view: new inspection",
        "  Deck view: own reports  [filter: Inspector=USEREMAIL()]\n",
        "GM role:",
        "  Dashboard: pending count KPI tile",
        "  Table: all reports, sortable by any column",
        "  Action buttons: Approve / Reject / Revision\n",
        "Admin role:",
        "  Full access to all views",
        "  User management",
        "  Export & analytics",
      ]},
      {n:"4",title:"Automate notifications",c:T.amber,lines:[
        "Automation → New Bot\n",
        "Bot 1 — Notify GM on new report:",
        "  Trigger: row added to Reports",
        "  Condition: Status = 'Pending'",
        "  Action: Send email to GM\n",
        "Bot 2 — Notify inspector on decision:",
        "  Trigger: Reports.Status changes",
        "  Condition: Status ≠ 'Pending'",
        "  Action: Email to Inspector",
        "  Body: Report {ReportID} — {Status}",
      ]},
      {n:"5",title:"PDF export & offline mode",c:T.red,lines:[
        "PDF in AppSheet:",
        "  Views → PDF template → drag report fields",
        "  Add 'Download PDF' action on detail view\n",
        "Excel / CSV:",
        "  Manage → Integrations → Export to CSV",
        "  Or connect Google Data Studio for live dashboards\n",
        "Offline mode:",
        "  AppSheet apps work offline by default",
        "  Data syncs automatically when wifi restores",
        "  Essential for factory floor environments",
      ]},
    ];

    return (
      <div style={S.app}>
        <div style={S.hdr}>
          <span style={{fontSize:15,fontWeight:800}}>Quality<span style={{color:T.blue}}>Guard</span></span>
          <div style={{display:"flex",gap:8,alignItems:"center"}}>
            <span style={{fontSize:11,background:`${T.amber}20`,color:T.amber,border:`1px solid ${T.amber}44`,padding:"4px 10px",borderRadius:20,fontWeight:700}}>Admin</span>
            <button style={{background:"none",border:"none",color:T.muted,cursor:"pointer",fontSize:11}} onClick={()=>setRole(null)}>Logout</button>
          </div>
        </div>

        {/* Tab row */}
        <div style={{background:T.bg2,borderBottom:`1px solid ${T.border}`,display:"flex",overflowX:"auto"}}>
          {[["dashboard","📊 Dashboard"],["reports","📋 Reports"],["export","⬇ Export"],["appsheet","🔗 AppSheet"]].map(([t,l])=>(
            <button key={t} onClick={()=>setAdminTab(t)} style={{background:"none",border:"none",cursor:"pointer",padding:"11px 14px",fontSize:11,fontWeight:700,color:adminTab===t?T.blue:T.muted,borderBottom:`2px solid ${adminTab===t?T.blue:"transparent"}`,letterSpacing:"0.03em",whiteSpace:"nowrap",transition:"all .15s"}}>{l}</button>
          ))}
        </div>

        <div style={S.body}>

          {/* DASHBOARD */}
          {adminTab==="dashboard"&&<>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:16}}>
              {[{l:"Total Reports",v:records.length,c:T.blue},{l:"Pass Rate",v:`${passRate}%`,c:T.green},{l:"Total Defects",v:totalD,c:T.red},{l:"Pending Review",v:records.filter(r=>r.status==="Pending").length,c:T.amber}].map(s=>(
                <div key={s.l} style={{...S.card,marginBottom:0,textAlign:"center",padding:"16px 8px"}}>
                  <div style={{fontSize:26,fontWeight:800,color:s.c}}>{s.v}</div>
                  <div style={{fontSize:9,color:T.dim,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase",marginTop:3}}>{s.l}</div>
                </div>
              ))}
            </div>
            <div style={S.secLbl}>Reports by Type</div>
            {byType.map(t=>(
              <div key={t.id} style={{...S.card,padding:"10px 13px",display:"flex",alignItems:"center",gap:10}}>
                <span style={{fontSize:17}}>{t.icon}</span>
                <div style={{flex:1}}>
                  <div style={{fontSize:12,fontWeight:700,marginBottom:4}}>{t.label}</div>
                  <div style={{background:T.bg3,borderRadius:3,height:5}}>
                    <div style={{background:t.color,height:5,borderRadius:3,width:`${records.length?t.count/records.length*100:0}%`,transition:"width .4s"}}/>
                  </div>
                </div>
                <div style={{fontSize:14,fontWeight:700,color:t.color,minWidth:20,textAlign:"right"}}>{t.count}</div>
              </div>
            ))}
            <div style={{...S.secLbl,marginTop:14}}>Inspector Performance</div>
            {byInsp.map(({insp,count,approved,rate})=>(
              <div key={insp} style={{...S.card,padding:"10px 13px",display:"flex",alignItems:"center",gap:10}}>
                <div style={{width:32,height:32,borderRadius:"50%",background:`${T.purple}20`,border:`1px solid ${T.purple}44`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:13,fontWeight:700,color:T.purple,flexShrink:0}}>{insp?.[0]}</div>
                <div style={{flex:1}}><div style={{fontSize:13,fontWeight:700}}>{insp}</div><div style={{fontSize:11,color:T.muted}}>{count} reports · {approved} approved</div></div>
                <div style={{fontSize:14,fontWeight:700,color:`hsl(${Math.round(rate*1.2)},65%,55%)`}}>{rate}%</div>
              </div>
            ))}
          </>}

          {/* REPORTS */}
          {adminTab==="reports"&&<>
            <div style={{...S.row,flexWrap:"wrap",gap:6,marginBottom:12}}>
              {["All","Pending","Approved","Rejected","Revision Needed"].map(s=><button key={s} onClick={()=>setFStatus(s)} style={{...S.seg(fStatus===s,SC[s]||T.blue),padding:"5px 11px",fontSize:11}}>{s}</button>)}
            </div>
            <div style={{...S.row,marginBottom:12}}>
              <input style={{...S.inp,flex:1}} placeholder="Search style…" value={fStyle} onChange={e=>setFStyle(e.target.value)}/>
              <select style={{...S.inp,flex:1}} value={fInsp} onChange={e=>setFInsp(e.target.value)}>{inspectors.map(i=><option key={i}>{i}</option>)}</select>
            </div>
            {fRecs.map(r=>(
              <div key={r.id} style={{...S.card,cursor:"pointer"}} onClick={()=>goDetail(r)}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                  <div>
                    <div style={{fontSize:10,color:T.blue,fontWeight:700,marginBottom:1}}>{r.id} · {fmtD(r.date)}</div>
                    <div style={{fontSize:13,fontWeight:700}}>{r.type}</div>
                    <div style={{fontSize:11,color:T.muted}}>{r.style} · {r.buyer} · {r.stage}</div>
                    <div style={{fontSize:11,color:T.dim}}>{r.inspector}</div>
                  </div>
                  <div style={{display:"flex",flexDirection:"column",alignItems:"flex-end",gap:6}}>
                    <Badge s={r.status}/>
                    <button style={{...S.seg(false,T.blue),padding:"3px 10px",fontSize:11}} onClick={e=>{e.stopPropagation();exportPDF(r);}}>PDF</button>
                  </div>
                </div>
              </div>
            ))}
          </>}

          {/* EXPORT */}
          {adminTab==="export"&&<>
            <div style={{fontSize:15,fontWeight:700,marginBottom:3}}>Export Reports</div>
            <div style={{fontSize:12,color:T.muted,marginBottom:18}}>Download all data as Excel or individual PDFs</div>

            <div style={S.secLbl}>Excel Workbook — Sort by</div>
            <div style={{display:"flex",flexWrap:"wrap",gap:7,marginBottom:12}}>
              {["date","style","inspector","buyer","status"].map(s=>(
                <button key={s} onClick={()=>setXlsSort(s)} style={{...S.seg(xlsSort===s,T.green),textTransform:"capitalize"}}>{s}</button>
              ))}
            </div>
            <div style={S.card}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Excel Workbook ({records.length} reports)</div>
              <div style={{fontSize:12,color:T.muted,lineHeight:1.7,marginBottom:12}}>
                4 sheets included:<br/>
                <span style={{color:T.text}}>Summary</span> · <span style={{color:T.text}}>By Style</span> · <span style={{color:T.text}}>By Inspector</span> · <span style={{color:T.text}}>Defect Log</span>
              </div>
              <button style={{...S.btn(T.green),opacity:libsReady?1:0.5}} onClick={()=>exportExcel(records,xlsSort)}>
                {libsReady?"⬇ Download Excel (.xlsx)":"⏳ Loading library…"}
              </button>
            </div>

            <Divider lbl="Individual PDF Reports"/>
            {records.map(r=>(
              <div key={r.id} style={{...S.card,display:"flex",alignItems:"center",gap:10,padding:"11px 13px"}}>
                <div style={{flex:1}}>
                  <div style={{fontSize:12,fontWeight:700}}>{r.id} — {r.style||"No style"}</div>
                  <div style={{fontSize:11,color:T.muted}}>{r.type} · {fmtD(r.date)}</div>
                </div>
                <Badge s={r.status}/>
                <button style={{...S.btn(T.blue),width:"auto",padding:"7px 14px",fontSize:12,opacity:libsReady?1:0.5}} onClick={()=>exportPDF(r)}>PDF</button>
              </div>
            ))}
          </>}

          {/* APPSHEET GUIDE */}
          {adminTab==="appsheet"&&<>
            <div style={{fontSize:15,fontWeight:700,marginBottom:3}}>AppSheet Integration Guide</div>
            <div style={{fontSize:12,color:T.muted,marginBottom:18,lineHeight:1.6}}>Connect this prototype to Google AppSheet for a fully deployed mobile app with offline mode, push notifications, and real database storage.</div>
            {APPSHEET_STEPS.map(st=>(
              <div key={st.n} style={{...S.card,borderLeft:`3px solid ${st.c}`,marginBottom:11}}>
                <div style={{display:"flex",alignItems:"center",gap:9,marginBottom:9}}>
                  <div style={{width:22,height:22,borderRadius:"50%",background:st.c,color:"#fff",display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,fontWeight:800,flexShrink:0}}>{st.n}</div>
                  <div style={{fontSize:13,fontWeight:700}}>{st.title}</div>
                </div>
                <div style={{fontFamily:"'DM Mono','Fira Code',monospace",fontSize:11,color:"#8898BB",lineHeight:1.9,whiteSpace:"pre-wrap"}}>{st.lines.join("\n")}</div>
              </div>
            ))}
            <div style={{...S.card,background:"#10192A",border:`1px solid ${T.blue}33`,marginTop:4}}>
              <div style={{fontSize:12,fontWeight:700,color:T.blue,marginBottom:5}}>Pricing note</div>
              <div style={{fontSize:12,color:T.muted,lineHeight:1.7}}>AppSheet free tier supports up to 10 users. Starter plan at $5/user/month adds automation, PDF export, and offline sync — ideal for a factory floor QC team of 5–10 people.</div>
            </div>
          </>}

        </div>
      </div>
    );
  }

  return null;
}
