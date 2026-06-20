import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";

// ─── AUTH ──────────────────────────────────────────────────────────────────────
const USERS = {
  admin:    { password: "dadah2024", role: "admin",    label: "مدير النظام" },
  employee: { password: "emp123",    role: "employee", label: "موظف مخزن"  },
};

// ─── PALETTE ───────────────────────────────────────────────────────────────────
const C = {
  bg:"#07101f", surf:"#0b1727", card:"#0f1f35", cardHi:"#132540",
  border:"#1a3354", borderHi:"#2a4d7a",
  gold:"#c8a84b", goldLt:"#e8c96a", goldDim:"rgba(200,168,75,0.12)",
  blue:"#2563eb", text:"#dce8f5", muted:"#5a7a9a", dim:"#2a3f58",
  green:"#0fa96e", amber:"#e09a20", red:"#e04040",
  greenDim:"rgba(15,169,110,0.12)", amberDim:"rgba(224,154,32,0.12)", redDim:"rgba(224,64,64,0.12)",
};

// ─── DATE HELPERS ──────────────────────────────────────────────────────────────
const MONTHS = ["يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس","سبتمبر","أكتوبر","نوفمبر","ديسمبر"];
const DAYS   = ["الأحد","الاثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"];
function fmtDate(iso) {
  const d=new Date(iso);
  return `${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
}
function fmtTime(iso) {
  const d=new Date(iso);
  const h=String(d.getHours()).padStart(2,"0"), m=String(d.getMinutes()).padStart(2,"0");
  return `${h}:${m}`;
}
function fmtFull(iso) { return `${fmtDate(iso)}  ${fmtTime(iso)}`; }
function todayStr()   { return new Date().toISOString().slice(0,10); }
function nowLabel()   {
  const d=new Date();
  return `${DAYS[d.getDay()]}، ${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
}
function rangeStart(period) {
  const d=new Date();
  if(period==="daily")  { d.setHours(0,0,0,0); return d; }
  if(period==="weekly") { d.setDate(d.getDate()-6); d.setHours(0,0,0,0); return d; }
  if(period==="monthly"){ d.setDate(1); d.setHours(0,0,0,0); return d; }
  return new Date(0);
}

// ─── LOGO ──────────────────────────────────────────────────────────────────────
function Logo({ size=36 }) {
  return (
    <svg width={size} height={size} viewBox="0 0 44 44" fill="none">
      <rect width="44" height="44" rx="10" fill={C.gold} opacity=".1"/>
      <rect x="1" y="1" width="42" height="42" rx="9" stroke={C.gold} strokeWidth="1.4"/>
      <path d="M22 6 L38 14 L38 30 L22 38 L6 30 L6 14 Z" stroke={C.gold} strokeWidth="1.5" fill="none"/>
      <path d="M22 6 L22 38 M6 14 L22 22 L38 14 M6 30 L22 22 L38 30" stroke={C.gold} strokeWidth="1" opacity=".55"/>
      <circle cx="22" cy="22" r="3" fill={C.gold} opacity=".8"/>
    </svg>
  );
}

// ─── TOAST ─────────────────────────────────────────────────────────────────────
function Toast({ msg, type }) {
  return (
    <div style={{ position:"fixed", top:20, left:"50%", transform:"translateX(-50%)",
      background:type==="error"?C.red:type==="info"?C.blue:C.green,
      color:"#fff", padding:"11px 26px", borderRadius:12, zIndex:9999,
      fontWeight:700, fontSize:13, boxShadow:"0 8px 32px rgba(0,0,0,.55)",
      animation:"toastIn .22s cubic-bezier(.34,1.56,.64,1)", whiteSpace:"nowrap" }}>
      {msg}
    </div>
  );
}

// ─── STAT CARD ─────────────────────────────────────────────────────────────────
function Stat({ icon, label, value, color, sub }) {
  return (
    <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14,
      padding:"18px 20px", position:"relative", overflow:"hidden" }}>
      <div style={{ position:"absolute", top:0, left:0, right:0, height:3,
        background:`linear-gradient(90deg,${color},transparent)` }}/>
      <div style={{ fontSize:20, marginBottom:8 }}>{icon}</div>
      <div style={{ fontSize:28, fontWeight:900, color, lineHeight:1 }}>{value}</div>
      <div style={{ fontSize:12, color:C.muted, marginTop:6 }}>{label}</div>
      {sub&&<div style={{ fontSize:11, color:C.dim, marginTop:2 }}>{sub}</div>}
    </div>
  );
}

// ─── INPUT ─────────────────────────────────────────────────────────────────────
function Input({ label, ...p }) {
  const [focused,setFocused]=useState(false);
  return (
    <div style={{ display:"flex", flexDirection:"column", gap:5 }}>
      {label&&<label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em" }}>{label}</label>}
      <input {...p}
        onFocus={e=>{setFocused(true);p.onFocus&&p.onFocus(e);}}
        onBlur={e=>{setFocused(false);p.onBlur&&p.onBlur(e);}}
        style={{ padding:"10px 14px", background:C.bg, border:`1px solid ${focused?C.gold:C.border}`,
          borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
          boxSizing:"border-box", fontFamily:"inherit", transition:"border-color .2s", ...p.style }}/>
    </div>
  );
}

function Sel({ label, children, ...p }) {
  return (
    <div style={{ display:"flex", flexDirection:"column", gap:5 }}>
      {label&&<label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em" }}>{label}</label>}
      <select {...p} style={{ padding:"10px 14px", background:C.bg, border:`1px solid ${C.border}`,
        borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
        boxSizing:"border-box", fontFamily:"inherit" }}>
        {children}
      </select>
    </div>
  );
}

// ─── PRODUCT SEARCH INPUT ──────────────────────────────────────────────────────
function ProductSearch({ products, value, onChange, stockOf }) {
  const [query, setQuery] = useState(value||"");
  const [open,  setOpen]  = useState(false);
  const ref = useRef();

  const matches = query.length>0
    ? products.filter(p=>p.name.toLowerCase().includes(query.toLowerCase()))
    : products;

  useEffect(()=>{
    function handle(e){ if(ref.current&&!ref.current.contains(e.target)) setOpen(false); }
    document.addEventListener("mousedown",handle);
    return ()=>document.removeEventListener("mousedown",handle);
  },[]);

  function pick(name) {
    setQuery(name); onChange(name); setOpen(false);
  }

  function handleInput(e) {
    setQuery(e.target.value);
    onChange("");   // clear selection until user picks
    setOpen(true);
  }

  return (
    <div ref={ref} style={{ position:"relative" }}>
      <label style={{ fontSize:11, color:C.muted, fontWeight:600, letterSpacing:"0.06em", display:"block", marginBottom:5 }}>
        المنتج
      </label>
      <div style={{ position:"relative" }}>
        <input
          value={query}
          onChange={handleInput}
          onFocus={()=>setOpen(true)}
          placeholder="ابحث باسم المنتج..."
          style={{ padding:"10px 40px 10px 14px", background:C.bg, border:`1px solid ${open?C.gold:C.border}`,
            borderRadius:9, color:C.text, fontSize:14, outline:"none", width:"100%",
            boxSizing:"border-box", fontFamily:"inherit", transition:"border-color .2s" }}/>
        <span style={{ position:"absolute", left:12, top:"50%", transform:"translateY(-50%)",
          color:C.muted, pointerEvents:"none", fontSize:16 }}>🔍</span>
      </div>

      {open && (
        <div style={{ position:"absolute", top:"calc(100% + 6px)", right:0, left:0, zIndex:999,
          background:C.card, border:`1px solid ${C.border}`, borderRadius:10,
          boxShadow:"0 12px 40px rgba(0,0,0,.6)", maxHeight:220, overflowY:"auto" }}>
          {matches.length===0
            ? <div style={{ padding:"14px 16px", color:C.muted, fontSize:13 }}>لا توجد نتائج</div>
            : matches.map(p=>(
              <div key={p.id} onClick={()=>pick(p.name)}
                style={{ padding:"12px 16px", cursor:"pointer", borderBottom:`1px solid ${C.border}44`,
                  display:"flex", justifyContent:"space-between", alignItems:"center",
                  transition:"background .15s" }}
                onMouseEnter={e=>e.currentTarget.style.background=C.cardHi}
                onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                <span style={{ fontWeight:600, fontSize:14 }}>{p.name}</span>
                <span style={{ fontSize:12, color:C.muted }}>متاح: <strong style={{ color:C.green }}>{stockOf(p.name)}</strong> {p.unit}</span>
              </div>
            ))
          }
        </div>
      )}
    </div>
  );
}

// ─── BTN ───────────────────────────────────────────────────────────────────────
function Btn({ children, bg, outline, small, color="#fff", ...p }) {
  const [hov,setHov]=useState(false);
  return (
    <button {...p}
      onMouseEnter={()=>setHov(true)} onMouseLeave={()=>setHov(false)}
      style={{ padding:small?"7px 14px":"11px 22px",
        background:outline?(hov?C.goldDim:"transparent"):(hov?bg+"cc":bg),
        border:outline?`1px solid ${C.gold}`:"none",
        borderRadius:9, color:outline?C.goldLt:color,
        fontWeight:700, fontSize:small?12:14, cursor:"pointer", fontFamily:"inherit",
        transition:"all .18s", display:"inline-flex", alignItems:"center", gap:7,
        whiteSpace:"nowrap", ...p.style }}>
      {children}
    </button>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
//  LOGIN
// ═══════════════════════════════════════════════════════════════════════════════
function LoginPage({ onLogin }) {
  const [u,setU]=useState(""); const [pw,setPw]=useState("");
  const [err,setErr]=useState(""); const [loading,setLoading]=useState(false);

  function go() {
    setErr(""); setLoading(true);
    setTimeout(()=>{
      const user=USERS[u.trim().toLowerCase()];
      if(user&&user.password===pw) onLogin({username:u.trim().toLowerCase(),...user});
      else setErr("اسم المستخدم أو كلمة السر غير صحيحة");
      setLoading(false);
    },500);
  }

  return (
    <div style={{ minHeight:"100vh", background:C.bg, display:"flex", alignItems:"center",
      justifyContent:"center", fontFamily:"'Segoe UI',system-ui,sans-serif", direction:"rtl",
      padding:16 }}>
      <div style={{ position:"fixed", width:500, height:500, borderRadius:"50%",
        background:`radial-gradient(circle,${C.gold}18 0%,transparent 70%)`,
        top:-120, right:-120, pointerEvents:"none" }}/>
      <div style={{ position:"fixed", width:400, height:400, borderRadius:"50%",
        background:`radial-gradient(circle,${C.blue}14 0%,transparent 70%)`,
        bottom:-100, left:-100, pointerEvents:"none" }}/>

      <div style={{ width:"100%", maxWidth:420, position:"relative" }}>
        <div style={{ textAlign:"center", marginBottom:32 }}>
          <div style={{ display:"inline-flex", alignItems:"center", gap:16,
            background:C.card, border:`1px solid ${C.border}`, borderRadius:18,
            padding:"18px 28px", marginBottom:16 }}>
            <Logo size={46}/>
            <div style={{ textAlign:"right" }}>
              <div style={{ fontSize:22, fontWeight:900, letterSpacing:"0.1em",
                background:`linear-gradient(135deg,${C.goldLt},${C.gold})`,
                WebkitBackgroundClip:"text", WebkitTextFillColor:"transparent" }}>DADAH TECH</div>
              <div style={{ fontSize:11, color:C.muted, letterSpacing:"0.1em", marginTop:1 }}>نظام إدارة المخزن</div>
            </div>
          </div>
          <div style={{ width:60, height:1,
            background:`linear-gradient(90deg,transparent,${C.gold},transparent)`, margin:"0 auto" }}/>
        </div>

        <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:20,
          padding:28, boxShadow:"0 32px 80px rgba(0,0,0,.65)" }}>
          <div style={{ fontSize:13, color:C.muted, fontWeight:600, letterSpacing:"0.06em", marginBottom:22 }}>
            تسجيل الدخول
          </div>
          <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
            <Input label="اسم المستخدم" value={u} onChange={e=>setU(e.target.value)} placeholder="admin / employee"/>
            <Input label="كلمة السر" type="password" value={pw}
              onChange={e=>setPw(e.target.value)} placeholder="••••••••"
              onKeyDown={e=>e.key==="Enter"&&go()}/>
          </div>
          {err&&<div style={{ marginTop:14, padding:"10px 14px",
            background:C.redDim, border:`1px solid ${C.red}44`,
            borderRadius:8, fontSize:13, color:"#ff8080" }}>{err}</div>}
          <Btn onClick={go} disabled={loading}
            bg={`linear-gradient(135deg,${C.gold},#96720f)`}
            color="#08100a" style={{ width:"100%", marginTop:20, justifyContent:"center", fontSize:15, padding:"13px" }}>
            {loading?"جارٍ التحقق...":"دخول →"}
          </Btn>
        </div>
        <div style={{ textAlign:"center", marginTop:18, fontSize:11, color:C.dim }}>
          DADAH TECH © {new Date().getFullYear()} — نظام المخزن v2.0
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
//  MAIN APP
// ═══════════════════════════════════════════════════════════════════════════════
const EMPTY = { products:[], movements:[] };

export default function App() {
  const [session,setSession] = useState(null);
  const [data,setData]       = useState(EMPTY);
  const [ready,setReady]     = useState(false);
  const [tab,setTab]         = useState("dashboard");
  const [menuOpen,setMenuOpen] = useState(false);
  const [toast,setToast]     = useState(null);
  const fileRef = useRef();

  const [mv,setMv] = useState({ type:"in", productName:"", qty:"", note:"" });
  const [pd,setPd] = useState({ name:"", unit:"", minStock:"" });
  const [rf,setRf] = useState({ period:"daily", product:"", dateFrom:"", dateTo:"" });

  useEffect(()=>{
    (async()=>{
      try{ const r=await window.storage.get("dadah_wh_v3"); if(r?.value) setData(JSON.parse(r.value)); }
      catch(_){}
      setReady(true);
    })();
  },[]);

  async function save(next) {
    setData(next);
    try{ await window.storage.set("dadah_wh_v3",JSON.stringify(next)); }
    catch(_){ toast2("⚠️ تعذّر الحفظ","error"); }
  }

  function toast2(msg,type="success"){
    setToast({msg,type}); setTimeout(()=>setToast(null),3200);
  }

  function stockOf(name){
    return data.movements.filter(m=>m.productName===name)
      .reduce((s,m)=>s+(m.type==="in"?m.qty:-m.qty),0);
  }

  function addMovement(){
    if(!mv.productName) return toast2("يرجى اختيار المنتج","error");
    if(!mv.qty||Number(mv.qty)<=0) return toast2("يرجى إدخال كمية صحيحة","error");
    if(!data.products.find(p=>p.name===mv.productName)) return toast2("المنتج غير موجود","error");
    if(mv.type==="out"&&stockOf(mv.productName)<Number(mv.qty)) return toast2("الكمية أكبر من المتاح في المخزن!","error");
    const rec={ id:Date.now(), type:mv.type, productName:mv.productName,
      qty:Number(mv.qty), note:mv.note, date:new Date().toISOString(), by:session.label };
    save({...data, movements:[rec,...data.movements]});
    setMv({type:"in",productName:"",qty:"",note:""});
    toast2(mv.type==="in"?"✅ تم تسجيل الوارد":"✅ تم تسجيل الصادر");
  }

  function addProduct(){
    if(!pd.name.trim()) return toast2("اسم المنتج مطلوب","error");
    if(data.products.find(p=>p.name===pd.name.trim())) return toast2("المنتج موجود مسبقاً","error");
    save({...data, products:[...data.products,{ id:Date.now(), name:pd.name.trim(), unit:pd.unit||"وحدة", minStock:Number(pd.minStock)||0 }]});
    setPd({name:"",unit:"",minStock:""});
    toast2("✅ تمت إضافة المنتج");
  }

  function deleteProduct(id){
    save({...data, products:data.products.filter(p=>p.id!==id)});
    toast2("🗑 تم حذف المنتج");
  }

  function downloadBackup(){
    const blob=new Blob([JSON.stringify({version:3,exportedAt:new Date().toISOString(),data},null,2)],{type:"application/json"});
    const a=document.createElement("a"); a.href=URL.createObjectURL(blob);
    a.download=`dadah-backup-${todayStr()}.json`; a.click();
    toast2("💾 تم تنزيل النسخة الاحتياطية");
  }

  function restoreBackup(e){
    const file=e.target.files[0]; if(!file) return;
    const reader=new FileReader();
    reader.onload=ev=>{
      try{
        const parsed=JSON.parse(ev.target.result);
        const restored=parsed.data||parsed;
        if(!restored.products||!restored.movements) throw new Error("invalid");
        save(restored); toast2("✅ تم استرجاع النسخة الاحتياطية بنجاح");
      }catch(_){ toast2("❌ ملف غير صالح","error"); }
    };
    reader.readAsText(file); e.target.value="";
  }

  function exportExcel(period){
    const start=rangeStart(period);
    const ar={ daily:"اليومي", weekly:"الأسبوعي", monthly:"الشهري" };
    const filtered=data.movements.filter(m=>new Date(m.date)>=start);
    if(filtered.length===0) return toast2(`لا توجد بيانات للتقرير ${ar[period]}`,"info");
    const wb=XLSX.utils.book_new();
    const rows=filtered.map(m=>({
      "التاريخ":fmtDate(m.date), "الوقت":fmtTime(m.date),
      "النوع":m.type==="in"?"وارد":"صادر",
      "المنتج":m.productName, "الكمية":m.qty,
      "ملاحظة":m.note||"", "بواسطة":m.by||"",
    }));
    const ws1=XLSX.utils.json_to_sheet(rows);
    ws1["!cols"]=[14,10,8,18,8,20,14].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb,ws1,"حركة المخزن");
    const summary=data.products.map(p=>{
      const ins=filtered.filter(m=>m.productName===p.name&&m.type==="in").reduce((s,m)=>s+m.qty,0);
      const outs=filtered.filter(m=>m.productName===p.name&&m.type==="out").reduce((s,m)=>s+m.qty,0);
      return{"المنتج":p.name,"الوحدة":p.unit,"إجمالي الوارد":ins,"إجمالي الصادر":outs,"الرصيد الحالي":stockOf(p.name)};
    });
    const ws2=XLSX.utils.json_to_sheet(summary);
    ws2["!cols"]=[20,8,14,14,14].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb,ws2,"ملخص المنتجات");
    XLSX.writeFile(wb,`dadah-تقرير-${ar[period]}-${todayStr()}.xlsx`);
    toast2(`📊 تم تصدير التقرير ${ar[period]}`);
  }

  function getFiltered(){
    let mvs=[...data.movements];
    if(rf.period!=="custom"){ const s=rangeStart(rf.period); mvs=mvs.filter(m=>new Date(m.date)>=s); }
    else{
      if(rf.dateFrom) mvs=mvs.filter(m=>m.date>=rf.dateFrom);
      if(rf.dateTo)   mvs=mvs.filter(m=>m.date<=rf.dateTo+"T23:59:59");
    }
    if(rf.product) mvs=mvs.filter(m=>m.productName.includes(rf.product));
    return mvs;
  }

  if(!ready) return (
    <div style={{ minHeight:"100vh", background:C.bg, display:"flex", flexDirection:"column",
      alignItems:"center", justifyContent:"center", fontFamily:"system-ui", color:C.muted }}>
      <Logo size={52}/><div style={{ marginTop:18, fontSize:13 }}>جارٍ تحميل البيانات...</div>
    </div>
  );
  if(!session) return <LoginPage onLogin={s=>{setSession(s);setTab("dashboard");}}/>;

  const isAdmin=session.role==="admin";
  const todayMvs=data.movements.filter(m=>m.date.startsWith(todayStr()));
  const todayIn=todayMvs.filter(m=>m.type==="in").reduce((s,m)=>s+m.qty,0);
  const todayOut=todayMvs.filter(m=>m.type==="out").reduce((s,m)=>s+m.qty,0);
  const lowStock=data.products.filter(p=>p.minStock>0&&stockOf(p.name)<=p.minStock);
  const filtered=getFiltered();

  const TABS=[
    { id:"dashboard", label:"لوحة القيادة",      icon:"◈" },
    { id:"movement",  label:"تسجيل حركة",         icon:"⊕" },
    ...(isAdmin?[
      { id:"products", label:"المنتجات",           icon:"▣" },
      { id:"report",   label:"التقارير",            icon:"≡" },
      { id:"backup",   label:"النسخ الاحتياطي",    icon:"☁" },
    ]:[]),
  ];

  function goTab(id){ setTab(id); setMenuOpen(false); }

  // ─── RENDER ────────────────────────────────────────────────────────────────
  return (
    <div style={{ minHeight:"100vh", background:C.bg, color:C.text,
      fontFamily:"'Segoe UI',system-ui,sans-serif", direction:"rtl" }}>

      <div style={{ position:"fixed", width:600, height:600, borderRadius:"50%",
        background:`radial-gradient(circle,${C.gold}0e 0%,transparent 70%)`,
        top:-180, right:-180, pointerEvents:"none", zIndex:0 }}/>

      {toast&&<Toast {...toast}/>}
      <input type="file" accept=".json" ref={fileRef} style={{ display:"none" }} onChange={restoreBackup}/>

      {/* ── HEADER ── */}
      <header style={{ background:C.surf, borderBottom:`1px solid ${C.border}`,
        padding:"0 16px", display:"flex", alignItems:"center",
        justifyContent:"space-between", height:60, position:"sticky", top:0, zIndex:300 }}>

        {/* Brand */}
        <div style={{ display:"flex", alignItems:"center", gap:12 }}>
          <Logo size={34}/>
          <div>
            <div style={{ fontSize:16, fontWeight:900, letterSpacing:"0.09em",
              background:`linear-gradient(135deg,${C.goldLt},${C.gold})`,
              WebkitBackgroundClip:"text", WebkitTextFillColor:"transparent" }}>DADAH TECH</div>
            <div style={{ fontSize:10, color:C.muted, letterSpacing:"0.08em", marginTop:-1 }}>نظام إدارة المخزن</div>
          </div>
        </div>

        {/* Right side */}
        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
          {/* User badge — hidden on small screens */}
          <div style={{ display:"flex", alignItems:"center", gap:7 }}>
            <div style={{ width:7, height:7, borderRadius:"50%", background:C.green, boxShadow:`0 0 7px ${C.green}` }}/>
            <span style={{ fontSize:12, fontWeight:700, color:C.goldLt }}>{session.label}</span>
          </div>

          {/* Logout */}
          <button onClick={()=>{setSession(null);setTab("dashboard");setMenuOpen(false);}}
            style={{ padding:"5px 12px", background:"transparent", border:`1px solid ${C.border}`,
              borderRadius:8, color:C.muted, cursor:"pointer", fontSize:12, fontFamily:"inherit" }}>
            خروج
          </button>

          {/* Hamburger */}
          <button onClick={()=>setMenuOpen(o=>!o)}
            style={{ width:40, height:40, background:menuOpen?C.goldDim:"transparent",
              border:`1px solid ${menuOpen?C.gold:C.border}`, borderRadius:9,
              cursor:"pointer", display:"flex", flexDirection:"column",
              alignItems:"center", justifyContent:"center", gap:5, padding:0,
              transition:"all .2s" }}>
            {menuOpen
              ? <span style={{ fontSize:18, color:C.goldLt, lineHeight:1 }}>✕</span>
              : [0,1,2].map(i=>(
                  <span key={i} style={{ width:18, height:2, background:C.muted,
                    borderRadius:2, display:"block",
                    transform:i===1?"scaleX(0.7)":"none", transition:"all .2s" }}/>
                ))
            }
          </button>
        </div>
      </header>

      {/* ── MOBILE DROPDOWN MENU ── */}
      {menuOpen && (
        <>
          {/* Backdrop */}
          <div onClick={()=>setMenuOpen(false)}
            style={{ position:"fixed", inset:0, background:"rgba(0,0,0,.5)", zIndex:198 }}/>

          {/* Menu panel */}
          <div style={{ position:"fixed", top:60, right:0, left:0, zIndex:199,
            background:C.surf, borderBottom:`1px solid ${C.border}`,
            boxShadow:"0 16px 48px rgba(0,0,0,.6)", animation:"menuSlide .2s ease" }}>

            {/* Date */}
            <div style={{ padding:"12px 20px", borderBottom:`1px solid ${C.border}44`,
              fontSize:12, color:C.muted }}>{nowLabel()}</div>

            {/* Nav items */}
            {TABS.map(t=>(
              <button key={t.id} onClick={()=>goTab(t.id)}
                style={{ width:"100%", padding:"16px 20px", background:tab===t.id?C.goldDim:"transparent",
                  border:"none", borderRight:tab===t.id?`3px solid ${C.gold}`:"3px solid transparent",
                  color:tab===t.id?C.goldLt:C.text, fontWeight:tab===t.id?700:400,
                  fontSize:15, fontFamily:"inherit", cursor:"pointer", textAlign:"right",
                  display:"flex", alignItems:"center", gap:14, transition:"all .15s" }}>
                <span style={{ fontSize:18, width:24, textAlign:"center" }}>{t.icon}</span>
                {t.label}
                {tab===t.id&&<span style={{ marginRight:"auto", fontSize:12, color:C.gold }}>● الصفحة الحالية</span>}
              </button>
            ))}
          </div>
        </>
      )}

      {/* ── CONTENT ── */}
      <main style={{ padding:"20px 16px", maxWidth:1040, margin:"0 auto", position:"relative", zIndex:1 }}>

        {/* Page title */}
        <div style={{ marginBottom:20, paddingBottom:14, borderBottom:`1px solid ${C.border}44` }}>
          <div style={{ fontSize:11, color:C.muted, marginBottom:4 }}>{nowLabel()}</div>
          <div style={{ fontSize:20, fontWeight:800, color:C.goldLt }}>
            {TABS.find(t=>t.id===tab)?.icon} {TABS.find(t=>t.id===tab)?.label}
          </div>
        </div>

        {/* ═══ لوحة القيادة ═══ */}
        {tab==="dashboard" && (
          <div>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(160px,1fr))", gap:14, marginBottom:20 }}>
              <Stat icon="📥" label="وارد اليوم"       value={todayIn}              color={C.green} sub={`${todayMvs.filter(m=>m.type==="in").length} عملية`}/>
              <Stat icon="📤" label="صادر اليوم"       value={todayOut}             color={C.amber} sub={`${todayMvs.filter(m=>m.type==="out").length} عملية`}/>
              <Stat icon="▣"  label="إجمالي المنتجات"  value={data.products.length} color={C.gold}  sub={`${data.movements.length} حركة إجمالاً`}/>
              <Stat icon="⚠"  label="تنبيهات النقص"   value={lowStock.length}      color={C.red}   sub={lowStock.length?"يستلزم إعادة تعبئة":"جميع الأصناف طبيعية"}/>
            </div>

            {lowStock.length>0&&(
              <div style={{ background:C.redDim, border:`1px solid ${C.red}44`, borderRadius:12,
                padding:"14px 18px", marginBottom:20 }}>
                <div style={{ fontWeight:700, color:"#ff8080", fontSize:13, marginBottom:10 }}>⚠️ تحذير — مخزون منخفض</div>
                {lowStock.map(p=>(
                  <div key={p.id} style={{ display:"flex", justifyContent:"space-between",
                    padding:"7px 0", borderBottom:`1px solid ${C.red}22`, fontSize:13 }}>
                    <span>{p.name}</span>
                    <span style={{ color:C.red, fontWeight:700 }}>متبقٍ: {stockOf(p.name)} {p.unit} / حد: {p.minStock}</span>
                  </div>
                ))}
              </div>
            )}

            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden", marginBottom:20 }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`,
                fontWeight:700, fontSize:13, color:C.goldLt, display:"flex", justifyContent:"space-between", flexWrap:"wrap", gap:6 }}>
                <span>▣ مستوى المخزون الحالي</span>
                <span style={{ fontSize:11, color:C.muted }}>آخر تحديث: {fmtFull(new Date().toISOString())}</span>
              </div>
              {data.products.length===0
                ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد منتجات — أضف من تبويب المنتجات</div>
                : data.products.map((p,i)=>{
                    const stock=stockOf(p.name); const isLow=p.minStock>0&&stock<=p.minStock;
                    const pct=p.minStock>0?Math.min(100,(stock/(p.minStock*4))*100):50;
                    return (
                      <div key={p.id} style={{ padding:"14px 18px",
                        borderBottom:i<data.products.length-1?`1px solid ${C.border}44`:"none",
                        display:"flex", alignItems:"center", gap:16 }}>
                        <div style={{ flex:1 }}>
                          <div style={{ fontWeight:600, fontSize:14, marginBottom:6 }}>
                            {p.name}
                            <span style={{ marginRight:8, fontSize:11, color:C.muted, fontWeight:400 }}>{p.unit}</span>
                          </div>
                          <div style={{ height:4, background:C.dim, borderRadius:3, overflow:"hidden" }}>
                            <div style={{ height:"100%", width:`${pct}%`,
                              background:isLow?C.red:C.gold, borderRadius:3, transition:"width .5s" }}/>
                          </div>
                        </div>
                        <div style={{ fontWeight:900, fontSize:20, color:isLow?C.red:C.green, minWidth:60, textAlign:"left" }}>
                          {stock} {isLow&&"⚠"}
                        </div>
                      </div>
                    );
                  })
              }
            </div>

            {data.movements.length>0&&(
              <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
                <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`, fontWeight:700, fontSize:13, color:C.goldLt }}>
                  ⏱ آخر الحركات
                </div>
                {data.movements.slice(0,5).map(m=>(
                  <div key={m.id} style={{ display:"flex", justifyContent:"space-between",
                    alignItems:"center", padding:"11px 18px", borderBottom:`1px solid ${C.border}33` }}>
                    <div>
                      <span style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.productName}</span>
                      {m.note&&<div style={{ fontSize:11, color:C.muted }}>{m.note}</div>}
                    </div>
                    <div style={{ textAlign:"left" }}>
                      <div style={{ fontWeight:900, color:m.type==="in"?C.green:C.amber }}>{m.type==="in"?"+":"−"}{m.qty}</div>
                      <div style={{ fontSize:11, color:C.muted }}>{fmtFull(m.date)}</div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* ═══ تسجيل حركة ═══ */}
        {tab==="movement"&&(
          <div style={{ display:"grid", gridTemplateColumns:"minmax(0,420px) minmax(0,1fr)", gap:20 }}>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:22 }}>
              <div style={{ fontWeight:700, fontSize:15, color:C.goldLt, marginBottom:20 }}>⊕ تسجيل حركة مخزنية</div>

              <div style={{ display:"flex", gap:10, marginBottom:20 }}>
                {[{v:"in",label:"📥 وارد",color:C.green},{v:"out",label:"📤 صادر",color:C.amber}].map(t=>(
                  <button key={t.v} onClick={()=>setMv(f=>({...f,type:t.v,productName:"",qty:"",note:""}))}
                    style={{ flex:1, padding:"11px", borderRadius:10, cursor:"pointer", fontFamily:"inherit",
                      border:`2px solid ${mv.type===t.v?t.color:C.border}`,
                      background:mv.type===t.v?t.color+"1a":"transparent",
                      color:mv.type===t.v?t.color:C.muted, fontWeight:700, fontSize:13, transition:"all .2s" }}>
                    {t.label}
                  </button>
                ))}
              </div>

              <div style={{ display:"flex", flexDirection:"column", gap:14 }}>
                {/* Product search */}
                <ProductSearch
                  products={data.products}
                  value={mv.productName}
                  stockOf={stockOf}
                  onChange={name=>setMv(f=>({...f,productName:name}))}/>

                {/* Show selected stock */}
                {mv.productName&&(
                  <div style={{ background:mv.type==="out"?C.amberDim:C.greenDim,
                    border:`1px solid ${mv.type==="out"?C.amber:C.green}44`,
                    borderRadius:8, padding:"9px 14px", fontSize:13, display:"flex", justifyContent:"space-between" }}>
                    <span style={{ color:C.muted }}>المتاح في المخزن:</span>
                    <strong style={{ color:mv.type==="out"?C.amber:C.green }}>
                      {stockOf(mv.productName)} {data.products.find(p=>p.name===mv.productName)?.unit}
                    </strong>
                  </div>
                )}

                <Input label="الكمية" type="number" min="1" placeholder="أدخل الكمية"
                  value={mv.qty} onChange={e=>setMv(f=>({...f,qty:e.target.value}))}/>
                <Input label="ملاحظة (اختياري)" placeholder="مثال: فاتورة رقم 220"
                  value={mv.note} onChange={e=>setMv(f=>({...f,note:e.target.value}))}/>
              </div>

              <Btn onClick={addMovement}
                bg={mv.type==="in"?`linear-gradient(135deg,${C.green},#07845a)`:`linear-gradient(135deg,${C.amber},#a06c0a)`}
                color="#fff" style={{ width:"100%", marginTop:20, justifyContent:"center", fontSize:15, padding:"13px" }}>
                {mv.type==="in"?"📥 حفظ الوارد":"📤 حفظ الصادر"}
              </Btn>
            </div>

            {/* Today log */}
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, overflow:"hidden" }}>
              <div style={{ padding:"14px 18px", borderBottom:`1px solid ${C.border}`,
                fontWeight:700, fontSize:13, color:C.goldLt, display:"flex", justifyContent:"space-between" }}>
                <span>⏱ حركات اليوم</span>
                <span style={{ fontSize:11, color:C.muted }}>{todayMvs.length} حركة</span>
              </div>
              <div style={{ maxHeight:440, overflowY:"auto" }}>
                {todayMvs.length===0
                  ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد حركات اليوم بعد</div>
                  : todayMvs.map(m=>(
                    <div key={m.id} style={{ display:"flex", justifyContent:"space-between",
                      alignItems:"center", padding:"12px 18px", borderBottom:`1px solid ${C.border}33` }}>
                      <div>
                        <div style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.productName}</div>
                        {m.note&&<div style={{ fontSize:11, color:C.muted, marginTop:1 }}>{m.note}</div>}
                        <div style={{ fontSize:10, color:C.dim, marginTop:1 }}>{m.by}</div>
                      </div>
                      <div style={{ textAlign:"left" }}>
                        <div style={{ fontWeight:900, fontSize:16, color:m.type==="in"?C.green:C.amber }}>
                          {m.type==="in"?"+":"−"}{m.qty}
                        </div>
                        <div style={{ fontSize:11, color:C.muted }}>{fmtTime(m.date)}</div>
                      </div>
                    </div>
                  ))
                }
              </div>
            </div>
          </div>
        )}

        {/* ═══ المنتجات ═══ */}
        {tab==="products"&&isAdmin&&(
          <div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:22, marginBottom:20 }}>
              <div style={{ fontWeight:700, fontSize:15, color:C.goldLt, marginBottom:18 }}>▣ إضافة منتج جديد</div>
              <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr", gap:14, marginBottom:16 }}>
                <Input label="اسم المنتج *" placeholder="مثال: أرز بسمتي"
                  value={pd.name} onChange={e=>setPd(f=>({...f,name:e.target.value}))}/>
                <Input label="وحدة القياس" placeholder="كجم / صندوق"
                  value={pd.unit} onChange={e=>setPd(f=>({...f,unit:e.target.value}))}/>
                <Input label="حد أدنى للتنبيه" type="number" placeholder="0"
                  value={pd.minStock} onChange={e=>setPd(f=>({...f,minStock:e.target.value}))}/>
              </div>
              <Btn onClick={addProduct} bg={`linear-gradient(135deg,${C.gold},#8a6010)`} color="#060a02">
                + إضافة المنتج
              </Btn>
            </div>

            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`,
                fontWeight:700, fontSize:13, color:C.goldLt }}>
                قائمة المنتجات ({data.products.length})
              </div>
              {data.products.length===0
                ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد منتجات مضافة بعد</div>
                : <div style={{ overflowX:"auto" }}>
                    <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13, minWidth:560 }}>
                      <thead>
                        <tr style={{ background:C.bg }}>
                          {["المنتج","الوحدة","الحد الأدنى","إجمالي الوارد","إجمالي الصادر","الرصيد",""].map(h=>(
                            <th key={h} style={{ padding:"10px 14px", color:C.muted, fontWeight:600, textAlign:"right", fontSize:11 }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {data.products.map((p,i)=>{
                          const ins=data.movements.filter(m=>m.productName===p.name&&m.type==="in").reduce((s,m)=>s+m.qty,0);
                          const outs=data.movements.filter(m=>m.productName===p.name&&m.type==="out").reduce((s,m)=>s+m.qty,0);
                          const stock=ins-outs; const isLow=p.minStock>0&&stock<=p.minStock;
                          return (
                            <tr key={p.id} style={{ borderBottom:i<data.products.length-1?`1px solid ${C.border}44`:"none" }}>
                              <td style={{ padding:"12px 14px", fontWeight:600 }}>{p.name}</td>
                              <td style={{ padding:"12px 14px", color:C.muted }}>{p.unit}</td>
                              <td style={{ padding:"12px 14px", color:C.muted }}>{p.minStock||"—"}</td>
                              <td style={{ padding:"12px 14px", color:C.green, fontWeight:700 }}>+{ins}</td>
                              <td style={{ padding:"12px 14px", color:C.amber, fontWeight:700 }}>−{outs}</td>
                              <td style={{ padding:"12px 14px", fontWeight:900, color:isLow?C.red:C.text }}>
                                {stock} {isLow&&"⚠"}
                              </td>
                              <td style={{ padding:"12px 14px" }}>
                                <button onClick={()=>deleteProduct(p.id)}
                                  style={{ background:"transparent", border:`1px solid ${C.red}55`,
                                    color:C.red, borderRadius:7, padding:"4px 10px",
                                    cursor:"pointer", fontSize:11, fontFamily:"inherit" }}>حذف</button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
              }
            </div>
          </div>
        )}

        {/* ═══ التقارير ═══ */}
        {tab==="report"&&isAdmin&&(
          <div>
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, padding:20, marginBottom:18 }}>
              <div style={{ fontWeight:700, fontSize:14, color:C.goldLt, marginBottom:16 }}>≡ إعدادات التقرير</div>
              <div style={{ display:"flex", gap:12, flexWrap:"wrap", alignItems:"flex-end" }}>
                <Sel label="الفترة الزمنية" value={rf.period}
                  onChange={e=>setRf(f=>({...f,period:e.target.value}))} style={{ minWidth:180 }}>
                  <option value="daily">📅 اليومي (اليوم)</option>
                  <option value="weekly">📅 الأسبوعي (آخر 7 أيام)</option>
                  <option value="monthly">📅 الشهري (هذا الشهر)</option>
                  <option value="custom">📅 نطاق مخصص</option>
                </Sel>
                {rf.period==="custom"&&<>
                  <Input label="من تاريخ" type="date" value={rf.dateFrom}
                    onChange={e=>setRf(f=>({...f,dateFrom:e.target.value}))}/>
                  <Input label="إلى تاريخ" type="date" value={rf.dateTo}
                    onChange={e=>setRf(f=>({...f,dateTo:e.target.value}))}/>
                </>}
                <Input label="تصفية بالمنتج" placeholder="اسم المنتج..."
                  value={rf.product} onChange={e=>setRf(f=>({...f,product:e.target.value}))}
                  style={{ minWidth:180 }}/>
              </div>
              <div style={{ marginTop:18, paddingTop:16, borderTop:`1px solid ${C.border}44` }}>
                <div style={{ fontSize:11, color:C.muted, fontWeight:600, marginBottom:10 }}>تصدير إلى Excel</div>
                <div style={{ display:"flex", gap:10, flexWrap:"wrap" }}>
                  {[["daily","📊 تقرير يومي"],["weekly","📊 تقرير أسبوعي"],["monthly","📊 تقرير شهري"]].map(([p,l])=>(
                    <Btn key={p} onClick={()=>exportExcel(p)} outline small>{l}</Btn>
                  ))}
                </div>
              </div>
            </div>

            <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:18 }}>
              {[
                { label:"إجمالي الوارد",   value:filtered.filter(m=>m.type==="in").reduce((s,m)=>s+m.qty,0),  color:C.green, sub:`${filtered.filter(m=>m.type==="in").length} عملية` },
                { label:"إجمالي الصادر",  value:filtered.filter(m=>m.type==="out").reduce((s,m)=>s+m.qty,0), color:C.amber, sub:`${filtered.filter(m=>m.type==="out").length} عملية` },
                { label:"إجمالي الحركات", value:filtered.length, color:C.gold },
              ].map((s,i)=>(
                <div key={i} style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:12, padding:"16px 18px" }}>
                  <div style={{ fontSize:26, fontWeight:900, color:s.color }}>{s.value}</div>
                  <div style={{ fontSize:12, color:C.muted, marginTop:4 }}>{s.label}</div>
                  {s.sub&&<div style={{ fontSize:11, color:C.dim, marginTop:2 }}>{s.sub}</div>}
                </div>
              ))}
            </div>

            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:14, overflow:"hidden" }}>
              <div style={{ padding:"13px 18px", borderBottom:`1px solid ${C.border}`,
                fontWeight:700, fontSize:13, color:C.goldLt }}>
                سجل الحركات ({filtered.length} إدخال)
              </div>
              <div style={{ maxHeight:460, overflowY:"auto" }}>
                {filtered.length===0
                  ? <div style={{ padding:48, textAlign:"center", color:C.muted, fontSize:13 }}>لا توجد حركات تطابق الفلتر</div>
                  : filtered.map(m=>(
                    <div key={m.id} style={{ display:"flex", justifyContent:"space-between",
                      alignItems:"center", padding:"11px 18px", borderBottom:`1px solid ${C.border}33` }}>
                      <div>
                        <div style={{ fontWeight:600, fontSize:13 }}>{m.type==="in"?"📥":"📤"} {m.productName}</div>
                        {m.note&&<div style={{ fontSize:11, color:C.muted, marginTop:1 }}>{m.note}</div>}
                        <div style={{ fontSize:10, color:C.dim, marginTop:1 }}>بواسطة: {m.by}</div>
                      </div>
                      <div style={{ textAlign:"left" }}>
                        <div style={{ fontWeight:900, color:m.type==="in"?C.green:C.amber }}>
                          {m.type==="in"?"+":"−"}{m.qty}
                        </div>
                        <div style={{ fontSize:11, color:C.muted }}>{fmtFull(m.date)}</div>
                      </div>
                    </div>
                  ))
                }
              </div>
            </div>
          </div>
        )}

        {/* ═══ النسخ الاحتياطي ═══ */}
        {tab==="backup"&&isAdmin&&(
          <div style={{ maxWidth:600 }}>
            {/* تنزيل */}
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:24, marginBottom:18 }}>
              <div style={{ display:"flex", gap:14, marginBottom:18 }}>
                <div style={{ width:44, height:44, borderRadius:11, background:C.goldDim,
                  display:"flex", alignItems:"center", justifyContent:"center", fontSize:22, flexShrink:0 }}>💾</div>
                <div>
                  <div style={{ fontWeight:700, fontSize:15, marginBottom:4 }}>تنزيل نسخة احتياطية</div>
                  <div style={{ fontSize:13, color:C.muted, lineHeight:1.6 }}>
                    يحفظ جميع بيانات المخزن (منتجات + حركات) في ملف JSON.
                  </div>
                </div>
              </div>
              <div style={{ background:C.bg, borderRadius:9, padding:"11px 14px", fontSize:12,
                color:C.muted, marginBottom:16, fontFamily:"monospace" }}>
                dadah-backup-{todayStr()}.json · ~{Math.round(JSON.stringify(data).length/1024)} كيلوبايت
                · {data.products.length} منتج · {data.movements.length} حركة
              </div>
              <Btn onClick={downloadBackup} bg={`linear-gradient(135deg,${C.gold},#8a6010)`} color="#060a02">
                💾 تنزيل النسخة الاحتياطية
              </Btn>
            </div>

            {/* استرجاع */}
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:24, marginBottom:18 }}>
              <div style={{ display:"flex", gap:14, marginBottom:18 }}>
                <div style={{ width:44, height:44, borderRadius:11, background:"rgba(37,99,235,0.15)",
                  display:"flex", alignItems:"center", justifyContent:"center", fontSize:22, flexShrink:0 }}>📂</div>
                <div>
                  <div style={{ fontWeight:700, fontSize:15, marginBottom:4 }}>استرجاع نسخة احتياطية</div>
                  <div style={{ fontSize:13, color:C.muted, lineHeight:1.6 }}>
                    سيتم <span style={{ color:C.red }}>استبدال</span> جميع البيانات الحالية بالنسخة المختارة.
                  </div>
                </div>
              </div>
              <div style={{ background:C.redDim, border:`1px solid ${C.red}33`, borderRadius:8,
                padding:"9px 13px", fontSize:12, color:"#ff8080", marginBottom:14 }}>
                ⚠️ تأكد من تنزيل نسخة احتياطية من البيانات الحالية أولاً
              </div>
              <Btn onClick={()=>fileRef.current.click()} outline>
                📂 اختر ملف النسخة الاحتياطية (.json)
              </Btn>
            </div>

            {/* Google Drive */}
            <div style={{ background:C.card, border:`1px solid ${C.border}`, borderRadius:16, padding:24 }}>
              <div style={{ display:"flex", gap:14, marginBottom:16 }}>
                <div style={{ width:44, height:44, borderRadius:11, background:C.greenDim,
                  display:"flex", alignItems:"center", justifyContent:"center", fontSize:22, flexShrink:0 }}>☁</div>
                <div>
                  <div style={{ fontWeight:700, fontSize:15, marginBottom:4 }}>Google Drive (يدوي)</div>
                  <div style={{ fontSize:13, color:C.muted }}>خطوات رفع النسخة على جوجل درايف:</div>
                </div>
              </div>
              {["اضغط «تنزيل النسخة الاحتياطية» أعلاه","افتح drive.google.com","اسحب الملف وأفلته في Drive","احفظه في مجلد «DADAH Backups»"].map((s,i)=>(
                <div key={i} style={{ display:"flex", gap:12, padding:"8px 0",
                  borderBottom:i<3?`1px solid ${C.border}44`:"none", fontSize:13 }}>
                  <span style={{ color:C.gold, fontWeight:700, minWidth:22 }}>{i+1}.</span>
                  <span style={{ color:C.muted }}>{s}</span>
                </div>
              ))}
              <div style={{ marginTop:14, padding:"10px 13px", background:C.greenDim,
                border:`1px solid ${C.green}33`, borderRadius:8, fontSize:12, color:C.green }}>
                💡 نصيحة: سمّ الملف مثل dadah-2025-01-15.json لتسهيل التنظيم
              </div>
            </div>
          </div>
        )}

      </main>

      <style>{`
        @keyframes toastIn{from{opacity:0;transform:translateX(-50%) translateY(-12px)}to{opacity:1;transform:translateX(-50%) translateY(0)}}
        @keyframes menuSlide{from{opacity:0;transform:translateY(-10px)}to{opacity:1;transform:translateY(0)}}
        *{box-sizing:border-box;}
        ::-webkit-scrollbar{width:5px;height:5px;}
        ::-webkit-scrollbar-track{background:transparent;}
        ::-webkit-scrollbar-thumb{background:${C.border};border-radius:4px;}
        select option{background:${C.bg};}
        input[type=date]::-webkit-calendar-picker-indicator{filter:invert(0.5);}
        @media(max-width:600px){
          main>div[style*="grid-template-columns"]{grid-template-columns:1fr!important;}
        }
      `}</style>
    </div>
  );
}
