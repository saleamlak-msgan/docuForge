import { useState, useRef, useEffect } from "react";
import { PublicClientApplication, InteractionRequiredAuthError } from "@azure/msal-browser";

const API_BASE = "http://localhost:8000";

const msalConfig = {
  auth: {
    clientId: "48519bd9-8dd2-42e8-bf23-dd1d8c511504",
    authority: "https://login.microsoftonline.com/0e2f1dc9-570d-4339-b890-0266f300e95c",
    redirectUri: "http://localhost:5173",
  },
  cache: { cacheLocation: "sessionStorage" },
};

const scopes = ["openid", "profile", "email", "User.Read"];
const msalInstance = new PublicClientApplication(msalConfig);

// ── Icons ─────────────────────────────────────────────────────────────────────
const MicrosoftIcon = () => (
  <svg width="20" height="20" viewBox="0 0 21 21">
    <rect x="1" y="1" width="9" height="9" fill="#f25022"/>
    <rect x="11" y="1" width="9" height="9" fill="#7fba00"/>
    <rect x="1" y="11" width="9" height="9" fill="#00a4ef"/>
    <rect x="11" y="11" width="9" height="9" fill="#ffb900"/>
  </svg>
);
const SparkIcon = () => (
  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
    <path d="M12 2L9.5 9.5 2 12l7.5 2.5L12 22l2.5-7.5L22 12l-7.5-2.5z"/>
  </svg>
);
const UploadIcon = () => (
  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
  </svg>
);
const DownloadIcon = () => (
  <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
  </svg>
);
const SignOutIcon = () => (
  <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
    <path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>
  </svg>
);
const Spinner = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" style={{animation:"mmcy-spin 0.8s linear infinite"}}>
    <path d="M12 2v4M12 18v4M4.93 4.93l2.83 2.83M16.24 16.24l2.83 2.83M2 12h4M18 12h4M4.93 19.07l2.83-2.83M16.24 7.76l2.83-2.83"/>
  </svg>
);

// ── Signature Canvas ──────────────────────────────────────────────────────────
function SignatureCanvas({ onSave, onClear }) {
  const canvasRef = useRef(null);
  const drawing   = useRef(false);
  const lastPos   = useRef(null);
  const [hasDrawn, setHasDrawn] = useState(false);

  useEffect(() => {
    const canvas = canvasRef.current;
    const ctx    = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.strokeStyle = "#0a1628";
    ctx.lineWidth   = 2;
    ctx.lineCap     = "round";
    ctx.lineJoin    = "round";
  }, []);

  const getPos = (e) => {
    const rect = canvasRef.current.getBoundingClientRect();
    const src  = e.touches ? e.touches[0] : e;
    return { x: src.clientX - rect.left, y: src.clientY - rect.top };
  };
  const start = (e) => { e.preventDefault(); drawing.current = true; lastPos.current = getPos(e); setHasDrawn(true); };
  const move  = (e) => {
    e.preventDefault();
    if (!drawing.current) return;
    const ctx = canvasRef.current.getContext("2d");
    const pos = getPos(e);
    ctx.beginPath();
    ctx.moveTo(lastPos.current.x, lastPos.current.y);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
    lastPos.current = pos;
  };
  const stop  = (e) => { e.preventDefault(); drawing.current = false; };
  const clear = () => {
    const ctx = canvasRef.current.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvasRef.current.width, canvasRef.current.height);
    setHasDrawn(false); onClear();
  };
  const save = () => { if (!hasDrawn) return; onSave(canvasRef.current.toDataURL("image/png")); };

  return (
    <div>
      <div style={{ border:"2px solid #3b82f6", borderRadius:8, overflow:"hidden", background:"#fff", cursor:"crosshair", touchAction:"none" }}>
        <canvas ref={canvasRef} width={580} height={120}
          onMouseDown={start} onMouseMove={move} onMouseUp={stop} onMouseLeave={stop}
          onTouchStart={start} onTouchMove={move} onTouchEnd={stop}
        />
      </div>
      <div style={{ display:"flex", gap:8, marginTop:8 }}>
        <button onClick={clear} style={{ flex:1, padding:"9px 0", background:"transparent", border:"1px solid #4b5563", borderRadius:6, fontSize:12, color:"#d1d5db", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", fontWeight:500, transition:"all 0.15s" }}
          onMouseEnter={e => { e.currentTarget.style.borderColor="#9ca3af"; e.currentTarget.style.color="#ffffff"; }}
          onMouseLeave={e => { e.currentTarget.style.borderColor="#4b5563"; e.currentTarget.style.color="#d1d5db"; }}
        >Clear</button>
        <button onClick={save} disabled={!hasDrawn} style={{ flex:2, padding:"9px 0", background:hasDrawn?"#2563eb":"transparent", border:hasDrawn?"1px solid #3b82f6":"1px solid #374151", borderRadius:6, fontSize:12, color:hasDrawn?"#ffffff":"#6b7280", cursor:hasDrawn?"pointer":"not-allowed", fontWeight:600, fontFamily:"'DM Sans',sans-serif", transition:"all 0.2s" }}>
          {hasDrawn ? "✓  Save Signature" : "Save Signature"}
        </button>
      </div>
    </div>
  );
}

// ── Login Page ────────────────────────────────────────────────────────────────
function LoginPage({ msalReady }) {
  const [loading, setLoading] = useState(false);
  const [error, setError]     = useState(null);

  const handleLogin = async () => {
    if (!msalReady) return;
    setLoading(true); setError(null);
    try {
      await msalInstance.loginRedirect({ scopes });
    } catch (e) {
      setError(`${e.errorCode || e.name}: ${e.message}`);
      setLoading(false);
    }
  };

  return (
    <div style={{ minHeight:"100vh", display:"flex", background:"#060f1e", position:"relative", overflow:"hidden" }}>
      {/* bg */}
      <div style={{ position:"absolute", inset:0, pointerEvents:"none" }}>
        <div style={{ position:"absolute", top:"-20%", right:"-10%", width:700, height:700, borderRadius:"50%", background:"radial-gradient(circle, rgba(37,99,235,0.07) 0%, transparent 65%)" }}/>
        <div style={{ position:"absolute", bottom:"-15%", left:"-8%", width:550, height:550, borderRadius:"50%", background:"radial-gradient(circle, rgba(15,32,64,0.5) 0%, transparent 70%)" }}/>
        <svg style={{ position:"absolute", inset:0, width:"100%", height:"100%", opacity:0.04 }}>
          <defs><pattern id="g" width="56" height="56" patternUnits="userSpaceOnUse"><path d="M 56 0 L 0 0 0 56" fill="none" stroke="#93c5fd" strokeWidth="0.6"/></pattern></defs>
          <rect width="100%" height="100%" fill="url(#g)"/>
        </svg>
      </div>

      {/* Left branding */}
      <div style={{ flex:"0 0 42%", display:"flex", flexDirection:"column", justifyContent:"center", padding:"64px 56px", borderRight:"1px solid rgba(255,255,255,0.07)", position:"relative" }}>
        <div style={{ marginBottom:56 }}>
          <div style={{ fontFamily:"'Barlow',sans-serif", fontWeight:800, fontSize:26, color:"#ffffff", letterSpacing:"0.14em" }}>MMCY</div>
        </div>
        <div style={{ fontSize:11, letterSpacing:"0.22em", color:"#60a5fa", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700, marginBottom:16 }}>Internal Tool</div>
        <h1 style={{ fontSize:46, fontWeight:800, color:"#ffffff", lineHeight:1.0, fontFamily:"'Barlow',sans-serif", textTransform:"uppercase", marginBottom:20 }}>
          Template<br/>Formatter
        </h1>
        <p style={{ fontSize:15, color:"#cbd5e1", lineHeight:1.85, fontFamily:"'DM Sans',sans-serif", maxWidth:310, marginBottom:56 }}>
          Upload your team's documents and reports — automatically formatted into the official MMCY company template, ISO 9001 &amp; ISO 27001 compliant.
        </p>
        <div style={{ borderTop:"1px solid rgba(255,255,255,0.1)", paddingTop:28 }}>
          <div style={{ fontSize:10, color:"#6b7280", letterSpacing:"0.16em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", marginBottom:14 }}>Capabilities</div>
          <div style={{ display:"flex", flexWrap:"wrap", gap:8 }}>
            {["Template Injection","MS Auth","ISO 9001","ISO 27001"].map(t => (
              <span key={t} style={{ fontSize:11, color:"#93c5fd", padding:"4px 12px", border:"1px solid #1e40af", borderRadius:20, fontFamily:"'DM Sans',sans-serif" }}>{t}</span>
            ))}
          </div>
        </div>
      </div>

      {/* Right sign-in */}
      <div style={{ flex:1, display:"flex", alignItems:"center", justifyContent:"center", padding:52 }}>
        <div style={{ width:"100%", maxWidth:380 }}>
          <h2 style={{ fontSize:26, fontWeight:700, color:"#ffffff", fontFamily:"'Barlow',sans-serif", textTransform:"uppercase", letterSpacing:"0.04em", marginBottom:10 }}>Sign In</h2>
          <p style={{ fontSize:14, color:"#cbd5e1", fontFamily:"'DM Sans',sans-serif", marginBottom:36, lineHeight:1.6 }}>Use your MMCY Office 365 account to access the document generator.</p>

          <button onClick={handleLogin} disabled={loading || !msalReady} style={{
            width:"100%", padding:"16px 20px",
            background: loading ? "#1e293b" : "#ffffff",
            border:"none", borderRadius:10,
            cursor:(loading||!msalReady)?"not-allowed":"pointer",
            display:"flex", alignItems:"center", justifyContent:"center", gap:12,
            fontSize:15, fontWeight:700, color: loading ? "#6b7280" : "#0a1628",
            fontFamily:"'DM Sans',sans-serif", transition:"all 0.2s",
            boxShadow: loading ? "none" : "0 4px 28px rgba(0,0,0,0.5)",
          }}
            onMouseEnter={e => { if(!loading){ e.currentTarget.style.transform="translateY(-2px)"; e.currentTarget.style.boxShadow="0 8px 32px rgba(0,0,0,0.6)"; }}}
            onMouseLeave={e => { e.currentTarget.style.transform="translateY(0)"; e.currentTarget.style.boxShadow=loading?"none":"0 4px 28px rgba(0,0,0,0.5)"; }}
          >
            {loading ? <Spinner /> : <MicrosoftIcon />}
            {loading ? "Redirecting to Microsoft..." : "Sign in with Microsoft"}
          </button>

          {error && (
            <div style={{ marginTop:14, padding:"13px 16px", background:"rgba(239,68,68,0.1)", border:"1px solid rgba(239,68,68,0.3)", borderRadius:8, fontSize:13, color:"#fca5a5", fontFamily:"'DM Sans',sans-serif" }}>{error}</div>
          )}

          <div style={{ marginTop:28, padding:"14px 18px", background:"rgba(255,255,255,0.03)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:8, fontSize:12, color:"#94a3b8", fontFamily:"'DM Sans',sans-serif", lineHeight:1.7 }}>
            🔒 &nbsp;Secured with Microsoft Entra ID · ISO 27001 Certified
          </div>
          <div style={{ marginTop:44, textAlign:"center", fontSize:10, color:"#374151", fontFamily:"'DM Sans',sans-serif", letterSpacing:"0.14em" }}>
            AMPLIFY YOUR TEAM. ACHIEVE MORE.
          </div>
        </div>
      </div>
    </div>
  );
}

// ── Main App ──────────────────────────────────────────────────────────────────
export default function MMCYDocGen() {
  const [account, setAccount]           = useState(null);
  const [msalReady, setMsalReady]       = useState(false);
  const [mode, setMode]                 = useState("topic");
  const [topic, setTopic]               = useState("");
  const [file, setFile]                 = useState(null);
  const [approvedBy, setApprovedBy]     = useState("");
  const [signatureB64, setSignatureB64] = useState(null);
  const [sigSaved, setSigSaved]         = useState(false);
  const [loading, setLoading]           = useState(false);
  const [result, setResult]             = useState(null);
  const [error, setError]               = useState(null);
  const [dragOver, setDragOver]         = useState(false);

  useEffect(() => {
    const init = async () => {
      try {
        await msalInstance.initialize();
        const r = await msalInstance.handleRedirectPromise();
        if (r) { setAccount(r.account); }
        else {
          const accounts = msalInstance.getAllAccounts();
          if (accounts.length > 0) {
            try { await msalInstance.acquireTokenSilent({ scopes, account: accounts[0] }); setAccount(accounts[0]); } catch {}
          }
        }
      } catch (e) { console.error("MSAL init:", e); }
      finally { setMsalReady(true); }
    };
    init();
  }, []);

  const handleLogout = () => { msalInstance.logoutRedirect(); setAccount(null); };

  const getToken = async () => {
    try { return (await msalInstance.acquireTokenSilent({ scopes, account })).idToken; }
    catch (e) {
      if (e instanceof InteractionRequiredAuthError) { await msalInstance.loginRedirect({ scopes }); }
      throw e;
    }
  };

  const handleGenerate = async () => {
    setError(null); setResult(null); setLoading(true);
    try {
      const token = await getToken();
      if (mode === "topic") {
        if (!topic.trim()) { setError("Please enter a topic."); setLoading(false); return; }
        const res  = await fetch(`${API_BASE}/generate/topic`, {
          method:"POST", headers:{"Content-Type":"application/json","Authorization":`Bearer ${token}`},
          body: JSON.stringify({ topic, approved_by:approvedBy, signature_b64:signatureB64 }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Generation failed");
        setResult(data);
      } else {
        if (!file) { setError("Please upload a draft file."); setLoading(false); return; }
        const form = new FormData();
        form.append("file", file); form.append("approved_by", approvedBy);
        if (signatureB64) form.append("signature_b64", signatureB64);
        const res  = await fetch(`${API_BASE}/generate/draft`, {
          method:"POST", headers:{"Authorization":`Bearer ${token}`}, body:form,
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Generation failed");
        setResult(data);
      }
    } catch (e) { setError(e.message); }
    finally { setLoading(false); }
  };

  if (!account) return <LoginPage msalReady={msalReady} />;

  const userName  = account.name || account.username;
  const userEmail = account.username;
  const initials  = userName.split(" ").map(n => n[0]).join("").toUpperCase().slice(0, 2);

  // Shared input style — high contrast
  const inp = {
    width:"100%", padding:"12px 16px",
    background:"#111827",
    border:"1px solid #4b5563",
    borderRadius:8, color:"#f9fafb",
    fontSize:14, fontFamily:"'DM Sans',sans-serif",
    transition:"border-color 0.15s, box-shadow 0.15s",
  };

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Barlow:wght@600;700;800&family=DM+Sans:wght@400;500;600;700&display=swap');
        *, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
        body { background:#060f1e; color:#f1f5f9; font-family:'DM Sans',sans-serif; min-height:100vh; }
        @keyframes mmcy-spin   { to { transform:rotate(360deg); } }
        @keyframes mmcy-fadeUp { from { opacity:0; transform:translateY(12px); } to { opacity:1; transform:translateY(0); } }
        @keyframes mmcy-in     { from { opacity:0; transform:translateX(-6px); } to { opacity:1; transform:translateX(0); } }
        ::-webkit-scrollbar { width:4px; }
        ::-webkit-scrollbar-thumb { background:#1e3a5f; border-radius:4px; }
        button:focus, input:focus, textarea:focus { outline:none; }
        input::placeholder, textarea::placeholder { color:#6b7280 !important; font-size:13px; }
      `}</style>

      {/* ── Nav ─────────────────────────────────────────────────────────────── */}
      <nav style={{ height:60, padding:"0 32px", borderBottom:"1px solid #1f2937", display:"flex", alignItems:"center", justifyContent:"space-between", background:"#0a1628", position:"sticky", top:0, zIndex:10, boxShadow:"0 1px 12px rgba(0,0,0,0.4)" }}>
        <div style={{ display:"flex", alignItems:"center", gap:16 }}>
          <div style={{ fontFamily:"'Barlow',sans-serif", fontWeight:800, fontSize:20, color:"#ffffff", letterSpacing:"0.12em" }}>MMCY</div>
          <div style={{ width:1, height:22, background:"#1f2937" }}/>
          <span style={{ fontSize:12, color:"#9ca3af", letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:600 }}>Template Formatter</span>
        </div>
        <div style={{ display:"flex", alignItems:"center", gap:14 }}>
          <div style={{ display:"flex", alignItems:"center", gap:10 }}>
            <div style={{ width:34, height:34, borderRadius:8, background:"linear-gradient(135deg,#1d4ed8,#3b82f6)", display:"flex", alignItems:"center", justifyContent:"center", fontSize:13, fontWeight:700, color:"#fff", fontFamily:"'Barlow',sans-serif" }}>{initials}</div>
            <div>
              <div style={{ fontSize:13, fontWeight:600, color:"#f9fafb", fontFamily:"'DM Sans',sans-serif" }}>{userName}</div>
              <div style={{ fontSize:11, color:"#9ca3af", fontFamily:"'DM Sans',sans-serif" }}>{userEmail}</div>
            </div>
          </div>
          <div style={{ width:1, height:22, background:"#1f2937" }}/>
          <button onClick={handleLogout} style={{ display:"flex", alignItems:"center", gap:6, background:"transparent", border:"1px solid #374151", borderRadius:7, padding:"7px 14px", color:"#9ca3af", fontSize:12, cursor:"pointer", transition:"all 0.15s", fontFamily:"'DM Sans',sans-serif", fontWeight:500 }}
            onMouseEnter={e => { e.currentTarget.style.borderColor="#f87171"; e.currentTarget.style.color="#fca5a5"; e.currentTarget.style.background="rgba(239,68,68,0.06)"; }}
            onMouseLeave={e => { e.currentTarget.style.borderColor="#374151"; e.currentTarget.style.color="#9ca3af"; e.currentTarget.style.background="transparent"; }}
          ><SignOutIcon /> Sign out</button>
        </div>
      </nav>

      {/* ── Page ─────────────────────────────────────────────────────────────── */}
      <div style={{ maxWidth:720, margin:"0 auto", padding:"52px 28px 96px" }}>

        {/* Page header */}
        <div style={{ marginBottom:40, animation:"mmcy-fadeUp 0.4s ease" }}>
          <div style={{ fontSize:11, letterSpacing:"0.22em", color:"#60a5fa", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700, marginBottom:12 }}>MMCY Internal · ISO 9001 &amp; 27001 Compliant</div>
          <h1 style={{ fontSize:34, fontWeight:800, color:"#ffffff", fontFamily:"'Barlow',sans-serif", textTransform:"uppercase", letterSpacing:"0.02em", marginBottom:10 }}>Document Template Formatter</h1>
          <p style={{ fontSize:14, color:"#cbd5e1", fontFamily:"'DM Sans',sans-serif", lineHeight:1.6 }}>
            Upload your team report or document — it will be automatically injected into the official MMCY company template, ready for submission. Signed in as <strong style={{color:"#93c5fd", fontWeight:700}}>{userName}</strong>.
          </p>
        </div>

        {/* Card */}
        <div style={{ background:"#0d1b2e", border:"1px solid #1f2937", borderRadius:14, overflow:"hidden", boxShadow:"0 12px 48px rgba(0,0,0,0.6)", animation:"mmcy-fadeUp 0.5s ease" }}>

          {/* Tabs */}
          <div style={{ display:"flex", borderBottom:"1px solid #1f2937", background:"#0a1628" }}>
            {[{ key:"topic", label:"By Topic", icon:<SparkIcon/> }, { key:"draft", label:"Upload Document", icon:<UploadIcon/> }].map(tab => (
              <button key={tab.key} onClick={() => { setMode(tab.key); setResult(null); setError(null); }} style={{
                flex:1, padding:"16px 20px",
                display:"flex", alignItems:"center", justifyContent:"center", gap:8,
                background: mode===tab.key ? "#0d1b2e" : "transparent",
                border:"none",
                borderBottom: mode===tab.key ? "2px solid #3b82f6" : "2px solid transparent",
                color: mode===tab.key ? "#ffffff" : "#9ca3af",
                fontSize:12, fontWeight:700, cursor:"pointer", transition:"all 0.15s",
                fontFamily:"'DM Sans',sans-serif", letterSpacing:"0.1em", textTransform:"uppercase",
              }}>{tab.icon} {tab.label}</button>
            ))}
          </div>

          <div style={{ padding:"32px 36px 36px" }}>

            {/* Topic */}
            {mode === "topic" && (
              <div style={{ marginBottom:26, animation:"mmcy-in 0.25s ease" }}>
                <div style={{ fontSize:12, color:"#e5e7eb", display:"block", marginBottom:8, letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700 }}>Document / Report Title or Topic</div>
                <textarea value={topic} onChange={e => setTopic(e.target.value)}
                  placeholder="e.g. Weekly IT Status Report — Week 20, May 2025..."
                  rows={4} style={{ ...inp, resize:"vertical", lineHeight:1.65 }}
                  onFocus={e => { e.target.style.borderColor="#3b82f6"; e.target.style.boxShadow="0 0 0 3px rgba(59,130,246,0.15)"; }}
                  onBlur={e => { e.target.style.borderColor="#4b5563"; e.target.style.boxShadow="none"; }}
                />
              </div>
            )}

            {/* Draft */}
            {mode === "draft" && (
              <div style={{ marginBottom:26, animation:"mmcy-in 0.25s ease" }}>
                <div style={{ fontSize:12, color:"#e5e7eb", display:"block", marginBottom:8, letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700 }}>Upload Your Document or Report</div>
                <div
                  onClick={() => document.getElementById("file-inp").click()}
                  onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                  onDragLeave={() => setDragOver(false)}
                  onDrop={e => { e.preventDefault(); setDragOver(false); setFile(e.dataTransfer.files[0]); }}
                  style={{ border:`2px dashed ${dragOver?"#3b82f6":file?"#60a5fa":"#4b5563"}`, borderRadius:10, padding:"32px 20px", textAlign:"center", cursor:"pointer", transition:"all 0.15s", background:dragOver?"rgba(59,130,246,0.05)":"rgba(17,24,39,0.5)" }}
                >
                  {file
                    ? <div style={{ fontSize:14, color:"#93c5fd", fontWeight:600, fontFamily:"'DM Sans',sans-serif" }}>📄 &nbsp;{file.name}<br/><span style={{ fontSize:12, color:"#9ca3af", fontWeight:400 }}>{(file.size/1024).toFixed(1)} KB · Click to change</span></div>
                    : <div style={{ fontSize:14, color:"#d1d5db", fontFamily:"'DM Sans',sans-serif", lineHeight:1.8 }}>
                        Drop your <strong style={{color:"#ffffff"}}>.docx / .txt / .md</strong> report here<br/>
                        <span style={{color:"#60a5fa", fontSize:13}}>or click to browse files</span><br/>
                        <span style={{color:"#6b7280", fontSize:12}}>It will be formatted into the MMCY company template</span>
                      </div>
                  }
                </div>
                <input id="file-inp" type="file" accept=".docx,.txt,.md" onChange={e => setFile(e.target.files[0])} style={{ display:"none" }}/>
              </div>
            )}

            {/* Divider */}
            <div style={{ height:1, background:"#1f2937", margin:"0 0 26px" }}/>

            {/* Prepared By */}
            <div style={{ marginBottom:18 }}>
              <div style={{ fontSize:12, color:"#e5e7eb", marginBottom:8, letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700 }}>
                Prepared By &nbsp;
                <span style={{ color:"#4ade80", textTransform:"none", letterSpacing:0, fontSize:11, fontWeight:500 }}>↳ auto-filled · appears on the template header</span>
              </div>
              <input value={userName} readOnly style={{ ...inp, color:"#9ca3af", cursor:"not-allowed", border:"1px solid #374151", background:"#0a1628" }}/>
            </div>

            {/* Approved By */}
            <div style={{ marginBottom:26 }}>
              <div style={{ fontSize:12, color:"#e5e7eb", marginBottom:8, letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700 }}>
                Approved By &nbsp;
                <span style={{ color:"#9ca3af", textTransform:"none", letterSpacing:0, fontSize:11, fontWeight:400 }}>optional</span>
              </div>
              <input value={approvedBy} onChange={e => setApprovedBy(e.target.value)}
                placeholder="Enter approver's full name..."
                style={inp}
                onFocus={e => { e.target.style.borderColor="#3b82f6"; e.target.style.boxShadow="0 0 0 3px rgba(59,130,246,0.15)"; }}
                onBlur={e => { e.target.style.borderColor="#4b5563"; e.target.style.boxShadow="none"; }}
              />
            </div>

            {/* Signature */}
            <div style={{ marginBottom:30 }}>
              <div style={{ fontSize:12, color:"#e5e7eb", marginBottom:8, letterSpacing:"0.08em", textTransform:"uppercase", fontFamily:"'DM Sans',sans-serif", fontWeight:700 }}>
                Your Signature &nbsp;
                {sigSaved && <span style={{ color:"#4ade80", textTransform:"none", letterSpacing:0, fontSize:11, fontWeight:500 }}>✓ Saved</span>}
              </div>
              <SignatureCanvas
                onSave={b64 => { setSignatureB64(b64); setSigSaved(true); }}
                onClear={() => { setSignatureB64(null); setSigSaved(false); }}
              />
            </div>

            {/* Error */}
            {error && (
              <div style={{ marginBottom:18, padding:"13px 16px", background:"rgba(239,68,68,0.1)", border:"1px solid rgba(239,68,68,0.3)", borderRadius:8, fontSize:13, color:"#fca5a5", fontFamily:"'DM Sans',sans-serif", fontWeight:500 }}>
                ⚠ &nbsp;{error}
              </div>
            )}

            {/* Result */}
            {result && (
              <div style={{ marginBottom:18, padding:"20px 24px", background:"rgba(34,197,94,0.07)", border:"1px solid rgba(34,197,94,0.25)", borderRadius:10, animation:"mmcy-fadeUp 0.3s ease" }}>
                <div style={{ fontSize:12, color:"#4ade80", fontWeight:700, marginBottom:14, fontFamily:"'DM Sans',sans-serif", letterSpacing:"0.08em", textTransform:"uppercase" }}>✓ &nbsp;Document Ready</div>
                <a href={`${API_BASE}${result.download_url}`} download={result.filename} style={{ display:"inline-flex", alignItems:"center", gap:8, padding:"11px 22px", borderRadius:8, background:"#166534", border:"1px solid #22c55e", color:"#dcfce7", fontSize:14, fontWeight:600, textDecoration:"none", fontFamily:"'DM Sans',sans-serif", transition:"background 0.15s" }}
                  onMouseEnter={e => e.currentTarget.style.background="#15803d"}
                  onMouseLeave={e => e.currentTarget.style.background="#166534"}
                >
                  <DownloadIcon /> Download .docx
                </a>
              </div>
            )}

            {/* Generate */}
            <button onClick={handleGenerate} disabled={loading} style={{
              width:"100%", padding:"15px 24px",
              background: loading ? "#1f2937" : "linear-gradient(135deg,#1d4ed8 0%,#2563eb 50%,#3b82f6 100%)",
              border: loading ? "1px solid #374151" : "1px solid #60a5fa",
              borderRadius:10, color: loading ? "#6b7280" : "#ffffff",
              fontSize:14, fontWeight:700, cursor: loading?"not-allowed":"pointer",
              display:"flex", alignItems:"center", justifyContent:"center", gap:10,
              transition:"all 0.2s", fontFamily:"'DM Sans',sans-serif",
              letterSpacing:"0.1em", textTransform:"uppercase",
              boxShadow: loading ? "none" : "0 4px 24px rgba(37,99,235,0.4)",
            }}
              onMouseEnter={e => { if(!loading){ e.currentTarget.style.boxShadow="0 8px 32px rgba(37,99,235,0.55)"; e.currentTarget.style.transform="translateY(-1px)"; }}}
              onMouseLeave={e => { if(!loading){ e.currentTarget.style.boxShadow="0 4px 24px rgba(37,99,235,0.4)"; e.currentTarget.style.transform="translateY(0)"; }}}
            >
              {loading ? <><Spinner /> Formatting Document…</> : <><SparkIcon /> Format into MMCY Template</>}
            </button>
          </div>
        </div>

        {/* Footer */}
        <div style={{ marginTop:36, textAlign:"center", fontSize:11, color:"#374151", fontFamily:"'DM Sans',sans-serif", letterSpacing:"0.14em" }}>
          AMPLIFY YOUR TEAM. ACHIEVE MORE. &nbsp;·&nbsp; MMCY © 2025
        </div>
      </div>
    </>
  );
}