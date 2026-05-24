import { useState, useRef, useEffect } from "react";
import { PublicClientApplication, InteractionRequiredAuthError } from "@azure/msal-browser";

const API_BASE = "http://localhost:8000";


window.onerror = (msg, src, line, col, err) => {
  document.body.innerHTML += `<pre style="color:red;position:fixed;top:0;left:0;z-index:9999;background:#000;padding:10px">${msg}\n${src}:${line}\n${err?.stack}</pre>`;
};

window.onunhandledrejection = (e) => {
  document.body.innerHTML += `<pre style="color:red;position:fixed;top:0;left:0;z-index:9999;background:#000;padding:10px">UNHANDLED: ${e.reason?.message || e.reason}\n${e.reason?.stack}</pre>`;
};


// ── MSAL config ───────────────────────────────────────────────────────────────
const msalConfig = {
  auth: {
    clientId: "48519bd9-8dd2-42e8-bf23-dd1d8c511504",
    authority: "https://login.microsoftonline.com/0e2f1dc9-570d-4339-b890-0266f300e95c",
    // redirectUri: window.location.origin,
    redirectUri: "http://localhost:5173", // For development with Vite's default port
  },
  cache: { cacheLocation: "sessionStorage" },
};

const scopes = ["openid", "profile", "email", "User.Read"];
// const msalInstance = new PublicClientApplication(msalConfig);
// await msalInstance.initialize();
// const msalInstance = new PublicClientApplication(msalConfig);

// // In LoginPage component:
// const handleLogin = async () => {
//   setLoading(true);
//   setError(null);
//   try {
//     await msalInstance.initialize();  // ← move it here
//     const result = await msalInstance.loginPopup({ scopes });
//     onLogin(result);
//   } catch (e) {
//     console.error("MSAL error:", e);  // ← this will now show the real error
//     setError(e.message);  // ← show actual error not generic message
//   } finally {
//     setLoading(false);
//   }
// };
const msalInstance = new PublicClientApplication(msalConfig);

// Initialize ONCE when app loads
let msalReady = false;
const initMsal = async () => {
  if (!msalReady) {
    await msalInstance.initialize();
    await msalInstance.handleRedirectPromise(); // handle the returning code
    msalReady = true;
  }
};

// In handleLogin — don't initialize again:
const handleLogin = async () => {
  setLoading(true);
  setError(null);
  try {
    await initMsal(); // safe — only runs once
    const result = await msalInstance.loginPopup({ scopes });
    onLogin(result);
  } catch (e) {
    setError(`Code: ${e.errorCode} | Message: ${e.message}`);
  } finally {
    setLoading(false);
  }
};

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
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M12 2L9.5 9.5 2 12l7.5 2.5L12 22l2.5-7.5L22 12l-7.5-2.5z"/>
  </svg>
);
const UploadIcon = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
  </svg>
);
const DownloadIcon = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
  </svg>
);
const SignOutIcon = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
    <path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>
  </svg>
);
const Spinner = () => (
  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" style={{animation:"spin 1s linear infinite"}}>
    <path d="M12 2v4M12 18v4M4.93 4.93l2.83 2.83M16.24 16.24l2.83 2.83M2 12h4M18 12h4M4.93 19.07l2.83-2.83M16.24 7.76l2.83-2.83"/>
  </svg>
);

// ── Signature canvas ──────────────────────────────────────────────────────────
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
    ctx.strokeStyle = "#1e293b";
    ctx.lineWidth   = 2;
    ctx.lineCap     = "round";
    ctx.lineJoin    = "round";
  }, []);

  const getPos = (e) => {
    const rect = canvasRef.current.getBoundingClientRect();
    const src  = e.touches ? e.touches[0] : e;
    return { x: src.clientX - rect.left, y: src.clientY - rect.top };
  };

  const start = (e) => {
    e.preventDefault();
    drawing.current = true;
    lastPos.current = getPos(e);
    setHasDrawn(true);
  };

  const move = (e) => {
    e.preventDefault();
    if (!drawing.current) return;
    const canvas = canvasRef.current;
    const ctx    = canvas.getContext("2d");
    const pos    = getPos(e);
    ctx.beginPath();
    ctx.moveTo(lastPos.current.x, lastPos.current.y);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
    lastPos.current = pos;
  };

  const stop = (e) => {
    e.preventDefault();
    drawing.current = false;
  };

  const clear = () => {
    const canvas = canvasRef.current;
    const ctx    = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    setHasDrawn(false);
    onClear();
  };

  const save = () => {
    if (!hasDrawn) return;
    const b64 = canvasRef.current.toDataURL("image/png");
    onSave(b64);
  };

  return (
    <div>
      <div style={{
        border: "1.5px solid #e2e8f0", borderRadius: 10,
        overflow: "hidden", background: "#fff", cursor: "crosshair",
        touchAction: "none",
      }}>
        <canvas
          ref={canvasRef}
          width={460} height={130}
          onMouseDown={start} onMouseMove={move} onMouseUp={stop} onMouseLeave={stop}
          onTouchStart={start} onTouchMove={move} onTouchEnd={stop}
        />
      </div>
      <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
        <button onClick={clear} style={{
          flex: 1, padding: "7px", background: "#f8fafc",
          border: "1px solid #e2e8f0", borderRadius: 8,
          fontSize: 12, color: "#64748b", cursor: "pointer",
        }}>Clear</button>
        <button onClick={save} disabled={!hasDrawn} style={{
          flex: 2, padding: "7px",
          background: hasDrawn ? "#7c3aed" : "#e2e8f0",
          border: "none", borderRadius: 8,
          fontSize: 12, color: hasDrawn ? "#fff" : "#94a3b8",
          cursor: hasDrawn ? "pointer" : "not-allowed", fontWeight: 600,
        }}>Save Signature</button>
      </div>
    </div>
  );
}

// ── Login page ────────────────────────────────────────────────────────────────
function LoginPage({ onLogin }) {
  const [loading, setLoading] = useState(false);
  const [error, setError]     = useState(null);

  // const handleLogin = async () => {
  //   setLoading(true);
  //   setError(null);
  //   try {
  //     const result = await msalInstance.loginPopup({ scopes });
  //     onLogin(result);
  //   } catch (e) {
  //     setError("Login failed. Please try again.");
  //   } finally {
  //     setLoading(false);
  //   }
  // };
const handleLogin = async () => {
  setLoading(true);
  setError(null);
  try {
    await msalInstance.initialize();
    const result = await msalInstance.loginPopup({ scopes });
    onLogin(result);
  } catch (e) {
    console.error("MSAL full error:", e);
    // Show everything possible on screen
    setError(
      `Code: ${e.errorCode || "none"} | 
       Message: ${e.message || "none"} | 
       Name: ${e.name || "none"}`
    );
  } finally {
    setLoading(false);
  }
};
  return (
    <div style={{
      minHeight: "100vh", display: "flex", alignItems: "center",
      justifyContent: "center", background: "#0c0c0f",
    }}>
      <div style={{
        background: "#13131a", border: "1px solid #1e1e2e",
        borderRadius: 20, padding: "48px 40px", textAlign: "center",
        width: 380, animation: "fadeUp 0.5s ease",
      }}>
        <div style={{
          fontFamily: "'Syne', sans-serif", fontSize: 32, fontWeight: 800,
          background: "linear-gradient(135deg, #a78bfa, #60a5fa)",
          WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent",
          marginBottom: 8,
        }}>DocuForge</div>
        <div style={{ fontSize: 13, color: "#475569", marginBottom: 40 }}>
          AI Document Generator
        </div>

        <button onClick={handleLogin} disabled={loading} style={{
          width: "100%", padding: "14px 20px",
          background: "#fff", border: "1px solid #e2e8f0",
          borderRadius: 12, cursor: loading ? "not-allowed" : "pointer",
          display: "flex", alignItems: "center", justifyContent: "center",
          gap: 12, fontSize: 14, fontWeight: 600, color: "#1e293b",
          fontFamily: "'Inter', sans-serif",
          transition: "all 0.2s",
          boxShadow: "0 2px 8px rgba(0,0,0,0.3)",
        }}
          onMouseEnter={e => { if(!loading) e.currentTarget.style.background = "#f8fafc"; }}
          onMouseLeave={e => { e.currentTarget.style.background = "#fff"; }}
        >
          {loading ? <Spinner /> : <MicrosoftIcon />}
          {loading ? "Signing in..." : "Sign in with Microsoft"}
        </button>

        {error && (
          <div style={{
            marginTop: 16, fontSize: 12, color: "#f87171",
            background: "#2a0a0a", padding: "8px 12px",
            borderRadius: 8, border: "1px solid #4a1f1f",
          }}>{error}</div>
        )}

        <div style={{ fontSize: 11, color: "#334155", marginTop: 24 }}>
          Sign in with your Office 365 account
        </div>
      </div>
    </div>
  );
}

// ── Main app ──────────────────────────────────────────────────────────────────
export default function DocuForge() {
  const [account, setAccount]       = useState(null);
  const [idToken, setIdToken]       = useState(null);
  const [mode, setMode]             = useState("topic");
  const [topic, setTopic]           = useState("");
  const [file, setFile]             = useState(null);
  const [approvedBy, setApprovedBy] = useState("");
  const [signatureB64, setSignatureB64] = useState(null);
  const [sigSaved, setSigSaved]     = useState(false);
  const [loading, setLoading]       = useState(false);
  const [result, setResult]         = useState(null);
  const [error, setError]           = useState(null);
  const [dragOver, setDragOver]     = useState(false);

  // Check for existing session on mount
  useEffect(() => {
    const accounts = msalInstance.getAllAccounts();
    if (accounts.length > 0) {
      msalInstance.acquireTokenSilent({ scopes, account: accounts[0] })
        .then(r => { setAccount(accounts[0]); setIdToken(r.idToken); })
        .catch(() => {});
    }
  }, []);

  const handleLogin = (result) => {
    setAccount(result.account);
    setIdToken(result.idToken);
  };

  const handleLogout = () => {
    msalInstance.logoutPopup();
    setAccount(null);
    setIdToken(null);
  };

  const getToken = async () => {
    try {
      const r = await msalInstance.acquireTokenSilent({ scopes, account });
      return r.idToken;
    } catch (e) {
      if (e instanceof InteractionRequiredAuthError) {
        const r = await msalInstance.acquireTokenPopup({ scopes });
        return r.idToken;
      }
      throw e;
    }
  };

  const handleGenerate = async () => {
    setError(null);
    setResult(null);
    setLoading(true);
    try {
      const token = await getToken();

      if (mode === "topic") {
        if (!topic.trim()) { setError("Please enter a topic."); setLoading(false); return; }
        const res = await fetch(`${API_BASE}/generate/topic`, {
          method: "POST",
          headers: { "Content-Type": "application/json", "Authorization": `Bearer ${token}` },
          body: JSON.stringify({ topic, approved_by: approvedBy, signature_b64: signatureB64 }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Generation failed");
        setResult(data);
      } else {
        if (!file) { setError("Please upload a draft file."); setLoading(false); return; }
        const form = new FormData();
        form.append("file", file);
        form.append("approved_by", approvedBy);
        if (signatureB64) form.append("signature_b64", signatureB64);
        const res = await fetch(`${API_BASE}/generate/draft`, {
          method: "POST",
          headers: { "Authorization": `Bearer ${token}` },
          body: form,
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.detail || "Generation failed");
        setResult(data);
      }
    } catch (e) {
      setError(e.message);
    } finally {
      setLoading(false);
    }
  };

  if (!account) return <LoginPage onLogin={handleLogin} />;

  const userName  = account.name || account.username;
  const userEmail = account.username;
  const initials  = userName.split(" ").map(n => n[0]).join("").toUpperCase().slice(0,2);

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Syne:wght@700;800&display=swap');
        *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
        body { background: #0c0c0f; color: #e2e8f0; font-family: 'Inter', sans-serif; min-height: 100vh; }
        @keyframes spin { to { transform: rotate(360deg); } }
        @keyframes fadeUp { from { opacity:0; transform:translateY(16px); } to { opacity:1; transform:translateY(0); } }
        ::-webkit-scrollbar { width: 4px; }
        ::-webkit-scrollbar-thumb { background: #2d2d3d; border-radius: 4px; }
        button:focus, input:focus, textarea:focus { outline: none; }
      `}</style>

      {/* Nav */}
      <nav style={{
        padding: "14px 32px", borderBottom: "1px solid #1e1e2e",
        display: "flex", alignItems: "center", justifyContent: "space-between",
        background: "#0c0c0f", position: "sticky", top: 0, zIndex: 10,
      }}>
        <div style={{
          fontFamily: "'Syne', sans-serif", fontSize: 20, fontWeight: 800,
          background: "linear-gradient(135deg, #a78bfa, #60a5fa)",
          WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent",
        }}>DocuForge</div>

        {/* User badge */}
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{
            width: 34, height: 34, borderRadius: "50%",
            background: "linear-gradient(135deg, #7c3aed, #4f46e5)",
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: 13, fontWeight: 700, color: "#fff",
          }}>{initials}</div>
          <div>
            <div style={{ fontSize: 13, fontWeight: 500, color: "#e2e8f0" }}>{userName}</div>
            <div style={{ fontSize: 11, color: "#475569" }}>{userEmail}</div>
          </div>
          <button onClick={handleLogout} style={{
            display: "flex", alignItems: "center", gap: 6,
            background: "transparent", border: "1px solid #1e1e2e",
            borderRadius: 8, padding: "6px 12px",
            color: "#64748b", fontSize: 12, cursor: "pointer",
            transition: "all 0.2s", marginLeft: 8,
          }}
            onMouseEnter={e => e.currentTarget.style.borderColor = "#f87171"}
            onMouseLeave={e => e.currentTarget.style.borderColor = "#1e1e2e"}
          >
            <SignOutIcon /> Sign out
          </button>
        </div>
      </nav>

      {/* Main */}
      <div style={{ maxWidth: 680, margin: "0 auto", padding: "40px 20px 60px" }}>

        {/* Hero */}
        <div style={{ textAlign: "center", marginBottom: 36, animation: "fadeUp 0.5s ease" }}>
          <h1 style={{
            fontFamily: "'Syne', sans-serif",
            fontSize: "clamp(24px,4vw,38px)", fontWeight: 800,
            lineHeight: 1.15, marginBottom: 10,
            background: "linear-gradient(135deg, #e2e8f0 30%, #94a3b8)",
            WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent",
          }}>Generate professional reports<br/>in seconds</h1>
          <p style={{ fontSize: 14, color: "#64748b" }}>
            Signed in as <strong style={{color:"#a78bfa"}}>{userName}</strong> — your name will auto-fill the document
          </p>
        </div>

        {/* Card */}
        <div style={{
          background: "#13131a", border: "1px solid #1e1e2e",
          borderRadius: 20, overflow: "hidden",
          animation: "fadeUp 0.6s ease",
        }}>
          {/* Mode tabs */}
          <div style={{ display: "flex", borderBottom: "1px solid #1e1e2e" }}>
            {[
              { key: "topic", label: "From Topic", icon: <SparkIcon /> },
              { key: "draft", label: "From Draft", icon: <UploadIcon /> },
            ].map(tab => (
              <button key={tab.key} onClick={() => { setMode(tab.key); setResult(null); setError(null); }} style={{
                flex: 1, padding: "15px 20px",
                display: "flex", alignItems: "center", justifyContent: "center", gap: 8,
                background: mode === tab.key ? "#1e1e2e" : "transparent",
                border: "none",
                borderBottom: mode === tab.key ? "2px solid #a78bfa" : "2px solid transparent",
                color: mode === tab.key ? "#e2e8f0" : "#64748b",
                fontSize: 13, fontWeight: 500, cursor: "pointer",
                transition: "all 0.2s", fontFamily: "'Inter', sans-serif",
              }}>{tab.icon} {tab.label}</button>
            ))}
          </div>

          <div style={{ padding: 28 }}>

            {/* Topic input */}
            {mode === "topic" && (
              <div style={{ marginBottom: 20 }}>
                <label style={{ fontSize: 12, color: "#94a3b8", display: "block", marginBottom: 8 }}>
                  Report topic or title
                </label>
                <textarea value={topic} onChange={e => setTopic(e.target.value)}
                  placeholder="e.g. Q1 2025 IT Infrastructure Performance Review..."
                  rows={4} style={{
                    width: "100%", padding: "12px 14px",
                    background: "#0c0c0f", border: "1px solid #1e1e2e",
                    borderRadius: 10, color: "#e2e8f0",
                    fontSize: 13, lineHeight: 1.6,
                    fontFamily: "'Inter', sans-serif", resize: "vertical",
                  }}
                  onFocus={e => e.target.style.borderColor = "#a78bfa"}
                  onBlur={e => e.target.style.borderColor = "#1e1e2e"}
                />
              </div>
            )}

            {/* Draft upload */}
            {mode === "draft" && (
              <div style={{ marginBottom: 20 }}>
                <label style={{ fontSize: 12, color: "#94a3b8", display: "block", marginBottom: 8 }}>
                  Upload draft document
                </label>
                <div
                  onClick={() => document.getElementById("file-inp").click()}
                  onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                  onDragLeave={() => setDragOver(false)}
                  onDrop={e => { e.preventDefault(); setDragOver(false); setFile(e.dataTransfer.files[0]); }}
                  style={{
                    border: `2px dashed ${dragOver ? "#a78bfa" : file ? "#60a5fa" : "#1e1e2e"}`,
                    borderRadius: 10, padding: "28px 20px", textAlign: "center",
                    cursor: "pointer", transition: "all 0.2s",
                  }}
                >
                  {file ? (
                    <div style={{ fontSize: 13, color: "#60a5fa", fontWeight: 500 }}>
                      {file.name} · {(file.size/1024).toFixed(1)} KB
                      <div style={{ fontSize: 11, color: "#475569", marginTop: 4 }}>Click to change</div>
                    </div>
                  ) : (
                    <div style={{ fontSize: 13, color: "#64748b" }}>
                      Drop .docx / .txt / .md here or click
                    </div>
                  )}
                </div>
                <input id="file-inp" type="file" accept=".docx,.txt,.md"
                  onChange={e => setFile(e.target.files[0])} style={{ display: "none" }}/>
              </div>
            )}

            {/* Prepared By (read-only, from MS account) */}
            <div style={{ marginBottom: 16 }}>
              <label style={{ fontSize: 12, color: "#94a3b8", display: "block", marginBottom: 8 }}>
                Prepared By <span style={{color:"#4ade80", fontSize:11}}>(auto-filled from your account)</span>
              </label>
              <input value={userName} readOnly style={{
                width: "100%", padding: "10px 14px",
                background: "#0a0a0f", border: "1px solid #1e1e2e",
                borderRadius: 10, color: "#64748b",
                fontSize: 13, fontFamily: "'Inter', sans-serif",
              }}/>
            </div>

            {/* Approved By */}
            <div style={{ marginBottom: 20 }}>
              <label style={{ fontSize: 12, color: "#94a3b8", display: "block", marginBottom: 8 }}>
                Approved By <span style={{color:"#475569", fontSize:11}}>(optional)</span>
              </label>
              <input
                value={approvedBy}
                onChange={e => setApprovedBy(e.target.value)}
                placeholder="Enter approver's full name..."
                style={{
                  width: "100%", padding: "10px 14px",
                  background: "#0c0c0f", border: "1px solid #1e1e2e",
                  borderRadius: 10, color: "#e2e8f0",
                  fontSize: 13, fontFamily: "'Inter', sans-serif",
                  transition: "border-color 0.2s",
                }}
                onFocus={e => e.target.style.borderColor = "#a78bfa"}
                onBlur={e => e.target.style.borderColor = "#1e1e2e"}
              />
            </div>

            {/* Signature */}
            <div style={{ marginBottom: 24 }}>
              <label style={{ fontSize: 12, color: "#94a3b8", display: "block", marginBottom: 8 }}>
                Your Signature {sigSaved && <span style={{color:"#4ade80", fontSize:11}}>✓ saved</span>}
              </label>
              <SignatureCanvas
                onSave={(b64) => { setSignatureB64(b64); setSigSaved(true); }}
                onClear={() => { setSignatureB64(null); setSigSaved(false); }}
              />
            </div>

            {/* Error */}
            {error && (
              <div style={{
                marginBottom: 16, padding: "10px 14px",
                background: "#1a0a0a", border: "1px solid #4a1f1f",
                borderRadius: 10, fontSize: 13, color: "#f87171",
              }}>⚠ {error}</div>
            )}

            {/* Result */}
            {result && (
              <div style={{
                marginBottom: 16, padding: "18px",
                background: "#0a1a0a", border: "1px solid #1f3a1f",
                borderRadius: 12, animation: "fadeUp 0.3s ease",
              }}>
                <div style={{ fontSize: 13, color: "#4ade80", fontWeight: 600, marginBottom: 10 }}>
                  ✓ Document generated successfully
                </div>
                <a href={`${API_BASE}${result.download_url}`} download={result.filename} style={{
                  display: "inline-flex", alignItems: "center", gap: 8,
                  padding: "9px 18px", borderRadius: 10,
                  background: "linear-gradient(135deg, #166534, #15803d)",
                  color: "#f0fdf4", fontSize: 13, fontWeight: 500,
                  textDecoration: "none",
                }}>
                  <DownloadIcon /> Download .docx
                </a>
              </div>
            )}

            {/* Generate button */}
            <button onClick={handleGenerate} disabled={loading} style={{
              width: "100%", padding: "13px 24px",
              background: loading ? "#1e1e2e" : "linear-gradient(135deg, #7c3aed, #6d28d9)",
              border: "none", borderRadius: 12,
              color: loading ? "#475569" : "#fff",
              fontSize: 14, fontWeight: 600,
              cursor: loading ? "not-allowed" : "pointer",
              display: "flex", alignItems: "center", justifyContent: "center", gap: 10,
              transition: "all 0.2s", fontFamily: "'Inter', sans-serif",
              boxShadow: loading ? "none" : "0 4px 20px #7c3aed40",
            }}>
              {loading ? <><Spinner /> Generating…</> : <><SparkIcon /> Generate Document</>}
            </button>
          </div>
        </div>
      </div>
    </>
  );
}