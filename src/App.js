import { useState, useEffect, useCallback } from "react";
import "./App.css";

const API_BASE_URL   = process.env.REACT_APP_API_URL       || "https://grad-reservation-backend.vercel.app";
const ADMIN_PASSWORD = process.env.REACT_APP_ADMIN_PASSWORD || "admin123";
// YYYY-MM-DD format e.g. "2025-06-15" — set via REACT_APP_EVENT_DATE env var
const EVENT_DATE     = process.env.REACT_APP_EVENT_DATE || null;

function isBeforeEventDate() {
  if (!EVENT_DATE) return true;
  const now   = new Date();
  const event = new Date(EVENT_DATE + "T00:00:00+08:00");
  return now < event;
}

const fmt = (iso) => {
  if (!iso) return "—";
  try { return new Date(iso).toLocaleString("en-PH", { timeZone: "Asia/Manila" }); }
  catch { return String(iso); }
};

// ─────────────────────────────────────────────────────────────────────────────
// AdminLoginPage — password entry for the admin portal
// ─────────────────────────────────────────────────────────────────────────────
function AdminLoginPage({ onLogin }) {
  const [input,   setInput]   = useState("");
  const [show,    setShow]    = useState(false);
  const [error,   setError]   = useState("");
  const [shaking, setShaking] = useState(false);

  const shake = (msg) => {
    setError(msg); setShaking(true); setInput("");
    setTimeout(() => setShaking(false), 600);
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    if (!input.trim()) return;
    if (input === ADMIN_PASSWORD) onLogin();
    else shake("Incorrect password. Please try again.");
  };

  return (
    <div style={{ minHeight: "100dvh", display: "flex", alignItems: "center", justifyContent: "center", background: "#0f0f13", padding: 24, fontFamily: "Arial, sans-serif" }}>
      <div className={shaking ? "login-shake" : ""} style={{ background: "#1a1a22", border: "1px solid #2a2a35", borderRadius: 20, padding: "48px 36px", maxWidth: 420, width: "100%" }}>
        <div style={{ textAlign: "center", marginBottom: 32 }}>
          <div style={{ fontSize: 40, marginBottom: 12 }}>🔒</div>
          <p style={{ fontSize: 11, fontWeight: 600, letterSpacing: "0.15em", textTransform: "uppercase", color: "#555566", marginBottom: 8 }}>79th Commencement Exercises 2026</p>
          <h1 style={{ fontSize: 26, color: "#f0f0f8", margin: 0, fontWeight: 700 }}>Admin Portal</h1>
          <p style={{ fontSize: 14, color: "#666677", marginTop: 8 }}>Enter your admin password to continue.</p>
        </div>

        <form onSubmit={handleSubmit}>
          <label style={{ display: "block", fontSize: 13, fontWeight: 600, color: "#888899", marginBottom: 8, textAlign: "left" }}>
            Admin Password
          </label>
          <div style={{ position: "relative", marginBottom: 12 }}>
            <input
              className="auth-input"
              type={show ? "text" : "password"}
              placeholder="Enter admin password"
              value={input}
              onChange={(e) => { setInput(e.target.value); setError(""); }}
              autoFocus
              style={{ width: "100%", boxSizing: "border-box", background: "#12121a", border: "1px solid #2a2a35", borderRadius: 10, padding: "12px 44px 12px 14px", color: "#e0e0f0", fontSize: 15 }}
            />
            <button type="button" onClick={() => setShow(s => !s)} tabIndex={-1}
              style={{ position: "absolute", right: 12, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", color: "#555566", fontSize: 16, padding: 0 }}>
              {show ? "🙈" : "👁"}
            </button>
          </div>

          {error && <p style={{ fontSize: 13, color: "#ef4444", marginBottom: 12, textAlign: "left" }}>{error}</p>}

          <button className="submit-login" type="submit" disabled={!input.trim()}
            style={{ width: "100%", background: "#6366f1", color: "#fff", border: "none", borderRadius: 10, padding: "12px 0", fontSize: 15, fontWeight: 600, cursor: !input.trim() ? "not-allowed" : "pointer", opacity: !input.trim() ? 0.5 : 1, transition: "background 0.15s" }}>
            Unlock
          </button>
        </form>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// AdminPage — registrations table + Excel import
// ─────────────────────────────────────────────────────────────────────────────
function AdminPage({ onLogout }) {
  const [tab, setTab]                 = useState("registrations"); // "registrations" | "import"
  const [eventDate, setEventDate]     = useState(EVENT_DATE || null);
  const [filter, setFilter]           = useState("all");
  const [rows, setRows]               = useState([]);
  const [counts, setCounts]           = useState({ all: 0, scanned: 0, unscanned: 0 });
  const [loading, setLoading]         = useState(true);
  const [error, setError]             = useState(null);
  const [search, setSearch]           = useState("");
  const [lastRefresh, setLastRefresh] = useState(null);

  // Import state
  const [importFile, setImportFile]       = useState(null);
  const [importPreview, setImportPreview] = useState([]);
  const [importError, setImportError]     = useState("");
  const [importing, setImporting]         = useState(false);
  const [importResult, setImportResult]   = useState(null);
  const [markingId, setMarkingId]         = useState(null); // "studentNumber-parentSlot" being marked

  // Load SheetJS
  useEffect(() => {
    if (window.XLSX) return;
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.async = true;
    document.head.appendChild(s);
  }, []);

  // Fetch event date from backend (backend env var takes precedence over frontend)
  useEffect(() => {
    fetch(`${API_BASE_URL}/api/event-date`)
      .then(r => r.json())
      .then(d => { if (d.eventDate) setEventDate(d.eventDate); })
      .catch(() => {});
  }, []);

  const fetchData = useCallback(async () => {
    setLoading(true); setError(null);
    try {
      const [r1, r2, r3] = await Promise.all([
        fetch(`${API_BASE_URL}/api/registrations?filter=all`),
        fetch(`${API_BASE_URL}/api/registrations?filter=scanned`),
        fetch(`${API_BASE_URL}/api/registrations?filter=unscanned`),
      ]);
      if (!r1.ok) throw new Error("Failed to fetch registrations.");
      const [d1, d2, d3] = await Promise.all([r1.json(), r2.json(), r3.json()]);
      setRows(d1.data || []);
      setCounts({ all: d1.total || 0, scanned: d2.total || 0, unscanned: d3.total || 0 });
      setLastRefresh(new Date());
    } catch (err) { setError(err.message); }
    finally { setLoading(false); }
  }, []);

  useEffect(() => { fetchData(); }, [fetchData]);

  const handleMarkScanned = async (row) => {
    const id = `${row.student_number}-${row.parent_slot}`;
    if (!window.confirm(`Mark "${row.parent_name}" as scanned?\n\nStudent: ${row.student_name} (${row.student_number})\n\nThis action cannot be undone.`)) return;

    setMarkingId(id);
    try {
      const res = await fetch(`${API_BASE_URL}/api/mark-scanned`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ parentName: row.parent_name, studentNumber: row.student_number }),
      });
      const data = await res.json();
      if (!res.ok) { alert(data.error || 'Failed to mark as scanned.'); return; }

      // Optimistic update — reflect change immediately without full re-fetch
      setRows(prev => prev.map(r => {
        if (r.student_number === row.student_number && r.parent_slot === row.parent_slot) {
          return { ...r, scanned: true, scanned_at: data.scanned_at };
        }
        return r;
      }));
      setCounts(prev => ({ ...prev, scanned: prev.scanned + 1, unscanned: prev.unscanned - 1 }));
    } catch (err) {
      alert('Error: ' + err.message);
    } finally {
      setMarkingId(null);
    }
  };

  const visible = rows
    .filter(r => filter === "scanned" ? r.scanned : filter === "unscanned" ? !r.scanned : true)
    .filter(r => {
      const q = search.toLowerCase().trim();
      if (!q) return true;
      return ["student_name","student_number","parent_name","course"].some(k => (r[k]||"").toLowerCase().includes(q));
    });

  const exportToExcel = () => {
    const XLSX = window.XLSX;
    if (!XLSX) { alert("Excel export is still loading, please try again."); return; }
    const ws = XLSX.utils.json_to_sheet(visible.map(r => ({
      "Student Name": r.student_name || "", "Student Number": r.student_number || "",
      "Department": r.course || "", "Email": r.email || "", "Contact Number": r.contact_number || "",
      "Parent Name": r.parent_name || "", "Slot": r.parent_slot || "",
      "Status": r.scanned ? "Scanned" : "Not Yet Scanned",
      "Scanned At": r.scanned ? fmt(r.scanned_at) : "", "Registered At": fmt(r.registered_at),
    })));
    ws["!cols"] = [24,16,10,28,16,24,10,20,22,22].map(wch => ({ wch }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, filter === "scanned" ? "Scanned" : filter === "unscanned" ? "Not Yet Scanned" : "All Registrations");
    XLSX.writeFile(wb, `lcc-graduation-${filter}-${new Date().toISOString().slice(0,10)}.xlsx`);
  };

  // ── Excel import ───────────────────────────────────────────────────────────
  const handleFileChange = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setImportFile(file); setImportError(""); setImportResult(null); setImportPreview([]);

    const XLSX = window.XLSX;
    if (!XLSX) { setImportError("SheetJS is still loading. Please try again in a moment."); return; }

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { defval: "" });

        if (raw.length === 0) { setImportError("The file appears to be empty."); return; }

        // Flexible column mapping — accept common variations
        const normalize = (row) => {
          const keys = Object.keys(row);
          const find = (...candidates) => {
            for (const c of candidates) {
              const k = keys.find(k => k.toLowerCase().replace(/[\s_]/g,"").includes(c));
              if (k) return String(row[k]).trim();
            }
            return "";
          };
          return {
            student_name:   find("studentname","name","student"),
            student_number: find("studentnumber","studentno","number","no","id"),
            course:         find("course","program","dept"),
          };
        };

        const preview = raw.slice(0, 200).map(normalize).filter(r => r.student_name || r.student_number);
        if (preview.length === 0) {
          setImportError("Could not find student data. Make sure columns are named: Student Name, Student Number, Course.");
          return;
        }
        setImportPreview(preview);
      } catch (err) {
        setImportError("Failed to read file: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleImport = async () => {
    if (importPreview.length === 0) return;
    setImporting(true); setImportError(""); setImportResult(null);
    try {
      const res = await fetch(`${API_BASE_URL}/api/import-students`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ students: importPreview }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Import failed.");
      setImportResult(data);
      setImportFile(null); setImportPreview([]);
      fetchData(); // refresh registrations table
    } catch (err) { setImportError(err.message); }
    finally { setImporting(false); }
  };

  const TABS_FILTER = [
    { key: "all",       label: "All",             count: counts.all       },
    { key: "unscanned", label: "Not Yet Scanned",  count: counts.unscanned },
    { key: "scanned",   label: "Already Scanned",  count: counts.scanned   },
  ];
  const COLS = ["Student Name","Student No.","Department","Parent Name","Slot","Status","Scanned At","Registered At","Action"];

  return (
    <div className="reg-page">
      <div className="reg-inner">

        {/* Header */}
        <div className="reg-header">
          <div>
            <h1 className="reg-title" style={{ marginBottom: 4 }}>🎓 Admin — LCC Graduation</h1>
            {eventDate && (
              <p style={{ margin: 0, fontSize: 13, color: isBeforeEventDate() ? "#22c55e" : "#f59e0b" }}>
                {isBeforeEventDate()
                  ? `📅 Event on ${new Date(eventDate + "T00:00:00+08:00").toLocaleDateString("en-PH", { month: "long", day: "numeric", year: "numeric" })} — unlimited scanning active`
                  : `📅 Event on ${new Date(eventDate + "T00:00:00+08:00").toLocaleDateString("en-PH", { month: "long", day: "numeric", year: "numeric" })} — one-time use enforced`}
              </p>
            )}
            {!eventDate && (
              <p style={{ margin: 0, fontSize: 13, color: "#555566" }}>No event date set — unlimited scanning always active</p>
            )}
          </div>
          <button className="reg-back-btn" onClick={onLogout}>Logout</button>
        </div>

        {/* Tab switcher */}
        <div style={{ display: "flex", gap: 10, marginBottom: 24 }}>
          {[["registrations","📋 Registrations"],["import","📥 Import Students"]].map(([key, label]) => (
            <button key={key} onClick={() => setTab(key)}
              style={{ padding: "9px 20px", borderRadius: 999, border: `1px solid ${tab === key ? "#6366f1" : "#2a2a35"}`, background: tab === key ? "rgba(99,102,241,0.12)" : "transparent", color: tab === key ? "#6366f1" : "#888899", cursor: "pointer", fontWeight: tab === key ? 600 : 400, fontSize: 14 }}>
              {label}
            </button>
          ))}
        </div>

        {/* ── Registrations tab ── */}
        {tab === "registrations" && (
          <>
            <div className="reg-tabs">
              {TABS_FILTER.map(({ key, label, count }) => (
                <button key={key} className={`reg-tab${filter === key ? " active-" + key : ""}`} onClick={() => setFilter(key)}>
                  {label} ({count})
                </button>
              ))}
            </div>
            <div className="reg-toolbar">
              <input className="reg-search" placeholder="Search by student, parent, department…" value={search} onChange={e => setSearch(e.target.value)} />
              <button className="reg-refresh-btn" onClick={fetchData} disabled={loading}>{loading ? "…" : "↻ Refresh"}</button>
              <button className="reg-export-btn" onClick={exportToExcel} disabled={visible.length === 0}>↓ Export to Excel ({visible.length})</button>
            </div>
            {error   ? <p className="reg-error">Error: {error}</p>
            : loading ? <p className="reg-state">Loading…</p>
            : visible.length === 0 ? <p className="reg-state">No records found.</p>
            : (
              <div className="reg-table-wrap">
                <table className="reg-table">
                  <thead><tr>{COLS.map(c => <th key={c}>{c}</th>)}</tr></thead>
                  <tbody>
                    {visible.map(r => (
                      <tr key={`${r.student_number}-${r.parent_slot}`}>
                        <td>{r.student_name}</td><td>{r.student_number}</td><td>{r.course}</td>
                        <td>{r.parent_name}</td>
                        <td><span className="slot-label">{r.parent_slot}</span></td>
                        <td><span className={r.scanned ? "badge-scanned" : "badge-pending"}>{r.scanned ? "✓ Scanned" : "Pending"}</span></td>
                        <td>{r.scanned ? fmt(r.scanned_at) : "—"}</td>
                        <td>{fmt(r.registered_at)}</td>
                        <td>
                          {!r.scanned && (
                            <button
                              onClick={() => handleMarkScanned(r)}
                              disabled={markingId === `${r.student_number}-${r.parent_slot}`}
                              style={{
                                background: "rgba(34,197,94,0.12)",
                                border: "1px solid rgba(34,197,94,0.3)",
                                color: "#22c55e",
                                borderRadius: 6,
                                padding: "4px 12px",
                                fontSize: 12,
                                fontWeight: 600,
                                cursor: markingId === `${r.student_number}-${r.parent_slot}` ? "not-allowed" : "pointer",
                                opacity: markingId === `${r.student_number}-${r.parent_slot}` ? 0.5 : 1,
                                whiteSpace: "nowrap",
                              }}
                            >
                              {markingId === `${r.student_number}-${r.parent_slot}` ? "…" : "✓ Mark Scanned"}
                            </button>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            <div className="reg-footer">
              <span>Showing {visible.length} of {counts.all} total entries</span>
              {lastRefresh && <span>Last updated: {fmt(lastRefresh.toISOString())}</span>}
            </div>
          </>
        )}

        {/* ── Import tab ── */}
        {tab === "import" && (
          <div style={{ maxWidth: 640 }}>
            <div style={{ background: "#1a1a22", border: "1px solid #2a2a35", borderRadius: 14, padding: 28, marginBottom: 20 }}>
              <h2 style={{ color: "#f0f0f8", fontSize: 17, fontWeight: 700, marginBottom: 8 }}>Import Students from Excel</h2>
              <p style={{ color: "#666677", fontSize: 14, marginBottom: 20, lineHeight: 1.6 }}>
                Upload an <strong style={{ color: "#c8c8de" }}>.xlsx</strong> or <strong style={{ color: "#c8c8de" }}>.csv</strong> file with columns:<br />
                <code style={{ background: "#12121a", padding: "2px 8px", borderRadius: 4, fontSize: 13, color: "#6366f1" }}>Student Name</code>{" "}
                <code style={{ background: "#12121a", padding: "2px 8px", borderRadius: 4, fontSize: 13, color: "#6366f1" }}>Student Number</code>{" "}
                <code style={{ background: "#12121a", padding: "2px 8px", borderRadius: 4, fontSize: 13, color: "#6366f1" }}>Course</code>
                <br /><span style={{ fontSize: 13, color: "#555566", marginTop: 4, display: "inline-block" }}>Duplicate student numbers are automatically skipped.</span>
              </p>

              {/* File input */}
              <label style={{ display: "flex", alignItems: "center", gap: 12, cursor: "pointer" }}>
                <div style={{ background: "#6366f1", color: "#fff", border: "none", borderRadius: 8, padding: "9px 18px", fontSize: 14, fontWeight: 600, whiteSpace: "nowrap" }}>
                  📂 Choose File
                </div>
                <span style={{ color: "#666677", fontSize: 14 }}>{importFile ? importFile.name : "No file chosen"}</span>
                <input type="file" accept=".xlsx,.xls,.csv" onChange={handleFileChange} style={{ display: "none" }} />
              </label>

              {importError && <p style={{ color: "#ef4444", fontSize: 13, marginTop: 12 }}>{importError}</p>}
            </div>

            {/* Preview table */}
            {importPreview.length > 0 && (
              <div style={{ background: "#1a1a22", border: "1px solid #2a2a35", borderRadius: 14, padding: 24, marginBottom: 20 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
                  <h3 style={{ color: "#f0f0f8", fontSize: 15, fontWeight: 700, margin: 0 }}>
                    Preview — {importPreview.length} student{importPreview.length !== 1 ? "s" : ""} found
                  </h3>
                  <button onClick={handleImport} disabled={importing}
                    style={{ background: "#22c55e", color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontSize: 14, fontWeight: 600, cursor: importing ? "not-allowed" : "pointer", opacity: importing ? 0.6 : 1 }}>
                    {importing ? "Importing…" : `Import ${importPreview.length} Students`}
                  </button>
                </div>
                <div style={{ overflowX: "auto", borderRadius: 8, border: "1px solid #2a2a35" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                    <thead>
                      <tr>
                        {["#","Student Name","Student Number","Course"].map(h => (
                          <th key={h} style={{ background: "#12121a", color: "#555566", padding: "10px 14px", textAlign: "left", fontWeight: 600, fontSize: 11, letterSpacing: "0.08em", textTransform: "uppercase", borderBottom: "1px solid #1e1e28", whiteSpace: "nowrap" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {importPreview.slice(0, 10).map((r, i) => (
                        <tr key={i}>
                          <td style={{ padding: "10px 14px", borderBottom: "1px solid #1a1a22", color: "#555566", background: i % 2 === 0 ? "#1a1a22" : "#16161e" }}>{i + 1}</td>
                          <td style={{ padding: "10px 14px", borderBottom: "1px solid #1a1a22", color: "#e0e0f0", background: i % 2 === 0 ? "#1a1a22" : "#16161e" }}>{r.student_name || <span style={{ color: "#ef4444" }}>Missing</span>}</td>
                          <td style={{ padding: "10px 14px", borderBottom: "1px solid #1a1a22", color: "#e0e0f0", background: i % 2 === 0 ? "#1a1a22" : "#16161e" }}>{r.student_number || <span style={{ color: "#ef4444" }}>Missing</span>}</td>
                          <td style={{ padding: "10px 14px", borderBottom: "1px solid #1a1a22", color: "#e0e0f0", background: i % 2 === 0 ? "#1a1a22" : "#16161e" }}>{r.course || <span style={{ color: "#f59e0b" }}>—</span>}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {importPreview.length > 10 && (
                  <p style={{ color: "#555566", fontSize: 12, marginTop: 10 }}>Showing 10 of {importPreview.length} rows. All rows will be imported.</p>
                )}
              </div>
            )}

            {/* Import result */}
            {importResult && (
              <div style={{ background: "rgba(34,197,94,0.08)", border: "1px solid rgba(34,197,94,0.25)", borderRadius: 14, padding: 24 }}>
                <p style={{ color: "#22c55e", fontWeight: 700, fontSize: 16, marginBottom: 8 }}>✓ Import Complete</p>
                <p style={{ color: "#c8c8de", fontSize: 14 }}>
                  <strong>{importResult.imported}</strong> student{importResult.imported !== 1 ? "s" : ""} imported successfully.
                  {importResult.skipped > 0 && <span style={{ color: "#f59e0b" }}> {importResult.skipped} skipped (duplicate student numbers).</span>}
                </p>
              </div>
            )}

            {/* Template download */}
            <div style={{ marginTop: 20, padding: 16, background: "#12121a", borderRadius: 10, border: "1px solid #1e1e28" }}>
              <p style={{ color: "#555566", fontSize: 13, marginBottom: 10 }}>Need a template? Download a sample Excel file:</p>
              <button onClick={() => {
                const XLSX = window.XLSX;
                if (!XLSX) { alert("Still loading, try again."); return; }
                const ws = XLSX.utils.json_to_sheet([
                  { "Student Name": "Juan dela Cruz", "Student Number": "2021-00001", "Course": "CBA" },
                  { "Student Name": "Maria Santos",   "Student Number": "2021-00002", "Course": "CELA" },
                ]);
                ws["!cols"] = [{ wch: 24 }, { wch: 16 }, { wch: 12 }];
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Students");
                XLSX.writeFile(wb, "lcc-students-template.xlsx");
              }} style={{ background: "transparent", border: "1px solid #2a2a35", color: "#888899", borderRadius: 8, padding: "7px 16px", fontSize: 13, cursor: "pointer" }}>
                ↓ Download Template
              </button>
            </div>
          </div>
        )}

      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// App — root (login → admin only)
// ─────────────────────────────────────────────────────────────────────────────
export default function App() {
  const [authed, setAuthed] = useState(false);

  if (!authed) return <AdminLoginPage onLogin={() => setAuthed(true)} />;
  return <AdminPage onLogout={() => setAuthed(false)} />;
}