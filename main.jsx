import { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";
import { supabase } from "./supabase";

const ACCENT = "#2563EB";
const SOFT_BG = "#F0F4FF";

function formatDate(d) {
  return new Date(d + "T00:00:00").toLocaleDateString("en-US", {
    month: "short", day: "numeric", year: "numeric",
  });
}

function getTotalHours(entries) {
  return entries.reduce((sum, e) => sum + Number(e.hours), 0);
}

export default function HourLogger() {
  const [entries, setEntries] = useState([]);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState(null);
  const [view, setView] = useState("log");

  // Log form
  const [logName, setLogName] = useState("");
  const [logHours, setLogHours] = useState("");
  const [logDate, setLogDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [logNote, setLogNote] = useState("");
  const [logSuccess, setLogSuccess] = useState(false);
  const [nameDropdown, setNameDropdown] = useState(false);

  // Lookup
  const [lookupQuery, setLookupQuery] = useState("");
  const [selectedUser, setSelectedUser] = useState(null);

  // Edit
  const [editId, setEditId] = useState(null);
  const [editHours, setEditHours] = useState("");
  const [editDate, setEditDate] = useState("");
  const [editNote, setEditNote] = useState("");

  // ── Load all entries on mount ──
  useEffect(() => {
    loadEntries();
  }, []);

  async function loadEntries() {
    setLoading(true);
    setError(null);
    const { data, error } = await supabase
      .from("hour_entries")
      .select("*")
      .order("date", { ascending: false });
    if (error) {
      setError("Failed to load entries: " + error.message);
    } else {
      setEntries(data || []);
    }
    setLoading(false);
  }

  // Unique sorted user names derived from entries
  const users = useMemo(() => {
    const names = [...new Set(entries.map(e => e.name))].sort();
    return names;
  }, [entries]);

  const nameSuggestions = useMemo(() => {
    if (!logName.trim()) return users;
    return users.filter(u => u.toLowerCase().includes(logName.toLowerCase()));
  }, [logName, users]);

  // ── Add entry ──
  async function handleLog() {
    const name = logName.trim();
    if (!name || !logHours || !logDate) return;
    const hours = parseFloat(logHours);
    if (isNaN(hours) || hours <= 0) return;

    setSaving(true);
    const { data, error } = await supabase
      .from("hour_entries")
      .insert([{ name, hours, date: logDate, note: logNote.trim() }])
      .select()
      .single();

    if (error) {
      setError("Failed to save: " + error.message);
    } else {
      setEntries(prev => [data, ...prev]);
      setLogHours("");
      setLogNote("");
      setNameDropdown(false);
      setLogSuccess(true);
      setTimeout(() => setLogSuccess(false), 2200);
    }
    setSaving(false);
  }

  // ── Delete entry ──
  async function handleDelete(id) {
    const { error } = await supabase.from("hour_entries").delete().eq("id", id);
    if (error) {
      setError("Failed to delete: " + error.message);
    } else {
      setEntries(prev => prev.filter(e => e.id !== id));
      if (editId === id) setEditId(null);
    }
  }

  function startEdit(e) {
    setEditId(e.id);
    setEditHours(String(e.hours));
    setEditDate(e.date);
    setEditNote(e.note || "");
  }

  // ── Update entry ──
  async function saveEdit(id) {
    const hours = parseFloat(editHours);
    if (isNaN(hours) || hours <= 0) return;

    const { data, error } = await supabase
      .from("hour_entries")
      .update({ hours, date: editDate, note: editNote })
      .eq("id", id)
      .select()
      .single();

    if (error) {
      setError("Failed to update: " + error.message);
    } else {
      setEntries(prev => prev.map(e => e.id === id ? data : e));
      setEditId(null);
    }
  }

  // ── Export Excel ──
  function exportExcel(filterUser = null) {
    const data = (filterUser
      ? entries.filter(e => e.name === filterUser)
      : entries
    ).slice().sort((a, b) => a.name.localeCompare(b.name) || a.date.localeCompare(b.date));

    if (!data.length) return;

    const wb = XLSX.utils.book_new();

    const detail = [
      ["Name", "Date", "Hours", "Note"],
      ...data.map(e => [e.name, e.date, e.hours, e.note || ""]),
    ];
    const ws1 = XLSX.utils.aoa_to_sheet(detail);
    ws1["!cols"] = [{ wch: 22 }, { wch: 14 }, { wch: 10 }, { wch: 40 }];
    XLSX.utils.book_append_sheet(wb, ws1, "Hour Log");

    const userTotals = {};
    data.forEach(e => { userTotals[e.name] = (userTotals[e.name] || 0) + e.hours; });
    const summary = [
      ["Name", "Total Hours"],
      ...Object.entries(userTotals).sort((a, b) => a[0].localeCompare(b[0])).map(([n, h]) => [n, h]),
      ["", ""],
      ["GRAND TOTAL", Object.values(userTotals).reduce((a, b) => a + b, 0)],
    ];
    const ws2 = XLSX.utils.aoa_to_sheet(summary);
    ws2["!cols"] = [{ wch: 22 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, ws2, "Summary");

    XLSX.writeFile(wb, filterUser ? `hours_${filterUser.replace(/\s+/g, "_")}.xlsx` : "hour_log_all.xlsx");
  }

  const lookupResults = useMemo(() => {
    if (!lookupQuery.trim()) return users;
    return users.filter(u => u.toLowerCase().includes(lookupQuery.toLowerCase()));
  }, [lookupQuery, users]);

  const userEntries = selectedUser
    ? entries.filter(e => e.name === selectedUser).sort((a, b) => b.date.localeCompare(a.date))
    : [];

  const summaryData = useMemo(() => {
    const map = {};
    entries.forEach(e => {
      if (!map[e.name]) map[e.name] = 0;
      map[e.name] += Number(e.hours);
    });
    return Object.entries(map).sort((a, b) => b[1] - a[1]);
  }, [entries]);

  const totalHours = entries.reduce((s, e) => s + Number(e.hours), 0);

  if (loading) return (
    <div style={{ minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", background: "#F8FAFF", fontFamily: "'Inter', sans-serif" }}>
      <div style={{ textAlign: "center", color: "#64748B" }}>
        <div style={{ fontSize: 40, marginBottom: 12 }}>⏱</div>
        <div style={{ fontWeight: 600 }}>Loading HourLogger…</div>
      </div>
    </div>
  );

  return (
    <div style={{ minHeight: "100vh", background: "#F8FAFF", fontFamily: "'Inter', 'Segoe UI', sans-serif", color: "#1E293B" }}>

      {/* Header */}
      <div style={{ background: ACCENT, color: "#fff", padding: "18px 28px", display: "flex", alignItems: "center", justifyContent: "space-between", boxShadow: "0 2px 12px rgba(37,99,235,0.25)" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <span style={{ fontSize: 26 }}>⏱</span>
          <div>
            <div style={{ fontWeight: 700, fontSize: 20, letterSpacing: "-0.3px" }}>HourLogger</div>
            <div style={{ fontSize: 12, opacity: 0.82 }}>Track & export team hours</div>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <Pill label={`${entries.length} entries`} />
          <Pill label={`${totalHours.toFixed(1)} hrs total`} accent />
        </div>
      </div>

      {/* Error banner */}
      {error && (
        <div style={{ background: "#FEF2F2", borderBottom: "1px solid #FECACA", color: "#DC2626", padding: "12px 28px", fontSize: 14, display: "flex", justifyContent: "space-between" }}>
          <span>⚠️ {error}</span>
          <button onClick={() => setError(null)} style={{ background: "none", border: "none", color: "#DC2626", cursor: "pointer", fontWeight: 700 }}>✕</button>
        </div>
      )}

      {/* Tabs */}
      <div style={{ display: "flex", gap: 4, padding: "14px 28px 0", borderBottom: "2px solid #E2E8F0", background: "#fff" }}>
        {[
          { id: "log", label: "📋 Log Hours" },
          { id: "lookup", label: "🔍 Look Up User" },
          { id: "summary", label: "📊 Summary" },
        ].map(tab => (
          <button key={tab.id} onClick={() => setView(tab.id)} style={{
            padding: "8px 20px", border: "none",
            borderBottom: view === tab.id ? `3px solid ${ACCENT}` : "3px solid transparent",
            background: "none", color: view === tab.id ? ACCENT : "#64748B",
            fontWeight: view === tab.id ? 700 : 500, fontSize: 14, cursor: "pointer",
            marginBottom: -2, transition: "color 0.15s", fontFamily: "inherit",
          }}>{tab.label}</button>
        ))}
      </div>

      <div style={{ padding: "28px", maxWidth: 820, margin: "0 auto" }}>

        {/* ── LOG HOURS ── */}
        {view === "log" && (
          <div>
            <SectionTitle>Log Hours</SectionTitle>
            <div style={{ background: "#fff", borderRadius: 14, padding: "24px", boxShadow: "0 1px 6px rgba(0,0,0,0.08)", marginBottom: 28 }}>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>

                {/* Name autocomplete */}
                <div style={{ position: "relative" }}>
                  <Label>Name *</Label>
                  <input
                    value={logName}
                    onChange={e => { setLogName(e.target.value); setNameDropdown(true); }}
                    onFocus={() => setNameDropdown(true)}
                    onBlur={() => setTimeout(() => setNameDropdown(false), 160)}
                    placeholder="Enter or select name"
                    style={inputStyle}
                  />
                  {nameDropdown && nameSuggestions.length > 0 && (
                    <div style={{ position: "absolute", top: "calc(100% + 2px)", left: 0, right: 0, background: "#fff", border: "1.5px solid #CBD5E1", borderRadius: 8, zIndex: 99, boxShadow: "0 4px 16px rgba(0,0,0,0.1)", maxHeight: 180, overflowY: "auto" }}>
                      {nameSuggestions.map(u => (
                        <div key={u} onMouseDown={() => { setLogName(u); setNameDropdown(false); }}
                          style={{ padding: "10px 14px", cursor: "pointer", fontSize: 14, borderBottom: "1px solid #F1F5F9" }}
                          onMouseEnter={e => e.currentTarget.style.background = SOFT_BG}
                          onMouseLeave={e => e.currentTarget.style.background = ""}
                        >{u}</div>
                      ))}
                    </div>
                  )}
                </div>

                <div>
                  <Label>Hours *</Label>
                  <input type="number" min="0.25" step="0.25" value={logHours} onChange={e => setLogHours(e.target.value)} placeholder="e.g. 7.5" style={inputStyle} />
                </div>
                <div>
                  <Label>Date *</Label>
                  <input type="date" value={logDate} onChange={e => setLogDate(e.target.value)} style={inputStyle} />
                </div>
                <div>
                  <Label>Note (optional)</Label>
                  <input value={logNote} onChange={e => setLogNote(e.target.value)} placeholder="Project, task, etc." style={inputStyle} />
                </div>
              </div>

              <div style={{ marginTop: 20, display: "flex", alignItems: "center", gap: 14 }}>
                <button onClick={handleLog} disabled={!logName.trim() || !logHours || !logDate || saving} style={{
                  background: ACCENT, color: "#fff", border: "none", borderRadius: 8,
                  padding: "11px 28px", fontWeight: 700, fontSize: 15, cursor: "pointer",
                  opacity: (!logName.trim() || !logHours || !logDate || saving) ? 0.5 : 1,
                  fontFamily: "inherit",
                }}>
                  {saving ? "Saving…" : "Save Entry"}
                </button>
                {logSuccess && <span style={{ color: "#16A34A", fontWeight: 600, fontSize: 14 }}>✓ Entry saved!</span>}
              </div>
            </div>

            {entries.length > 0 && (
              <>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                  <SectionTitle style={{ margin: 0 }}>All Entries</SectionTitle>
                  <button onClick={() => exportExcel()} style={exportBtnStyle}>⬇ Export All to Excel</button>
                </div>
                <div style={{ background: "#fff", borderRadius: 14, overflow: "hidden", boxShadow: "0 1px 6px rgba(0,0,0,0.07)" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
                    <thead>
                      <tr style={{ background: SOFT_BG, borderBottom: "2px solid #E2E8F0" }}>
                        {["Name", "Date", "Hours", "Note", ""].map(h => (
                          <th key={h} style={{ padding: "11px 14px", textAlign: "left", fontWeight: 700, color: "#475569", fontSize: 12, textTransform: "uppercase", letterSpacing: "0.5px" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {entries.map(e => (
                        <tr key={e.id} style={{ borderBottom: "1px solid #F1F5F9" }}
                          onMouseEnter={ev => ev.currentTarget.style.background = "#FAFBFF"}
                          onMouseLeave={ev => ev.currentTarget.style.background = ""}
                        >
                          {editId === e.id ? (
                            <>
                              <td style={tdStyle}><strong>{e.name}</strong></td>
                              <td style={tdStyle}><input type="date" value={editDate} onChange={ev => setEditDate(ev.target.value)} style={{ ...inputStyle, padding: "5px 8px", fontSize: 13 }} /></td>
                              <td style={tdStyle}><input type="number" value={editHours} min="0.25" step="0.25" onChange={ev => setEditHours(ev.target.value)} style={{ ...inputStyle, width: 70, padding: "5px 8px", fontSize: 13 }} /></td>
                              <td style={tdStyle}><input value={editNote} onChange={ev => setEditNote(ev.target.value)} style={{ ...inputStyle, padding: "5px 8px", fontSize: 13 }} /></td>
                              <td style={tdStyle}>
                                <button onClick={() => saveEdit(e.id)} style={smallBtnStyle("#16A34A")}>Save</button>
                                <button onClick={() => setEditId(null)} style={{ ...smallBtnStyle("#64748B"), marginLeft: 6 }}>Cancel</button>
                              </td>
                            </>
                          ) : (
                            <>
                              <td style={{ ...tdStyle, fontWeight: 600 }}>{e.name}</td>
                              <td style={tdStyle}>{formatDate(e.date)}</td>
                              <td style={{ ...tdStyle, fontWeight: 700, color: ACCENT }}>{e.hours}h</td>
                              <td style={{ ...tdStyle, color: "#64748B" }}>{e.note || "—"}</td>
                              <td style={tdStyle}>
                                <button onClick={() => startEdit(e)} style={smallBtnStyle(ACCENT)}>Edit</button>
                                <button onClick={() => handleDelete(e.id)} style={{ ...smallBtnStyle("#EF4444"), marginLeft: 6 }}>Delete</button>
                              </td>
                            </>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </>
            )}
            {entries.length === 0 && <EmptyState icon="📝" text="No entries yet. Log your first hours above." />}
          </div>
        )}

        {/* ── LOOKUP ── */}
        {view === "lookup" && (
          <div>
            <SectionTitle>Look Up User</SectionTitle>
            <div style={{ background: "#fff", borderRadius: 14, padding: 24, boxShadow: "0 1px 6px rgba(0,0,0,0.08)", marginBottom: 24 }}>
              <Label>Search by name</Label>
              <input value={lookupQuery} onChange={e => { setLookupQuery(e.target.value); setSelectedUser(null); }}
                placeholder="Type a name to search…" style={{ ...inputStyle, fontSize: 16 }} autoFocus />
              {lookupQuery && lookupResults.length === 0 && (
                <div style={{ color: "#94A3B8", marginTop: 12, fontSize: 14 }}>No users found for "{lookupQuery}"</div>
              )}
              {lookupResults.length > 0 && !selectedUser && (
                <div style={{ marginTop: 12, display: "flex", flexWrap: "wrap", gap: 8 }}>
                  {lookupResults.map(u => (
                    <button key={u} onClick={() => setSelectedUser(u)} style={{
                      padding: "8px 18px", borderRadius: 999, border: `1.5px solid ${ACCENT}`,
                      background: SOFT_BG, color: ACCENT, fontWeight: 600, cursor: "pointer", fontSize: 14, fontFamily: "inherit",
                    }}>{u}</button>
                  ))}
                </div>
              )}
            </div>

            {selectedUser && (
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                  <div>
                    <div style={{ fontWeight: 700, fontSize: 20 }}>{selectedUser}</div>
                    <div style={{ color: "#64748B", fontSize: 14 }}>
                      {userEntries.length} {userEntries.length === 1 ? "entry" : "entries"} · <strong style={{ color: ACCENT }}>{getTotalHours(userEntries).toFixed(1)} total hours</strong>
                    </div>
                  </div>
                  <div style={{ display: "flex", gap: 10 }}>
                    <button onClick={() => exportExcel(selectedUser)} style={exportBtnStyle}>⬇ Export to Excel</button>
                    <button onClick={() => setSelectedUser(null)} style={{ ...exportBtnStyle, background: "#F1F5F9", color: "#475569", border: "none" }}>✕ Clear</button>
                  </div>
                </div>
                {userEntries.length === 0 ? (
                  <EmptyState icon="🕐" text="No hours logged for this user yet." />
                ) : (
                  <div style={{ background: "#fff", borderRadius: 14, overflow: "hidden", boxShadow: "0 1px 6px rgba(0,0,0,0.07)" }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
                      <thead>
                        <tr style={{ background: SOFT_BG, borderBottom: "2px solid #E2E8F0" }}>
                          {["Date", "Hours", "Note"].map(h => (
                            <th key={h} style={{ padding: "11px 16px", textAlign: "left", fontWeight: 700, color: "#475569", fontSize: 12, textTransform: "uppercase" }}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {userEntries.map(e => (
                          <tr key={e.id} style={{ borderBottom: "1px solid #F1F5F9" }}>
                            <td style={tdStyle}>{formatDate(e.date)}</td>
                            <td style={{ ...tdStyle, fontWeight: 700, color: ACCENT }}>{e.hours}h</td>
                            <td style={{ ...tdStyle, color: "#64748B" }}>{e.note || "—"}</td>
                          </tr>
                        ))}
                        <tr style={{ background: SOFT_BG }}>
                          <td style={{ ...tdStyle, fontWeight: 700 }}>Total</td>
                          <td style={{ ...tdStyle, fontWeight: 800, color: ACCENT, fontSize: 16 }}>{getTotalHours(userEntries).toFixed(1)}h</td>
                          <td style={tdStyle}></td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}
            {!lookupQuery && !selectedUser && users.length === 0 && (
              <EmptyState icon="👤" text="No users yet. Log hours first to add users." />
            )}
          </div>
        )}

        {/* ── SUMMARY ── */}
        {view === "summary" && (
          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
              <SectionTitle style={{ margin: 0 }}>All Users Summary</SectionTitle>
              {entries.length > 0 && <button onClick={() => exportExcel()} style={exportBtnStyle}>⬇ Export All to Excel</button>}
            </div>
            {summaryData.length === 0 ? (
              <EmptyState icon="📊" text="No data yet. Start logging hours to see the summary." />
            ) : (
              <div style={{ display: "grid", gap: 12 }}>
                {summaryData.map(([name, hours]) => {
                  const pct = totalHours > 0 ? (hours / totalHours) * 100 : 0;
                  const userEnt = entries.filter(e => e.name === name);
                  return (
                    <div key={name} style={{ background: "#fff", borderRadius: 12, padding: "18px 20px", boxShadow: "0 1px 4px rgba(0,0,0,0.07)" }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                        <div>
                          <div style={{ fontWeight: 700, fontSize: 16 }}>{name}</div>
                          <div style={{ color: "#64748B", fontSize: 13 }}>{userEnt.length} {userEnt.length === 1 ? "entry" : "entries"}</div>
                        </div>
                        <div style={{ textAlign: "right" }}>
                          <div style={{ fontWeight: 800, fontSize: 22, color: ACCENT }}>{hours.toFixed(1)}</div>
                          <div style={{ fontSize: 12, color: "#94A3B8" }}>hours ({pct.toFixed(1)}%)</div>
                        </div>
                      </div>
                      <div style={{ background: "#E2E8F0", borderRadius: 999, height: 7 }}>
                        <div style={{ background: ACCENT, borderRadius: 999, height: 7, width: `${pct}%`, transition: "width 0.4s ease" }} />
                      </div>
                    </div>
                  );
                })}
                <div style={{ background: ACCENT, borderRadius: 12, padding: "16px 20px", color: "#fff", display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 4 }}>
                  <span style={{ fontWeight: 700, fontSize: 15 }}>Grand Total</span>
                  <span style={{ fontWeight: 800, fontSize: 24 }}>{totalHours.toFixed(1)} hrs</span>
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

function Label({ children }) {
  return <div style={{ fontSize: 13, fontWeight: 600, color: "#475569", marginBottom: 6 }}>{children}</div>;
}
function SectionTitle({ children, style }) {
  return <div style={{ fontSize: 18, fontWeight: 700, color: "#1E293B", marginBottom: 16, ...style }}>{children}</div>;
}
function Pill({ label, accent }) {
  return (
    <span style={{ background: accent ? "rgba(255,255,255,0.25)" : "rgba(255,255,255,0.15)", border: "1px solid rgba(255,255,255,0.3)", color: "#fff", borderRadius: 999, padding: "4px 12px", fontSize: 12, fontWeight: 600 }}>{label}</span>
  );
}
function EmptyState({ icon, text }) {
  return (
    <div style={{ textAlign: "center", padding: "52px 24px", color: "#94A3B8", background: "#fff", borderRadius: 14, boxShadow: "0 1px 6px rgba(0,0,0,0.06)" }}>
      <div style={{ fontSize: 40, marginBottom: 12 }}>{icon}</div>
      <div style={{ fontSize: 15 }}>{text}</div>
    </div>
  );
}

const inputStyle = { width: "100%", padding: "10px 13px", border: "1.5px solid #CBD5E1", borderRadius: 8, fontSize: 14, outline: "none", boxSizing: "border-box", fontFamily: "inherit", color: "#1E293B", background: "#fff" };
const tdStyle = { padding: "12px 14px", verticalAlign: "middle" };
const exportBtnStyle = { background: "#EFF6FF", color: ACCENT, border: `1.5px solid #BFDBFE`, borderRadius: 8, padding: "9px 18px", fontWeight: 700, fontSize: 13, cursor: "pointer", fontFamily: "inherit" };
function smallBtnStyle(color) {
  return { background: "none", border: `1px solid ${color}`, color, borderRadius: 6, padding: "4px 10px", fontSize: 12, fontWeight: 600, cursor: "pointer", fontFamily: "inherit" };
}
