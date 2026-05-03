import { useState, useCallback, useRef } from "react";
import * as XLSX from "https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs";
import {
  LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid,
  Tooltip, Legend, ResponsiveContainer, ReferenceLine
} from "recharts";

/* ──────────────── Design tokens ──────────────── */
const C = {
  bg:       "#0a0e1a",
  surface:  "#111827",
  card:     "#161d2e",
  border:   "#1e2d44",
  accent1:  "#00d4ff",
  accent2:  "#7c3aed",
  accent3:  "#10b981",
  accent4:  "#f59e0b",
  danger:   "#ef4444",
  text:     "#e2e8f0",
  muted:    "#64748b",
  grid:     "#1a2535",
};

/* ──────────────── Helpers ──────────────── */
const fmt = (n, opts = {}) =>
  typeof n === "number"
    ? n.toLocaleString("en-US", { maximumFractionDigits: 2, ...opts })
    : "—";
const pct = (n) =>
  typeof n === "number" ? (n * 100).toFixed(1) + "%" : "—";

const MONTH_ORDER = [
  "July","August","September","October","November","December",
  "January","February","March","April","May","June",
];
const normMonth = (s) =>
  String(s).trim().toLowerCase().replace(/^./, (c) => c.toUpperCase()).replace("September","September").replace("september","September");

/* ──────────────── Parse raw sheet ──────────────── */
function parseSheet(wb) {
  const ws = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  // Row 1 = months header (0-indexed), rows 2–5 = data rows, rows 9–11+13+15+17+19
  const monthRow = raw[1];
  const labels = {
    expectedRevenue:    raw[2]?.[0],
    actualRevenue:      raw[3]?.[0],
    overdue:            raw[4]?.[0],
    overdueRate:        raw[5]?.[0],
    overdueCount:       raw[11]?.[0],
    payingCount:        raw[13]?.[0],
    activeContracts:    raw[15]?.[0],
    overdueContracts:   raw[17]?.[0],
    newContracts:       raw[19]?.[0],
  };

  const months = [];
  for (let col = 1; col < monthRow.length; col++) {
    const rawMonth = monthRow[col];
    if (!rawMonth) continue;
    const month = normMonth(rawMonth);

    months.push({
      col,
      month,
      expectedRevenue:  raw[2]?.[col]  ?? null,
      actualRevenue:    raw[3]?.[col]  ?? null,
      overdue:          raw[4]?.[col]  ?? null,
      overdueRate:      raw[5]?.[col]  ?? null,
      overdueCount:     raw[11]?.[col] ?? null,
      payingCount:      raw[13]?.[col] ?? null,
      activeContracts:  raw[15]?.[col] ?? null,
      overdueContracts: raw[17]?.[col] ?? null,
      newContracts:     raw[19]?.[col] ?? null,
    });
  }

  return { months, labels };
}

/* ──────────────── Aggregate ──────────────── */
function aggregate(months) {
  const sum = (key) => months.reduce((a, m) => a + (m[key] ?? 0), 0);
  const avg = (key) => {
    const valid = months.filter((m) => m[key] != null);
    return valid.length ? valid.reduce((a, m) => a + m[key], 0) / valid.length : 0;
  };
  return {
    totalExpected:   sum("expectedRevenue"),
    totalActual:     sum("actualRevenue"),
    totalOverdue:    sum("overdue"),
    avgOverdueRate:  avg("overdueRate"),
    lastActive:      months[months.length - 1]?.activeContracts ?? 0,
  };
}

/* ──────────────── KPI Card ──────────────── */
function KPICard({ label, value, sub, color, icon }) {
  return (
    <div style={{
      background: C.card, border: `1px solid ${C.border}`, borderRadius: 14,
      padding: "20px 24px", display: "flex", flexDirection: "column", gap: 8,
      borderTop: `3px solid ${color}`, minWidth: 0,
    }}>
      <div style={{ color: C.muted, fontSize: 12, fontFamily: "'Space Mono', monospace", letterSpacing: 1, textTransform:"uppercase" }}>
        {icon} {label}
      </div>
      <div style={{ color: C.text, fontSize: 26, fontWeight: 700, fontFamily: "'Sora', sans-serif", whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>
        {value}
      </div>
      {sub && <div style={{ color: C.muted, fontSize: 12 }}>{sub}</div>}
    </div>
  );
}

/* ──────────────── Trend arrow ──────────────── */
function Trend({ current, previous }) {
  if (previous == null || current == null) return null;
  const up = current >= previous;
  return (
    <span style={{ color: up ? C.accent3 : C.danger, fontSize: 12, marginLeft: 4 }}>
      {up ? "▲" : "▼"} {Math.abs(((current - previous) / (previous || 1)) * 100).toFixed(1)}%
    </span>
  );
}

/* ──────────────── Custom tooltip ──────────────── */
const CustomTooltip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{
      background: C.surface, border: `1px solid ${C.border}`, borderRadius: 10,
      padding: "12px 16px", fontSize: 13, color: C.text,
    }}>
      <div style={{ fontWeight: 700, marginBottom: 8, color: C.accent1 }}>{label}</div>
      {payload.map((p) => (
        <div key={p.name} style={{ color: p.color, marginBottom: 4 }}>
          {p.name}: <b>{fmt(p.value)}</b>
        </div>
      ))}
    </div>
  );
};

/* ──────────────── Upload zone ──────────────── */
function UploadZone({ onFile }) {
  const [dragging, setDragging] = useState(false);
  const inputRef = useRef();

  const handle = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: "array" });
      onFile(wb, file.name);
    };
    reader.readAsArrayBuffer(file);
  };

  return (
    <div
      onClick={() => inputRef.current?.click()}
      onDrop={(e) => { e.preventDefault(); setDragging(false); handle(e.dataTransfer.files[0]); }}
      onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
      onDragLeave={() => setDragging(false)}
      style={{
        border: `2px dashed ${dragging ? C.accent1 : C.border}`,
        borderRadius: 18, padding: "60px 40px", textAlign: "center",
        cursor: "pointer", transition: "all 0.2s",
        background: dragging ? "rgba(0,212,255,0.05)" : C.card,
      }}
    >
      <input ref={inputRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }}
        onChange={(e) => handle(e.target.files[0])} />
      <div style={{ fontSize: 48, marginBottom: 16 }}>📊</div>
      <div style={{ color: C.text, fontSize: 18, fontWeight: 600, fontFamily: "'Sora', sans-serif" }}>
        Drop your Excel file here
      </div>
      <div style={{ color: C.muted, marginTop: 8, fontSize: 14 }}>
        or click to browse · .xlsx / .xls
      </div>
    </div>
  );
}

/* ──────────────── Main App ──────────────── */
export default function App() {
  const [data, setData] = useState(null);
  const [fileName, setFileName] = useState("");
  const [activeTab, setActiveTab] = useState("overview");

  const handleFile = useCallback((wb, name) => {
    const parsed = parseSheet(wb);
    setData(parsed);
    setFileName(name);
  }, []);

  /* ── Inject fonts ── */
  if (!document.getElementById("dash-fonts")) {
    const l = document.createElement("link");
    l.id = "dash-fonts";
    l.rel = "stylesheet";
    l.href = "https://fonts.googleapis.com/css2?family=Sora:wght@400;600;700&family=Space+Mono:wght@400;700&display=swap";
    document.head.appendChild(l);
  }

  const root = {
    minHeight: "100vh", background: C.bg, color: C.text,
    fontFamily: "'Sora', sans-serif", padding: "0 0 60px",
  };

  if (!data) {
    return (
      <div style={root}>
        <div style={{ maxWidth: 700, margin: "0 auto", padding: "80px 24px" }}>
          <div style={{ textAlign: "center", marginBottom: 48 }}>
            <div style={{ color: C.accent1, fontFamily: "'Space Mono', monospace", fontSize: 12, letterSpacing: 3, marginBottom: 12 }}>
              FINANCIAL INTELLIGENCE
            </div>
            <h1 style={{ fontSize: 40, fontWeight: 700, margin: 0, lineHeight: 1.2 }}>
              Claude<span style={{ color: C.accent1 }}>.</span>Dashboard
            </h1>
            <p style={{ color: C.muted, marginTop: 12 }}>Upload your Excel report to visualize financial performance</p>
          </div>
          <UploadZone onFile={handleFile} />
        </div>
      </div>
    );
  }

  const { months } = data;
  const agg = aggregate(months);

  // Chart data — deduplicate by labeling repeated months with year index
  let yearIdx = 0;
  let prevMonth = null;
  const chartData = months.map((m, i) => {
    if (prevMonth && MONTH_ORDER.indexOf(m.month) < MONTH_ORDER.indexOf(prevMonth)) yearIdx++;
    prevMonth = m.month;
    const label = yearIdx > 0 ? `${m.month.slice(0, 3)} Y${yearIdx + 1}` : m.month.slice(0, 3);
    return {
      label,
      fullMonth: m.month,
      expectedRevenue: m.expectedRevenue,
      actualRevenue:   m.actualRevenue,
      overdue:         m.overdue,
      overdueRate:     m.overdueRate != null ? +(m.overdueRate * 100).toFixed(1) : null,
      activeContracts: m.activeContracts,
      newContracts:    m.newContracts,
      _i: i,
    };
  });

  const tabs = [
    { id: "overview",   label: "Overview" },
    { id: "revenue",    label: "Revenue" },
    { id: "overdue",    label: "Overdue" },
    { id: "contracts",  label: "Contracts" },
    { id: "table",      label: "Data Table" },
  ];

  return (
    <div style={root}>
      {/* Header */}
      <div style={{
        borderBottom: `1px solid ${C.border}`, padding: "20px 32px",
        display: "flex", alignItems: "center", justifyContent: "space-between",
        background: C.surface, position: "sticky", top: 0, zIndex: 100,
      }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <span style={{ fontSize: 22, fontWeight: 700, color: C.accent1 }}>⬡</span>
          <span style={{ fontWeight: 700, fontSize: 18 }}>Claude<span style={{ color: C.accent1 }}>.</span>Dashboard</span>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <span style={{ color: C.muted, fontSize: 12, fontFamily: "'Space Mono', monospace" }}>{fileName}</span>
          <button
            onClick={() => { setData(null); setFileName(""); }}
            style={{
              background: "transparent", border: `1px solid ${C.border}`, borderRadius: 8,
              color: C.muted, padding: "6px 14px", cursor: "pointer", fontSize: 13,
            }}
          >↑ Upload New</button>
        </div>
      </div>

      <div style={{ maxWidth: 1400, margin: "0 auto", padding: "32px 24px 0" }}>
        {/* KPI Row */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: 16, marginBottom: 32 }}>
          <KPICard icon="💰" label="Total Expected Revenue" value={`SAR ${fmt(agg.totalExpected)}`} color={C.accent1} />
          <KPICard icon="✅" label="Total Actual Revenue" value={`SAR ${fmt(agg.totalActual)}`}
            sub={`${((agg.totalActual / agg.totalExpected) * 100).toFixed(1)}% collection rate`} color={C.accent3} />
          <KPICard icon="⚠️" label="Total Overdue" value={`SAR ${fmt(agg.totalOverdue)}`}
            sub={`${((agg.totalOverdue / agg.totalExpected) * 100).toFixed(1)}% of expected`} color={C.danger} />
          <KPICard icon="📈" label="Avg Overdue Rate" value={pct(agg.avgOverdueRate)} color={C.accent4} />
          <KPICard icon="📋" label="Active Contracts" value={agg.lastActive} sub="latest month" color={C.accent2} />
        </div>

        {/* Tabs */}
        <div style={{ display: "flex", gap: 4, borderBottom: `1px solid ${C.border}`, marginBottom: 28 }}>
          {tabs.map((t) => (
            <button key={t.id} onClick={() => setActiveTab(t.id)} style={{
              background: "transparent", border: "none", cursor: "pointer",
              color: activeTab === t.id ? C.accent1 : C.muted,
              fontFamily: "'Sora', sans-serif", fontSize: 14, fontWeight: activeTab === t.id ? 700 : 400,
              padding: "10px 18px",
              borderBottom: activeTab === t.id ? `2px solid ${C.accent1}` : "2px solid transparent",
              transition: "all 0.15s",
            }}>{t.label}</button>
          ))}
        </div>

        {/* Tab: Overview */}
        {activeTab === "overview" && (
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
            <ChartCard title="Revenue Overview" sub="Expected vs Actual (SAR)">
              <ResponsiveContainer width="100%" height={280}>
                <LineChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${(v / 1000).toFixed(0)}k`} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ color: C.muted, fontSize: 12 }} />
                  <Line type="monotone" dataKey="expectedRevenue" stroke={C.accent1} strokeWidth={2} dot={false} name="Expected" />
                  <Line type="monotone" dataKey="actualRevenue" stroke={C.accent3} strokeWidth={2} dot={false} name="Actual" />
                </LineChart>
              </ResponsiveContainer>
            </ChartCard>

            <ChartCard title="Monthly Overdue Amount" sub="SAR">
              <ResponsiveContainer width="100%" height={280}>
                <BarChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${(v / 1000).toFixed(0)}k`} />
                  <Tooltip content={<CustomTooltip />} />
                  <Bar dataKey="overdue" fill={C.danger} radius={[4, 4, 0, 0]} name="Overdue" />
                </BarChart>
              </ResponsiveContainer>
            </ChartCard>

            <ChartCard title="Overdue Rate %" sub="Monthly percentage of overdue">
              <ResponsiveContainer width="100%" height={260}>
                <LineChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${v}%`} />
                  <Tooltip content={<CustomTooltip />} />
                  <ReferenceLine y={30} stroke={C.accent4} strokeDasharray="4 4" label={{ value: "30%", fill: C.accent4, fontSize: 11 }} />
                  <Line type="monotone" dataKey="overdueRate" stroke={C.accent4} strokeWidth={2} dot={{ r: 3, fill: C.accent4 }} name="Overdue %" />
                </LineChart>
              </ResponsiveContainer>
            </ChartCard>

            <ChartCard title="Active Contracts" sub="Month-over-month growth">
              <ResponsiveContainer width="100%" height={260}>
                <BarChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} />
                  <Tooltip content={<CustomTooltip />} />
                  <Bar dataKey="activeContracts" fill={C.accent2} radius={[4, 4, 0, 0]} name="Active Contracts" />
                  <Bar dataKey="newContracts" fill={C.accent3} radius={[4, 4, 0, 0]} name="New Contracts" />
                </BarChart>
              </ResponsiveContainer>
            </ChartCard>
          </div>
        )}

        {/* Tab: Revenue */}
        {activeTab === "revenue" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 24 }}>
            <ChartCard title="Expected vs Actual Revenue" sub="Full timeline comparison (SAR)">
              <ResponsiveContainer width="100%" height={340}>
                <BarChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${(v / 1000).toFixed(0)}k`} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ color: C.muted, fontSize: 12 }} />
                  <Bar dataKey="expectedRevenue" fill={C.accent1} radius={[4, 4, 0, 0]} name="Expected" opacity={0.7} />
                  <Bar dataKey="actualRevenue" fill={C.accent3} radius={[4, 4, 0, 0]} name="Actual" />
                </BarChart>
              </ResponsiveContainer>
            </ChartCard>

            <ChartCard title="Collection Gap" sub="Expected minus Actual (SAR)">
              <ResponsiveContainer width="100%" height={280}>
                <BarChart data={chartData.map(d => ({
                  ...d, gap: (d.expectedRevenue ?? 0) - (d.actualRevenue ?? 0)
                }))} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${(v / 1000).toFixed(0)}k`} />
                  <Tooltip content={<CustomTooltip />} />
                  <Bar dataKey="gap" fill={C.accent4} radius={[4, 4, 0, 0]} name="Collection Gap" />
                </BarChart>
              </ResponsiveContainer>
            </ChartCard>
          </div>
        )}

        {/* Tab: Overdue */}
        {activeTab === "overdue" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 24 }}>
            <ChartCard title="Overdue Amounts Over Time" sub="SAR — monthly">
              <ResponsiveContainer width="100%" height={320}>
                <LineChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${(v / 1000).toFixed(0)}k`} />
                  <Tooltip content={<CustomTooltip />} />
                  <Line type="monotone" dataKey="overdue" stroke={C.danger} strokeWidth={2.5} dot={{ r: 4, fill: C.danger }} name="Overdue SAR" />
                </LineChart>
              </ResponsiveContainer>
            </ChartCard>

            <ChartCard title="Overdue Rate Trend" sub="% of expected revenue not collected">
              <ResponsiveContainer width="100%" height={300}>
                <LineChart data={chartData} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} tickFormatter={(v) => `${v}%`} />
                  <Tooltip content={<CustomTooltip />} />
                  <ReferenceLine y={20} stroke={C.accent4} strokeDasharray="4 4" />
                  <ReferenceLine y={40} stroke={C.danger} strokeDasharray="4 4" />
                  <Line type="monotone" dataKey="overdueRate" stroke={C.accent4} strokeWidth={2.5} dot={{ r: 4 }} name="Overdue %" />
                </LineChart>
              </ResponsiveContainer>
            </ChartCard>
          </div>
        )}

        {/* Tab: Contracts */}
        {activeTab === "contracts" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 24 }}>
            <ChartCard title="Contract Portfolio Growth" sub="Active, overdue and new contracts">
              <ResponsiveContainer width="100%" height={340}>
                <LineChart data={chartData.map((d, i) => ({
                  ...d,
                  activeContracts: months[i]?.activeContracts,
                  overdueContracts: months[i]?.overdueContracts,
                  newContracts: months[i]?.newContracts,
                }))} margin={{ top: 5, right: 20, left: 10, bottom: 5 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.grid} />
                  <XAxis dataKey="label" tick={{ fill: C.muted, fontSize: 11 }} />
                  <YAxis tick={{ fill: C.muted, fontSize: 11 }} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ color: C.muted, fontSize: 12 }} />
                  <Line type="monotone" dataKey="activeContracts" stroke={C.accent2} strokeWidth={2.5} dot={false} name="Active" />
                  <Line type="monotone" dataKey="overdueContracts" stroke={C.danger} strokeWidth={2} dot={false} name="Overdue Contracts" />
                  <Line type="monotone" dataKey="newContracts" stroke={C.accent3} strokeWidth={2} dot={{ r: 3 }} name="New" />
                </LineChart>
              </ResponsiveContainer>
            </ChartCard>
          </div>
        )}

        {/* Tab: Table */}
        {activeTab === "table" && (
          <div style={{ overflowX: "auto" }}>
            <table style={{
              width: "100%", borderCollapse: "collapse", fontSize: 13,
              fontFamily: "'Space Mono', monospace",
            }}>
              <thead>
                <tr style={{ background: C.surface, borderBottom: `2px solid ${C.accent1}` }}>
                  {["#", "Month", "Expected Revenue", "Actual Revenue", "Overdue", "Overdue Rate",
                    "Overdue Count", "Paying Count", "Active Contracts", "Overdue Contracts", "New Contracts"
                  ].map((h) => (
                    <th key={h} style={{
                      padding: "12px 14px", textAlign: "left", color: C.muted,
                      fontWeight: 400, fontSize: 11, letterSpacing: 1, whiteSpace: "nowrap",
                    }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {months.map((m, i) => {
                  const prev = months[i - 1];
                  const highlight = m.actualRevenue < m.expectedRevenue;
                  return (
                    <tr key={i} style={{
                      background: i % 2 === 0 ? C.card : "transparent",
                      borderBottom: `1px solid ${C.grid}`,
                    }}>
                      <td style={{ padding: "10px 14px", color: C.muted }}>{i + 1}</td>
                      <td style={{ padding: "10px 14px", color: C.accent1, fontWeight: 700 }}>{m.month}</td>
                      <td style={{ padding: "10px 14px" }}>{fmt(m.expectedRevenue)}</td>
                      <td style={{ padding: "10px 14px", color: highlight ? C.accent4 : C.accent3 }}>
                        {fmt(m.actualRevenue)}
                        <Trend current={m.actualRevenue} previous={prev?.actualRevenue} />
                      </td>
                      <td style={{ padding: "10px 14px", color: m.overdue > 0 ? C.danger : C.muted }}>{fmt(m.overdue)}</td>
                      <td style={{ padding: "10px 14px", color: m.overdueRate > 0.4 ? C.danger : m.overdueRate > 0.2 ? C.accent4 : C.accent3 }}>
                        {pct(m.overdueRate)}
                      </td>
                      <td style={{ padding: "10px 14px", color: C.muted }}>{m.overdueCount ?? "—"}</td>
                      <td style={{ padding: "10px 14px" }}>{m.payingCount ?? "—"}</td>
                      <td style={{ padding: "10px 14px", color: C.accent2 }}>{m.activeContracts ?? "—"}</td>
                      <td style={{ padding: "10px 14px", color: m.overdueContracts > 2 ? C.danger : C.muted }}>{m.overdueContracts ?? "—"}</td>
                      <td style={{ padding: "10px 14px", color: C.accent3 }}>{m.newContracts ?? "—"}</td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr style={{ borderTop: `2px solid ${C.accent1}`, background: C.surface }}>
                  <td colSpan={2} style={{ padding: "12px 14px", fontWeight: 700, color: C.accent1 }}>TOTAL / AVG</td>
                  <td style={{ padding: "12px 14px", fontWeight: 700 }}>{fmt(agg.totalExpected)}</td>
                  <td style={{ padding: "12px 14px", fontWeight: 700, color: C.accent3 }}>{fmt(agg.totalActual)}</td>
                  <td style={{ padding: "12px 14px", fontWeight: 700, color: C.danger }}>{fmt(agg.totalOverdue)}</td>
                  <td style={{ padding: "12px 14px", fontWeight: 700, color: C.accent4 }}>{pct(agg.avgOverdueRate)}</td>
                  <td colSpan={5} />
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

/* ──────────────── Chart wrapper ──────────────── */
function ChartCard({ title, sub, children }) {
  return (
    <div style={{
      background: C.card, border: `1px solid ${C.border}`, borderRadius: 14,
      padding: "24px 20px",
    }}>
      <div style={{ marginBottom: 20 }}>
        <div style={{ fontWeight: 700, fontSize: 16, color: C.text }}>{title}</div>
        {sub && <div style={{ color: C.muted, fontSize: 12, marginTop: 4 }}>{sub}</div>}
      </div>
      {children}
    </div>
  );
}
