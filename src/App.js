import { useState, useMemo, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

const C = {
  ok: "#22c55e",
  warning: "#f59e0b",
  critical: "#ef4444",
  okDim: "rgba(34,197,94,0.12)",
  warnDim: "rgba(245,158,11,0.12)",
  critDim: "rgba(239,68,68,0.12)",
  accent: "#6366f1",
  accentDim: "rgba(99,102,241,0.12)",
  bg: "#0f0f14",
  surface: "#16161f",
  surfaceHigh: "#1e1e2a",
  border: "rgba(255,255,255,0.07)",
  text: "#e2e2ef",
  muted: "#6b6b80",
};
const getStatus = (pct) =>
  pct > 100 ? "critical" : pct >= 80 ? "warning" : "ok";
const statusColors = { ok: C.ok, warning: C.warning, critical: C.critical };
const statusDim = { ok: C.okDim, warning: C.warnDim, critical: C.critDim };
const fmt = (n) => (n % 1 === 0 ? n.toString() : n.toFixed(1));

function toDateStr(val) {
  if (!val) return "";
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  if (typeof val === "number") {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  return String(val).slice(0, 10);
}

function parseExcelFile(buffer) {
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheetName =
    wb.SheetNames.find((n) => n.includes("Detail (2)")) ||
    wb.SheetNames.find((n) => n.toLowerCase().includes("detail")) ||
    wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  const headerIdx = raw.findIndex(
    (row) =>
      row &&
      row.some(
        (c) => typeof c === "string" && c.toLowerCase().includes("employee")
      )
  );
  if (headerIdx === -1) throw new Error("No se encontró fila de encabezados.");
  const headers = raw[headerIdx].map((h) =>
    (h || "").toString().trim().toLowerCase()
  );
  const col = (kw) => headers.findIndex((h) => h.includes(kw));
  const iEngagement = col("engagement id");
  const iEmployee = col("employee");
  const iRank = col("rank");
  const iDate = col("week ending");
  const iHours = col("charged hours");
  const iActCode = headers.findIndex(
    (h, i) => h.includes("activity code") && !h.includes("description")
  );
  const iActDesc = headers.findIndex(
    (h) =>
      h.includes("activity code description") ||
      (h.includes("activity") && h.includes("description"))
  );
  const logs = [];
  for (let i = headerIdx + 1; i < raw.length; i++) {
    const row = raw[i];
    if (!row || !row[iEmployee]) continue;
    const hours = Number(row[iHours]);
    if (isNaN(hours) || hours === 0) continue;
    logs.push({
      engagement_id:
        iEngagement >= 0 ? String(row[iEngagement] || "").trim() : "",
      collaborator_name: String(row[iEmployee] || "").trim(),
      rank: iRank >= 0 ? String(row[iRank] || "").trim() : "",
      date: toDateStr(row[iDate]),
      hours_logged: hours,
      activity_id: iActCode >= 0 ? String(row[iActCode] || "").trim() : "",
      activity_name: iActDesc >= 0 ? String(row[iActDesc] || "").trim() : "",
    });
  }
  if (!logs.length) throw new Error("No se encontraron registros de horas.");
  return logs;
}

function ProgressBar({ pct, height = 6 }) {
  const st = getStatus(pct);
  return (
    <div
      style={{
        background: C.border,
        borderRadius: 99,
        height,
        overflow: "hidden",
        position: "relative",
      }}
    >
      <div
        style={{
          position: "absolute",
          left: 0,
          top: 0,
          height: "100%",
          width: `${Math.min(pct, 100)}%`,
          background: statusColors[st],
          borderRadius: 99,
          transition: "width .4s",
        }}
      />
      {pct > 100 && (
        <div
          style={{
            position: "absolute",
            inset: 0,
            background:
              "repeating-linear-gradient(45deg,transparent,transparent 4px,rgba(239,68,68,.25) 4px,rgba(239,68,68,.25) 8px)",
            borderRadius: 99,
          }}
        />
      )}
    </div>
  );
}

function Badge({ status }) {
  const m = {
    ok: { label: "OK", color: C.ok, bg: C.okDim },
    warning: { label: "⚠ Próximo", color: C.warning, bg: C.warnDim },
    critical: { label: "✕ Excedido", color: C.critical, bg: C.critDim },
  }[status];
  return (
    <span
      style={{
        display: "inline-block",
        padding: "2px 8px",
        borderRadius: 99,
        background: m.bg,
        color: m.color,
        fontSize: 11,
        fontWeight: 700,
        letterSpacing: ".04em",
        whiteSpace: "nowrap",
      }}
    >
      {m.label}
    </span>
  );
}

function KpiCard({ label, value, sub, color, icon, onClick }) {
  return (
    <div
      onClick={onClick}
      style={{
        background: C.surface,
        border: `1px solid ${C.border}`,
        borderRadius: 12,
        padding: "18px 20px",
        display: "flex",
        flexDirection: "column",
        gap: 4,
        borderTop: `3px solid ${color || C.accent}`,
        cursor: onClick ? "pointer" : "default",
      }}
    >
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
        }}
      >
        <span
          style={{
            fontSize: 11,
            color: C.muted,
            textTransform: "uppercase",
            letterSpacing: ".06em",
          }}
        >
          {label}
        </span>
        <span style={{ fontSize: 16 }}>{icon}</span>
      </div>
      <div
        style={{
          fontSize: 26,
          fontWeight: 800,
          color: color || C.text,
          fontFamily: "monospace",
          lineHeight: 1.1,
        }}
      >
        {value}
      </div>
      {sub && <div style={{ fontSize: 11, color: C.muted }}>{sub}</div>}
    </div>
  );
}

function Sparkline({ points, color = C.accent, height = 60 }) {
  if (!points || points.length < 2) return null;
  const W = 500,
    pad = 2;
  const max = Math.max(...points.map((p) => p.y), 1);
  const xs = points.map(
    (_, i) => pad + (i / (points.length - 1)) * (W - pad * 2)
  );
  const ys = points.map((p) => height - pad - (p.y / max) * (height - pad * 2));
  const path = xs
    .map((x, i) => `${i === 0 ? "M" : "L"}${x},${ys[i]}`)
    .join(" ");
  const area = `${path} L${xs[xs.length - 1]},${height} L${xs[0]},${height} Z`;
  return (
    <svg
      width="100%"
      height={height}
      viewBox={`0 0 ${W} ${height}`}
      preserveAspectRatio="none"
    >
      <defs>
        <linearGradient id="sg" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={color} stopOpacity=".3" />
          <stop offset="100%" stopColor={color} stopOpacity="0" />
        </linearGradient>
      </defs>
      <path d={area} fill="url(#sg)" />
      <path
        d={path}
        fill="none"
        stroke={color}
        strokeWidth={1.5}
        strokeLinejoin="round"
        strokeLinecap="round"
      />
    </svg>
  );
}

function UploadScreen({ onLoad, error }) {
  const inputRef = useRef();
  const [drag, setDrag] = useState(false);
  const handle = useCallback(
    (file) => {
      if (!file) return;
      const r = new FileReader();
      r.onload = (e) => onLoad(new Uint8Array(e.target.result), file.name);
      r.readAsArrayBuffer(file);
    },
    [onLoad]
  );
  return (
    <div
      style={{
        minHeight: "100vh",
        background: C.bg,
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        fontFamily: "sans-serif",
      }}
    >
      <div
        style={{
          textAlign: "center",
          maxWidth: 500,
          padding: 32,
          width: "100%",
        }}
      >
        <div
          style={{
            width: 60,
            height: 60,
            borderRadius: 16,
            background: `linear-gradient(135deg,${C.accent},#818cf8)`,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            fontSize: 28,
            margin: "0 auto 20px",
          }}
        >
          ⏱
        </div>
        <div
          style={{
            fontSize: 26,
            fontWeight: 800,
            color: C.text,
            marginBottom: 8,
          }}
        >
          HoursControl
        </div>
        <div style={{ fontSize: 14, color: C.muted, marginBottom: 32 }}>
          Cargá tu reporte de horas en Excel para visualizar el dashboard.
        </div>
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDrag(true);
          }}
          onDragLeave={() => setDrag(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDrag(false);
            handle(e.dataTransfer.files[0]);
          }}
          onClick={() => inputRef.current.click()}
          style={{
            border: `2px dashed ${drag ? C.accent : C.border}`,
            borderRadius: 16,
            padding: "44px 32px",
            cursor: "pointer",
            background: drag ? C.accentDim : C.surface,
            transition: "all .2s",
            marginBottom: 16,
          }}
        >
          <div style={{ fontSize: 40, marginBottom: 12 }}>📂</div>
          <div style={{ fontSize: 15, color: C.text, fontWeight: 700 }}>
            Arrastrá tu archivo Excel acá
          </div>
          <div style={{ fontSize: 12, color: C.muted, marginTop: 6 }}>
            o hacé click para seleccionar · .xlsx / .xls
          </div>
        </div>
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls"
          style={{ display: "none" }}
          onChange={(e) => handle(e.target.files[0])}
        />
        {error && (
          <div
            style={{
              background: C.critDim,
              border: `1px solid rgba(239,68,68,.3)`,
              borderRadius: 10,
              padding: "12px 16px",
              fontSize: 13,
              color: C.critical,
              marginBottom: 16,
              textAlign: "left",
            }}
          >
            ⚠ {error}
          </div>
        )}
        <div
          style={{
            background: C.surface,
            border: `1px solid ${C.border}`,
            borderRadius: 12,
            padding: "16px 20px",
            textAlign: "left",
          }}
        >
          <div
            style={{
              fontSize: 12,
              fontWeight: 700,
              color: C.text,
              marginBottom: 10,
            }}
          >
            Columnas requeridas (hoja{" "}
            <span style={{ color: C.accent, fontFamily: "monospace" }}>
              Detail (2)
            </span>
            ):
          </div>
          {[
            ["Engagement ID", "ID del proyecto"],
            ["Employee / Tech Product Name", "Colaborador"],
            ["Rank / Method", "Rango"],
            ["Week Ending Date", "Fecha"],
            ["Charged Hours / Tech Quantity", "Horas"],
            ["Activity Code", "Código actividad"],
            ["Activity Code Description", "Descripción"],
          ].map(([c, d]) => (
            <div
              key={c}
              style={{
                display: "flex",
                gap: 8,
                marginBottom: 5,
                alignItems: "flex-start",
              }}
            >
              <span
                style={{
                  fontFamily: "monospace",
                  fontSize: 10,
                  color: C.accent,
                  background: C.accentDim,
                  padding: "2px 6px",
                  borderRadius: 4,
                  whiteSpace: "nowrap",
                }}
              >
                {c}
              </span>
              <span style={{ fontSize: 11, color: C.muted }}>{d}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

export default function App() {
  // ── ALL STATE ─────────────────────────────────────────────────────────────
  const [logs, setLogs] = useState(null);
  const [fileName, setFileName] = useState("");
  const [error, setError] = useState("");
  const [budgets, setBudgets] = useState({});
  const [projectBudget, setProjectBudget] = useState(0);
  const [selCollab, setSelCollab] = useState("all");
  const [selActivity, setSelActivity] = useState("all");
  const [selRank, setSelRank] = useState("all");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [activeTab, setActiveTab] = useState("overview");
  const [editProjBudget, setEditProjBudget] = useState(false);
  const [editActBudget, setEditActBudget] = useState(null);
  const [showAddLog, setShowAddLog] = useState(false);
  const [newLog, setNewLog] = useState({
    date: "",
    collaborator_name: "",
    activity_id: "",
    activity_name: "",
    hours_logged: "",
    rank: "",
  });
  const [projBudgetInput, setProjBudgetInput] = useState("");
  const [actBudgetInput, setActBudgetInput] = useState("");

  const handleFile = useCallback((buffer, name) => {
    try {
      const data = parseExcelFile(buffer);
      setLogs(data);
      setFileName(name);
      setError("");
      setProjectBudget(0);
      setBudgets({});
      setActiveTab("overview");
      setSelCollab("all");
      setSelActivity("all");
      setSelRank("all");
      setDateFrom("");
      setDateTo("");
    } catch (e) {
      setError(e.message);
    }
  }, []);

  // ── ALL HOOKS (must run unconditionally) ─────────────────────────────────
  const safeLogs = logs || [];

  const collaborators = useMemo(
    () => [...new Set(safeLogs.map((l) => l.collaborator_name))].sort(),
    [safeLogs]
  );

  const activities = useMemo(() => {
    const m = {};
    safeLogs.forEach((l) => {
      if (l.activity_id) m[l.activity_id] = l.activity_name;
    });
    return Object.entries(m).sort((a, b) => a[0].localeCompare(b[0]));
  }, [safeLogs]);

  const ranks = useMemo(
    () => [...new Set(safeLogs.map((l) => l.rank).filter(Boolean))].sort(),
    [safeLogs]
  );

  const engagementId = safeLogs[0]?.engagement_id || "";

  const filteredLogs = useMemo(
    () =>
      safeLogs.filter(
        (l) =>
          (selCollab === "all" || l.collaborator_name === selCollab) &&
          (selActivity === "all" || l.activity_id === selActivity) &&
          (selRank === "all" || l.rank === selRank) &&
          (!dateFrom || l.date >= dateFrom) &&
          (!dateTo || l.date <= dateTo)
      ),
    [safeLogs, selCollab, selActivity, selRank, dateFrom, dateTo]
  );

  const totalLogged = useMemo(
    () => filteredLogs.reduce((s, l) => s + l.hours_logged, 0),
    [filteredLogs]
  );

  const activityStats = useMemo(
    () =>
      activities
        .map(([id, name]) => {
          const logged = filteredLogs
            .filter((l) => l.activity_id === id)
            .reduce((s, l) => s + l.hours_logged, 0);
          const budget = budgets[id] || 0;
          const pct = budget > 0 ? (logged / budget) * 100 : 0;
          const status = budget > 0 ? getStatus(pct) : "ok";
          return {
            id,
            name,
            logged,
            budget,
            remaining: budget - logged,
            pct,
            status,
          };
        })
        .sort((a, b) => b.logged - a.logged),
    [activities, filteredLogs, budgets]
  );

  const collabStats = useMemo(() => {
    const m = {};
    filteredLogs.forEach((l) => {
      if (!m[l.collaborator_name])
        m[l.collaborator_name] = {
          name: l.collaborator_name,
          rank: l.rank,
          hours: 0,
        };
      m[l.collaborator_name].hours += l.hours_logged;
    });
    return Object.values(m).sort((a, b) => b.hours - a.hours);
  }, [filteredLogs]);

  const timeline = useMemo(() => {
    const bd = {};
    filteredLogs.forEach((l) => {
      bd[l.date] = (bd[l.date] || 0) + l.hours_logged;
    });
    let cum = 0;
    return Object.keys(bd)
      .sort()
      .map((d) => {
        cum += bd[d];
        return { x: d, y: cum };
      });
  }, [filteredLogs]);

  const projConsumedPct =
    projectBudget > 0 ? (totalLogged / projectBudget) * 100 : 0;
  const projRemaining = projectBudget - totalLogged;
  const projStatus = projectBudget > 0 ? getStatus(projConsumedPct) : "ok";

  const forecast = useMemo(() => {
    if (projectBudget <= 0 || timeline.length < 2 || projRemaining <= 0)
      return null;
    const days = Math.max(
      (new Date(timeline[timeline.length - 1].x) - new Date(timeline[0].x)) /
        86400000,
      1
    );
    const rate = totalLogged / days;
    if (!rate) return null;
    const daysLeft = Math.round(projRemaining / rate);
    const d = new Date(timeline[timeline.length - 1].x);
    d.setDate(d.getDate() + daysLeft);
    return { daysLeft, date: d.toLocaleDateString("es-AR") };
  }, [timeline, projectBudget, projRemaining, totalLogged]);

  // ── EARLY RETURN after all hooks ─────────────────────────────────────────
  if (!logs) return <UploadScreen onLoad={handleFile} error={error} />;

  const criticalActs = activityStats.filter(
    (a) => a.budget > 0 && a.status === "critical"
  );
  const warningActs = activityStats.filter(
    (a) => a.budget > 0 && a.status === "warning"
  );

  const iStyle = {
    background: C.surfaceHigh,
    border: `1px solid ${C.border}`,
    borderRadius: 8,
    color: C.text,
    padding: "7px 12px",
    fontSize: 13,
    outline: "none",
    fontFamily: "inherit",
  };
  const lStyle = {
    fontSize: 11,
    color: C.muted,
    textTransform: "uppercase",
    letterSpacing: ".05em",
    marginBottom: 4,
    display: "block",
  };

  const exportCSV = () => {
    const hdr =
      "date,collaborator_name,rank,activity_id,activity_name,hours_logged";
    const rows = filteredLogs.map(
      (l) =>
        `${l.date},${l.collaborator_name},${l.rank},${l.activity_id},"${l.activity_name}",${l.hours_logged}`
    );
    const blob = new Blob([[hdr, ...rows].join("\n")], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "horas.csv";
    a.click();
  };

  return (
    <div
      style={{
        background: C.bg,
        minHeight: "100vh",
        color: C.text,
        fontFamily: "sans-serif",
        paddingBottom: 60,
      }}
    >
      <style>{`
        *{box-sizing:border-box}
        ::-webkit-scrollbar{width:5px;height:5px}
        ::-webkit-scrollbar-thumb{background:${C.border};border-radius:99px}
        select option{background:#1e1e2a}
        input[type=date]::-webkit-calendar-picker-indicator{filter:invert(.5)}
        table{border-collapse:collapse;width:100%;font-size:13px}
        th{padding:11px 14px;text-align:left;font-weight:600;color:${C.muted};font-size:11px;text-transform:uppercase;letter-spacing:.05em;background:${C.surfaceHigh};border-bottom:1px solid ${C.border}}
        td{padding:11px 14px;border-bottom:1px solid ${C.border}}
      `}</style>

      {/* HEADER */}
      <div
        style={{
          background: C.surface,
          borderBottom: `1px solid ${C.border}`,
          padding: "0 24px",
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          height: 52,
          position: "sticky",
          top: 0,
          zIndex: 100,
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <div
            style={{
              width: 28,
              height: 28,
              borderRadius: 7,
              background: `linear-gradient(135deg,${C.accent},#818cf8)`,
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
              fontSize: 14,
            }}
          >
            ⏱
          </div>
          <span style={{ fontWeight: 800, fontSize: 14 }}>HoursControl</span>
          <span style={{ color: C.muted, fontSize: 12 }}>
            / {engagementId || fileName}
          </span>
        </div>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <span style={{ fontSize: 11, color: C.muted }}>
            {logs.length} registros · {collaborators.length} colaboradores
          </span>
          <button
            onClick={() => {
              setLogs(null);
              setFileName("");
              setError("");
            }}
            style={{
              background: "transparent",
              border: `1px solid ${C.border}`,
              color: C.muted,
              borderRadius: 7,
              padding: "5px 12px",
              fontSize: 12,
              cursor: "pointer",
            }}
          >
            ↑ Nuevo archivo
          </button>
          <button
            onClick={exportCSV}
            style={{
              background: C.accentDim,
              border: `1px solid ${C.accent}`,
              color: C.accent,
              borderRadius: 7,
              padding: "5px 12px",
              fontSize: 12,
              cursor: "pointer",
              fontWeight: 600,
            }}
          >
            ↓ Export CSV
          </button>
        </div>
      </div>

      <div style={{ maxWidth: 1280, margin: "0 auto", padding: "20px 24px" }}>
        {/* FILTERS */}
        <div
          style={{
            background: C.surface,
            border: `1px solid ${C.border}`,
            borderRadius: 12,
            padding: "14px 18px",
            marginBottom: 18,
            display: "flex",
            flexWrap: "wrap",
            gap: 12,
            alignItems: "flex-end",
          }}
        >
          {[
            [
              "Colaborador",
              selCollab,
              setSelCollab,
              [["all", "Todos"], ...collaborators.map((c) => [c, c])],
            ],
            [
              "Actividad",
              selActivity,
              setSelActivity,
              [
                ["all", "Todas"],
                ...activities.map(([id, n]) => [id, `${id} — ${n}`]),
              ],
            ],
            [
              "Rango",
              selRank,
              setSelRank,
              [["all", "Todos"], ...ranks.map((r) => [r, r])],
            ],
          ].map(([label, val, setter, opts]) => (
            <div
              key={label}
              style={{ display: "flex", flexDirection: "column" }}
            >
              <label style={lStyle}>{label}</label>
              <select
                value={val}
                onChange={(e) => setter(e.target.value)}
                style={iStyle}
              >
                {opts.map(([v, l]) => (
                  <option key={v} value={v}>
                    {l}
                  </option>
                ))}
              </select>
            </div>
          ))}
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lStyle}>Desde</label>
            <input
              type="date"
              value={dateFrom}
              onChange={(e) => setDateFrom(e.target.value)}
              style={iStyle}
            />
          </div>
          <div style={{ display: "flex", flexDirection: "column" }}>
            <label style={lStyle}>Hasta</label>
            <input
              type="date"
              value={dateTo}
              onChange={(e) => setDateTo(e.target.value)}
              style={iStyle}
            />
          </div>
          <button
            onClick={() => {
              setSelCollab("all");
              setSelActivity("all");
              setSelRank("all");
              setDateFrom("");
              setDateTo("");
            }}
            style={{
              background: "transparent",
              border: `1px solid ${C.border}`,
              color: C.muted,
              borderRadius: 7,
              padding: "7px 14px",
              fontSize: 12,
              cursor: "pointer",
            }}
          >
            Limpiar
          </button>
          <div style={{ marginLeft: "auto" }}>
            <button
              onClick={() => setShowAddLog(true)}
              style={{
                background: C.accent,
                border: "none",
                color: "#fff",
                borderRadius: 8,
                padding: "8px 16px",
                fontSize: 13,
                cursor: "pointer",
                fontWeight: 700,
              }}
            >
              + Cargar horas
            </button>
          </div>
        </div>

        {/* BANNER presupuesto */}
        {projectBudget === 0 && (
          <div
            style={{
              background: "rgba(99,102,241,.1)",
              border: "1px solid rgba(99,102,241,.3)",
              borderRadius: 10,
              padding: "12px 18px",
              marginBottom: 18,
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: 10,
            }}
          >
            <span style={{ fontSize: 13, color: C.text }}>
              💡 Configurá el <b>presupuesto total</b> para ver % consumido,
              alertas y forecast.
            </span>
            <button
              onClick={() => {
                setProjBudgetInput("");
                setEditProjBudget(true);
              }}
              style={{
                background: C.accent,
                border: "none",
                color: "#fff",
                borderRadius: 7,
                padding: "6px 16px",
                fontSize: 12,
                cursor: "pointer",
                fontWeight: 700,
              }}
            >
              Configurar presupuesto
            </button>
          </div>
        )}

        {/* TABS */}
        <div
          style={{
            display: "flex",
            gap: 2,
            marginBottom: 18,
            borderBottom: `1px solid ${C.border}`,
          }}
        >
          {[
            ["overview", "Resumen"],
            ["activities", "Por Actividad"],
            ["collaborators", "Por Colaborador"],
            ["charts", "Gráficos"],
            ["alerts", "Alertas"],
          ].map(([id, lbl]) => (
            <button
              key={id}
              onClick={() => setActiveTab(id)}
              style={{
                background: "transparent",
                border: "none",
                cursor: "pointer",
                color: activeTab === id ? C.accent : C.muted,
                borderBottom:
                  activeTab === id
                    ? `2px solid ${C.accent}`
                    : "2px solid transparent",
                padding: "8px 16px",
                fontSize: 13,
                fontWeight: activeTab === id ? 700 : 400,
                marginBottom: -1,
              }}
            >
              {lbl}
              {id === "alerts" &&
                criticalActs.length + warningActs.length > 0 && (
                  <span
                    style={{
                      marginLeft: 6,
                      background: criticalActs.length ? C.critDim : C.warnDim,
                      color: criticalActs.length ? C.critical : C.warning,
                      borderRadius: 99,
                      padding: "1px 7px",
                      fontSize: 10,
                      fontWeight: 800,
                    }}
                  >
                    {criticalActs.length + warningActs.length}
                  </span>
                )}
            </button>
          ))}
        </div>

        {/* OVERVIEW */}
        {activeTab === "overview" && (
          <div>
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))",
                gap: 12,
                marginBottom: 18,
              }}
            >
              <KpiCard
                label="Horas Cargadas"
                value={`${fmt(totalLogged)}h`}
                icon="⏱"
                color={C.accent}
                sub={`${filteredLogs.length} registros`}
              />
              <KpiCard
                label="Colaboradores"
                value={collabStats.length}
                icon="👥"
                color={C.text}
                sub="activos"
              />
              <KpiCard
                label="Actividades"
                value={activityStats.length}
                icon="📋"
                color={C.text}
                sub="distintas"
              />
              {projectBudget > 0 ? (
                <>
                  <KpiCard
                    label="Presupuesto Total"
                    value={`${fmt(projectBudget)}h`}
                    icon="📦"
                    color={C.muted}
                    sub="click para editar"
                    onClick={() => {
                      setProjBudgetInput(projectBudget);
                      setEditProjBudget(true);
                    }}
                  />
                  <KpiCard
                    label="Horas Restantes"
                    value={`${fmt(Math.abs(projRemaining))}h`}
                    icon="🕐"
                    color={
                      projRemaining < 0
                        ? C.critical
                        : projRemaining < projectBudget * 0.2
                        ? C.warning
                        : C.ok
                    }
                    sub={projRemaining < 0 ? "EXCEDIDO" : "disponibles"}
                  />
                  <KpiCard
                    label="% Consumido"
                    value={`${projConsumedPct.toFixed(1)}%`}
                    icon="📊"
                    color={statusColors[projStatus]}
                    sub={
                      {
                        ok: "En control",
                        warning: "Atención",
                        critical: "Excedido",
                      }[projStatus]
                    }
                  />
                  {forecast && (
                    <KpiCard
                      label="Forecast"
                      value={forecast.date}
                      icon="🔮"
                      color={C.warning}
                      sub={`~${forecast.daysLeft} días`}
                    />
                  )}
                </>
              ) : (
                <KpiCard
                  label="Presupuesto Total"
                  value="—"
                  icon="📦"
                  color={C.muted}
                  sub="click para configurar"
                  onClick={() => {
                    setProjBudgetInput("");
                    setEditProjBudget(true);
                  }}
                />
              )}
            </div>
            {projectBudget > 0 && (
              <div
                style={{
                  background: C.surface,
                  border: `1px solid ${C.border}`,
                  borderRadius: 12,
                  padding: "18px 20px",
                  marginBottom: 18,
                }}
              >
                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    marginBottom: 10,
                  }}
                >
                  <span style={{ fontWeight: 700, fontSize: 14 }}>
                    Progreso — {engagementId}
                  </span>
                  <span
                    style={{
                      fontWeight: 800,
                      fontFamily: "monospace",
                      color: statusColors[projStatus],
                    }}
                  >
                    {projConsumedPct.toFixed(1)}%
                  </span>
                </div>
                <ProgressBar pct={projConsumedPct} height={12} />
                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    marginTop: 6,
                    fontSize: 11,
                    color: C.muted,
                  }}
                >
                  <span>0h</span>
                  <span style={{ color: C.warning }}>
                    ⚠ 80% = {fmt(projectBudget * 0.8)}h
                  </span>
                  <span>{fmt(projectBudget)}h</span>
                </div>
              </div>
            )}
            {timeline.length > 1 && (
              <div
                style={{
                  background: C.surface,
                  border: `1px solid ${C.border}`,
                  borderRadius: 12,
                  padding: "18px 20px",
                }}
              >
                <div
                  style={{ fontWeight: 700, fontSize: 14, marginBottom: 10 }}
                >
                  Evolución acumulada de horas
                </div>
                <Sparkline points={timeline} color={C.accent} height={80} />
                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    marginTop: 4,
                    fontSize: 11,
                    color: C.muted,
                  }}
                >
                  <span>{timeline[0]?.x}</span>
                  <span style={{ color: C.accent, fontWeight: 700 }}>
                    {fmt(timeline[timeline.length - 1]?.y)}h acumuladas
                  </span>
                  <span>{timeline[timeline.length - 1]?.x}</span>
                </div>
              </div>
            )}
          </div>
        )}

        {/* POR ACTIVIDAD */}
        {activeTab === "activities" && (
          <div
            style={{
              background: C.surface,
              border: `1px solid ${C.border}`,
              borderRadius: 12,
              overflow: "hidden",
            }}
          >
            <div
              style={{
                padding: "13px 18px",
                borderBottom: `1px solid ${C.border}`,
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
              }}
            >
              <span style={{ fontWeight: 700, fontSize: 14 }}>
                Estado por Activity Code
              </span>
              <span style={{ fontSize: 11, color: C.muted }}>
                ✎ para configurar presupuesto por actividad
              </span>
            </div>
            <table>
              <thead>
                <tr>
                  <th>Activity Code</th>
                  <th>Descripción</th>
                  <th>Horas Cargadas</th>
                  <th>Presupuesto</th>
                  <th>Restante</th>
                  <th>% Consumido</th>
                  <th>Estado</th>
                </tr>
              </thead>
              <tbody>
                {activityStats.map((a) => (
                  <tr
                    key={a.id}
                    style={{
                      background:
                        a.budget > 0 && a.status !== "ok"
                          ? statusDim[a.status]
                          : "transparent",
                    }}
                  >
                    <td>
                      <span
                        style={{
                          fontFamily: "monospace",
                          fontSize: 11,
                          color: C.accent,
                          background: C.accentDim,
                          padding: "2px 6px",
                          borderRadius: 5,
                        }}
                      >
                        {a.id}
                      </span>
                    </td>
                    <td
                      style={{
                        maxWidth: 220,
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}
                    >
                      {a.name}
                    </td>
                    <td style={{ fontFamily: "monospace", fontWeight: 700 }}>
                      {fmt(a.logged)}h
                    </td>
                    <td>
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 6,
                        }}
                      >
                        <span
                          style={{
                            fontFamily: "monospace",
                            color: a.budget > 0 ? C.text : C.muted,
                          }}
                        >
                          {a.budget > 0 ? `${fmt(a.budget)}h` : "—"}
                        </span>
                        <button
                          onClick={() => {
                            setEditActBudget({ id: a.id, name: a.name });
                            setActBudgetInput(a.budget || "");
                          }}
                          style={{
                            background: "transparent",
                            border: "none",
                            color: C.muted,
                            cursor: "pointer",
                            fontSize: 13,
                            padding: 0,
                          }}
                        >
                          ✎
                        </button>
                      </div>
                    </td>
                    <td
                      style={{
                        fontFamily: "monospace",
                        color:
                          a.budget > 0
                            ? a.remaining < 0
                              ? C.critical
                              : C.ok
                            : C.muted,
                      }}
                    >
                      {a.budget > 0
                        ? `${a.remaining < 0 ? "+" : ""}${fmt(
                            Math.abs(a.remaining)
                          )}h`
                        : "—"}
                    </td>
                    <td style={{ minWidth: 130 }}>
                      {a.budget > 0 ? (
                        <div
                          style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 8,
                          }}
                        >
                          <div style={{ flex: 1 }}>
                            <ProgressBar pct={a.pct} />
                          </div>
                          <span
                            style={{
                              fontSize: 11,
                              fontFamily: "monospace",
                              minWidth: 36,
                              color: statusColors[a.status],
                            }}
                          >
                            {a.pct.toFixed(0)}%
                          </span>
                        </div>
                      ) : (
                        <span style={{ fontSize: 11, color: C.muted }}>
                          Sin presupuesto
                        </span>
                      )}
                    </td>
                    <td>
                      {a.budget > 0 ? (
                        <Badge status={a.status} />
                      ) : (
                        <span style={{ fontSize: 11, color: C.muted }}>—</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr style={{ background: C.surfaceHigh }}>
                  <td colSpan={2} style={{ fontWeight: 700 }}>
                    TOTAL
                  </td>
                  <td style={{ fontFamily: "monospace", fontWeight: 700 }}>
                    {fmt(totalLogged)}h
                  </td>
                  <td style={{ fontFamily: "monospace", color: C.muted }}>
                    {projectBudget > 0 ? `${fmt(projectBudget)}h` : "—"}
                  </td>
                  <td
                    style={{
                      fontFamily: "monospace",
                      color: projRemaining < 0 ? C.critical : C.ok,
                    }}
                  >
                    {projectBudget > 0 ? `${fmt(projRemaining)}h` : "—"}
                  </td>
                  <td colSpan={2}>
                    {projectBudget > 0 && (
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 8,
                        }}
                      >
                        <div style={{ maxWidth: 100, flex: 1 }}>
                          <ProgressBar pct={projConsumedPct} />
                        </div>
                        <span
                          style={{
                            fontSize: 11,
                            fontFamily: "monospace",
                            color: statusColors[projStatus],
                          }}
                        >
                          {projConsumedPct.toFixed(0)}%
                        </span>
                      </div>
                    )}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        {/* POR COLABORADOR */}
        {activeTab === "collaborators" && (
          <div
            style={{
              background: C.surface,
              border: `1px solid ${C.border}`,
              borderRadius: 12,
              overflow: "hidden",
            }}
          >
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Colaborador</th>
                  <th>Rango</th>
                  <th>Horas Cargadas</th>
                  <th>% del Total</th>
                  <th style={{ minWidth: 160 }}>Distribución</th>
                </tr>
              </thead>
              <tbody>
                {collabStats.map((c, i) => {
                  const pct =
                    totalLogged > 0 ? (c.hours / totalLogged) * 100 : 0;
                  return (
                    <tr key={c.name}>
                      <td
                        style={{
                          color: C.muted,
                          fontFamily: "monospace",
                          width: 36,
                        }}
                      >
                        #{i + 1}
                      </td>
                      <td style={{ fontWeight: 600 }}>{c.name}</td>
                      <td>
                        <span
                          style={{
                            fontSize: 11,
                            color: C.muted,
                            background: C.surfaceHigh,
                            padding: "2px 8px",
                            borderRadius: 99,
                          }}
                        >
                          {c.rank || "—"}
                        </span>
                      </td>
                      <td
                        style={{
                          fontFamily: "monospace",
                          fontWeight: 700,
                          color: C.accent,
                        }}
                      >
                        {fmt(c.hours)}h
                      </td>
                      <td style={{ fontFamily: "monospace", color: C.muted }}>
                        {pct.toFixed(1)}%
                      </td>
                      <td>
                        <div
                          style={{
                            background: C.border,
                            borderRadius: 99,
                            height: 7,
                          }}
                        >
                          <div
                            style={{
                              height: "100%",
                              width: `${pct}%`,
                              background: C.accent,
                              borderRadius: 99,
                              transition: "width .4s",
                            }}
                          />
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* GRAFICOS */}
        {activeTab === "charts" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
            <div
              style={{
                background: C.surface,
                border: `1px solid ${C.border}`,
                borderRadius: 12,
                padding: "20px 22px",
              }}
            >
              <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 18 }}>
                Horas por Activity Code
              </div>
              {(() => {
                const max = Math.max(
                  ...activityStats.map((a) => Math.max(a.logged, a.budget)),
                  1
                );
                return activityStats.map((a) => (
                  <div
                    key={a.id}
                    style={{
                      display: "grid",
                      gridTemplateColumns: "80px 1fr 60px",
                      gap: 10,
                      alignItems: "center",
                      marginBottom: 10,
                    }}
                  >
                    <span
                      style={{
                        fontSize: 10,
                        color: C.muted,
                        textAlign: "right",
                        fontFamily: "monospace",
                      }}
                    >
                      {a.id}
                    </span>
                    <div style={{ position: "relative", height: 18 }}>
                      {a.budget > 0 && (
                        <div
                          style={{
                            position: "absolute",
                            left: 0,
                            top: "50%",
                            transform: "translateY(-50%)",
                            width: `${(a.budget / max) * 100}%`,
                            height: 5,
                            background: "rgba(255,255,255,.07)",
                            borderRadius: 99,
                          }}
                        />
                      )}
                      <div
                        style={{
                          position: "absolute",
                          left: 0,
                          top: "50%",
                          transform: "translateY(-50%)",
                          width: `${
                            (Math.min(
                              a.logged,
                              a.budget > 0 ? a.budget : a.logged
                            ) /
                              max) *
                            100
                          }%`,
                          height: 10,
                          background:
                            a.budget > 0 ? statusColors[a.status] : C.accent,
                          borderRadius: 99,
                        }}
                      />
                    </div>
                    <span
                      style={{
                        fontSize: 11,
                        fontFamily: "monospace",
                        textAlign: "right",
                      }}
                    >
                      {fmt(a.logged)}h
                    </span>
                  </div>
                ));
              })()}
            </div>
            <div
              style={{
                background: C.surface,
                border: `1px solid ${C.border}`,
                borderRadius: 12,
                padding: "20px 22px",
              }}
            >
              <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 18 }}>
                Ranking de colaboradores
              </div>
              {(() => {
                const max = Math.max(...collabStats.map((c) => c.hours), 1);
                return collabStats.slice(0, 15).map((c, i) => (
                  <div
                    key={c.name}
                    style={{
                      display: "grid",
                      gridTemplateColumns: "22px 160px 1fr 55px",
                      gap: 10,
                      alignItems: "center",
                      marginBottom: 9,
                    }}
                  >
                    <span
                      style={{
                        color: C.muted,
                        fontSize: 11,
                        textAlign: "center",
                      }}
                    >
                      #{i + 1}
                    </span>
                    <span
                      style={{
                        fontSize: 12,
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}
                    >
                      {c.name}
                    </span>
                    <div
                      style={{
                        background: C.border,
                        borderRadius: 99,
                        height: 8,
                      }}
                    >
                      <div
                        style={{
                          height: "100%",
                          width: `${(c.hours / max) * 100}%`,
                          background: C.accent,
                          borderRadius: 99,
                        }}
                      />
                    </div>
                    <span
                      style={{
                        fontSize: 11,
                        fontFamily: "monospace",
                        textAlign: "right",
                        color: C.accent,
                      }}
                    >
                      {fmt(c.hours)}h
                    </span>
                  </div>
                ));
              })()}
            </div>
            {timeline.length > 1 && (
              <div
                style={{
                  background: C.surface,
                  border: `1px solid ${C.border}`,
                  borderRadius: 12,
                  padding: "20px 22px",
                }}
              >
                <div
                  style={{ fontWeight: 700, fontSize: 14, marginBottom: 10 }}
                >
                  Acumulado de horas en el tiempo
                </div>
                <Sparkline points={timeline} color={C.accent} height={90} />
                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    marginTop: 6,
                    fontSize: 11,
                    color: C.muted,
                  }}
                >
                  <span>{timeline[0]?.x}</span>
                  <span style={{ color: C.accent, fontWeight: 700 }}>
                    {fmt(timeline[timeline.length - 1]?.y)}h
                  </span>
                  <span>{timeline[timeline.length - 1]?.x}</span>
                </div>
              </div>
            )}
          </div>
        )}

        {/* ALERTAS */}
        {activeTab === "alerts" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            {projectBudget === 0 && (
              <div
                style={{
                  background: C.accentDim,
                  border: "1px solid rgba(99,102,241,.3)",
                  borderRadius: 12,
                  padding: "18px 22px",
                }}
              >
                <div
                  style={{ fontWeight: 700, color: C.accent, marginBottom: 6 }}
                >
                  ℹ Presupuesto no configurado
                </div>
                <div style={{ fontSize: 13, color: C.muted, marginBottom: 12 }}>
                  Configurá el presupuesto para ver alertas de consumo.
                </div>
                <button
                  onClick={() => {
                    setProjBudgetInput("");
                    setEditProjBudget(true);
                  }}
                  style={{
                    background: C.accent,
                    border: "none",
                    color: "#fff",
                    borderRadius: 8,
                    padding: "8px 18px",
                    cursor: "pointer",
                    fontWeight: 700,
                    fontSize: 13,
                  }}
                >
                  Configurar ahora
                </button>
              </div>
            )}
            {criticalActs.length > 0 && (
              <div
                style={{
                  background: C.critDim,
                  border: "1px solid rgba(239,68,68,.3)",
                  borderRadius: 12,
                  padding: "18px 22px",
                }}
              >
                <div
                  style={{
                    fontWeight: 700,
                    color: C.critical,
                    marginBottom: 12,
                  }}
                >
                  🚨 {criticalActs.length} Actividad
                  {criticalActs.length > 1 ? "es" : ""} excedida
                  {criticalActs.length > 1 ? "s" : ""}
                </div>
                {criticalActs.map((a) => (
                  <div
                    key={a.id}
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      padding: "9px 0",
                      borderBottom: "1px solid rgba(239,68,68,.1)",
                    }}
                  >
                    <div>
                      <span
                        style={{
                          fontFamily: "monospace",
                          fontSize: 11,
                          color: C.critical,
                        }}
                      >
                        {a.id}
                      </span>
                      <span
                        style={{ color: C.text, fontSize: 13, marginLeft: 10 }}
                      >
                        {a.name}
                      </span>
                    </div>
                    <span
                      style={{
                        fontSize: 13,
                        fontFamily: "monospace",
                        color: C.critical,
                      }}
                    >
                      +{fmt(Math.abs(a.remaining))}h ({a.pct.toFixed(1)}%)
                    </span>
                  </div>
                ))}
              </div>
            )}
            {warningActs.length > 0 && (
              <div
                style={{
                  background: C.warnDim,
                  border: "1px solid rgba(245,158,11,.3)",
                  borderRadius: 12,
                  padding: "18px 22px",
                }}
              >
                <div
                  style={{
                    fontWeight: 700,
                    color: C.warning,
                    marginBottom: 12,
                  }}
                >
                  ⚠️ {warningActs.length} Actividad
                  {warningActs.length > 1 ? "es" : ""} próxima
                  {warningActs.length > 1 ? "s" : ""} a agotarse
                </div>
                {warningActs.map((a) => (
                  <div
                    key={a.id}
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      padding: "9px 0",
                      borderBottom: "1px solid rgba(245,158,11,.1)",
                    }}
                  >
                    <div>
                      <span
                        style={{
                          fontFamily: "monospace",
                          fontSize: 11,
                          color: C.warning,
                        }}
                      >
                        {a.id}
                      </span>
                      <span
                        style={{ color: C.text, fontSize: 13, marginLeft: 10 }}
                      >
                        {a.name}
                      </span>
                    </div>
                    <span
                      style={{
                        fontSize: 13,
                        fontFamily: "monospace",
                        color: C.warning,
                      }}
                    >
                      {fmt(a.remaining)}h ({a.pct.toFixed(1)}%)
                    </span>
                  </div>
                ))}
              </div>
            )}
            {projectBudget > 0 && (
              <div
                style={{
                  background: statusDim[projStatus],
                  border: `1px solid ${statusColors[projStatus]}44`,
                  borderRadius: 12,
                  padding: "18px 22px",
                }}
              >
                <div
                  style={{
                    fontWeight: 700,
                    color: statusColors[projStatus],
                    marginBottom: 8,
                  }}
                >
                  Estado general del Engagement
                </div>
                <div style={{ fontSize: 13, color: C.text }}>
                  <b>{engagementId}</b>: {projConsumedPct.toFixed(1)}% consumido
                  — {fmt(Math.abs(projRemaining))}h{" "}
                  {projRemaining < 0 ? "excedidas" : "restantes"}
                </div>
                {forecast && (
                  <div style={{ fontSize: 12, color: C.muted, marginTop: 6 }}>
                    Al ritmo actual se agota el <b>{forecast.date}</b> (~
                    {forecast.daysLeft} días)
                  </div>
                )}
              </div>
            )}
            {criticalActs.length === 0 &&
              warningActs.length === 0 &&
              projectBudget > 0 &&
              projStatus === "ok" && (
                <div
                  style={{
                    background: C.okDim,
                    border: "1px solid rgba(34,197,94,.3)",
                    borderRadius: 12,
                    padding: 32,
                    textAlign: "center",
                  }}
                >
                  <div style={{ fontSize: 36 }}>✅</div>
                  <div style={{ fontWeight: 700, color: C.ok, marginTop: 8 }}>
                    Todo en orden
                  </div>
                  <div style={{ color: C.muted, fontSize: 13, marginTop: 4 }}>
                    No hay alertas activas
                  </div>
                </div>
              )}
          </div>
        )}
      </div>

      {/* MODAL presupuesto proyecto */}
      {editProjBudget && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "rgba(0,0,0,.75)",
            zIndex: 200,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
          }}
        >
          <div
            style={{
              background: C.surface,
              border: `1px solid ${C.border}`,
              borderRadius: 16,
              padding: 28,
              width: 360,
            }}
          >
            <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 16 }}>
              Presupuesto total del proyecto
            </div>
            <label style={lStyle}>Horas presupuestadas</label>
            <input
              type="number"
              min={0}
              value={projBudgetInput}
              onChange={(e) => setProjBudgetInput(e.target.value)}
              style={{ ...iStyle, width: "100%", marginBottom: 18 }}
              autoFocus
            />
            <div
              style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}
            >
              <button
                onClick={() => setEditProjBudget(false)}
                style={{
                  background: "transparent",
                  border: `1px solid ${C.border}`,
                  color: C.muted,
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                }}
              >
                Cancelar
              </button>
              <button
                onClick={() => {
                  setProjectBudget(Number(projBudgetInput));
                  setEditProjBudget(false);
                }}
                style={{
                  background: C.accent,
                  border: "none",
                  color: "#fff",
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                  fontWeight: 700,
                }}
              >
                Guardar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL presupuesto actividad */}
      {editActBudget && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "rgba(0,0,0,.75)",
            zIndex: 200,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
          }}
        >
          <div
            style={{
              background: C.surface,
              border: `1px solid ${C.border}`,
              borderRadius: 16,
              padding: 28,
              width: 380,
            }}
          >
            <div style={{ fontWeight: 700, fontSize: 15, marginBottom: 4 }}>
              Presupuesto — {editActBudget.id}
            </div>
            <div style={{ fontSize: 12, color: C.muted, marginBottom: 16 }}>
              {editActBudget.name}
            </div>
            <label style={lStyle}>Horas presupuestadas</label>
            <input
              type="number"
              min={0}
              value={actBudgetInput}
              onChange={(e) => setActBudgetInput(e.target.value)}
              style={{ ...iStyle, width: "100%", marginBottom: 18 }}
              autoFocus
            />
            <div
              style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}
            >
              <button
                onClick={() => setEditActBudget(null)}
                style={{
                  background: "transparent",
                  border: `1px solid ${C.border}`,
                  color: C.muted,
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                }}
              >
                Cancelar
              </button>
              <button
                onClick={() => {
                  setBudgets((p) => ({
                    ...p,
                    [editActBudget.id]: Number(actBudgetInput),
                  }));
                  setEditActBudget(null);
                }}
                style={{
                  background: C.accent,
                  border: "none",
                  color: "#fff",
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                  fontWeight: 700,
                }}
              >
                Guardar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL cargar horas */}
      {showAddLog && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "rgba(0,0,0,.75)",
            zIndex: 200,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
          }}
        >
          <div
            style={{
              background: C.surface,
              border: `1px solid ${C.border}`,
              borderRadius: 16,
              padding: 28,
              width: 400,
            }}
          >
            <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 18 }}>
              Cargar horas manualmente
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div>
                <label style={lStyle}>Fecha</label>
                <input
                  type="date"
                  value={newLog.date}
                  onChange={(e) =>
                    setNewLog((p) => ({ ...p, date: e.target.value }))
                  }
                  style={{ ...iStyle, width: "100%" }}
                />
              </div>
              <div>
                <label style={lStyle}>Colaborador</label>
                <input
                  type="text"
                  placeholder="Nombre completo"
                  value={newLog.collaborator_name}
                  onChange={(e) =>
                    setNewLog((p) => ({
                      ...p,
                      collaborator_name: e.target.value,
                    }))
                  }
                  style={{ ...iStyle, width: "100%" }}
                />
              </div>
              <div>
                <label style={lStyle}>Activity Code</label>
                <select
                  value={newLog.activity_id}
                  onChange={(e) => {
                    const f = activities.find(([id]) => id === e.target.value);
                    setNewLog((p) => ({
                      ...p,
                      activity_id: e.target.value,
                      activity_name: f ? f[1] : "",
                    }));
                  }}
                  style={{ ...iStyle, width: "100%" }}
                >
                  <option value="">Seleccionar...</option>
                  {activities.map(([id, name]) => (
                    <option key={id} value={id}>
                      {id} — {name}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label style={lStyle}>Horas</label>
                <input
                  type="number"
                  min={0.5}
                  step={0.5}
                  value={newLog.hours_logged}
                  onChange={(e) =>
                    setNewLog((p) => ({ ...p, hours_logged: e.target.value }))
                  }
                  style={{ ...iStyle, width: "100%" }}
                />
              </div>
            </div>
            <div
              style={{
                display: "flex",
                gap: 10,
                marginTop: 18,
                justifyContent: "flex-end",
              }}
            >
              <button
                onClick={() => setShowAddLog(false)}
                style={{
                  background: "transparent",
                  border: `1px solid ${C.border}`,
                  color: C.muted,
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                }}
              >
                Cancelar
              </button>
              <button
                onClick={() => {
                  if (
                    !newLog.date ||
                    !newLog.collaborator_name ||
                    !newLog.activity_id ||
                    !newLog.hours_logged
                  )
                    return alert("Completá todos los campos");
                  setLogs((p) => [
                    ...p,
                    {
                      ...newLog,
                      engagement_id: engagementId,
                      hours_logged: Number(newLog.hours_logged),
                    },
                  ]);
                  setShowAddLog(false);
                  setNewLog({
                    date: "",
                    collaborator_name: "",
                    activity_id: "",
                    activity_name: "",
                    hours_logged: "",
                    rank: "",
                  });
                }}
                style={{
                  background: C.accent,
                  border: "none",
                  color: "#fff",
                  borderRadius: 8,
                  padding: "8px 18px",
                  cursor: "pointer",
                  fontWeight: 700,
                }}
              >
                Guardar
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
