import { useState, useCallback, useMemo } from "react";
import * as XLSX from "xlsx";
import {
    BarChart, Bar, LineChart, Line, PieChart, Pie, Cell,
    XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Legend
} from "recharts";

const PALETTE = {
    bg: "#0a0a0f",
    surface: "#13131a",
    card: "#1a1a24",
    border: "#2a2a3a",
    accent: "#f0c040",
    accentSoft: "#f0c04022",
    text: "#e8e8f0",
    muted: "#6b6b8a",
    red: "#ff4f6a",
    green: "#3dffa0",
    blue: "#4f9eff",
    purple: "#b47fff",
};

const CHART_COLORS = ["#f0c040", "#3dffa0", "#4f9eff", "#ff4f6a", "#b47fff", "#ff8c4f", "#4fffec", "#ff4fb4"];

const STYLE = `
  @import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;700;800&family=DM+Mono:wght@400;500&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    background: ${PALETTE.bg};
    color: ${PALETTE.text};
    font-family: 'Syne', sans-serif;
    min-height: 100vh;
  }

  .app {
    min-height: 100vh;
    background: ${PALETTE.bg};
    background-image:
      radial-gradient(ellipse 80% 50% at 50% -20%, rgba(240,192,64,0.07) 0%, transparent 60%),
      radial-gradient(ellipse 40% 30% at 80% 80%, rgba(79,158,255,0.05) 0%, transparent 50%);
  }

  .header {
    padding: 32px 40px 0;
    display: flex;
    align-items: center;
    justify-content: space-between;
  }

  .logo { display: flex; align-items: baseline; gap: 10px; }
  .logo-title {
    font-size: 26px; font-weight: 800; letter-spacing: -1px; color: ${PALETTE.text};
  }
  .logo-badge {
    background: ${PALETTE.accent};
    color: ${PALETTE.bg};
    font-size: 10px;
    font-weight: 700;
    padding: 2px 8px;
    border-radius: 20px;
    letter-spacing: 1px;
    text-transform: uppercase;
    font-family: 'DM Mono', monospace;
  }

  .main { padding: 32px 40px 80px; max-width: 1400px; margin: 0 auto; }

  /* UPLOAD ZONE */
  .upload-zone {
    border: 2px dashed ${PALETTE.border};
    border-radius: 20px;
    padding: 64px 40px;
    text-align: center;
    cursor: pointer;
    transition: all 0.25s;
    background: ${PALETTE.surface};
    position: relative;
    overflow: hidden;
  }
  .upload-zone::before {
    content: '';
    position: absolute; inset: 0;
    background: radial-gradient(ellipse at center, rgba(240,192,64,0.04) 0%, transparent 70%);
    pointer-events: none;
  }
  .upload-zone:hover, .upload-zone.drag {
    border-color: ${PALETTE.accent};
    background: ${PALETTE.card};
    transform: translateY(-2px);
    box-shadow: 0 20px 60px rgba(240,192,64,0.1);
  }
  .upload-icon { font-size: 52px; margin-bottom: 16px; }
  .upload-title { font-size: 22px; font-weight: 700; color: ${PALETTE.text}; margin-bottom: 8px; }
  .upload-sub { color: ${PALETTE.muted}; font-size: 14px; font-family: 'DM Mono', monospace; }
  .upload-btn {
    display: inline-block;
    margin-top: 20px;
    padding: 12px 32px;
    background: ${PALETTE.accent};
    color: ${PALETTE.bg};
    font-weight: 700;
    font-size: 14px;
    border-radius: 40px;
    font-family: 'Syne', sans-serif;
    letter-spacing: 0.5px;
    cursor: pointer;
    transition: all 0.2s;
    border: none;
  }
  .upload-btn:hover { transform: scale(1.05); box-shadow: 0 0 30px rgba(240,192,64,0.4); }

  .sample-hint {
    margin-top: 12px;
    font-size: 12px;
    color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace;
  }
  .sample-hint button {
    background: none;
    border: none;
    color: ${PALETTE.accent};
    cursor: pointer;
    font-family: 'DM Mono', monospace;
    font-size: 12px;
    text-decoration: underline;
  }

  /* STATS GRID */
  .stats-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin-bottom: 28px;
  }
  .stat-card {
    background: ${PALETTE.card};
    border: 1px solid ${PALETTE.border};
    border-radius: 16px;
    padding: 24px;
    position: relative;
    overflow: hidden;
    transition: transform 0.2s, box-shadow 0.2s;
  }
  .stat-card:hover { transform: translateY(-3px); box-shadow: 0 12px 40px rgba(0,0,0,0.3); }
  .stat-card::after {
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 2px;
  }
  .stat-card.yellow::after { background: ${PALETTE.accent}; }
  .stat-card.red::after { background: ${PALETTE.red}; }
  .stat-card.green::after { background: ${PALETTE.green}; }
  .stat-card.blue::after { background: ${PALETTE.blue}; }

  .stat-label {
    font-size: 11px; font-weight: 700; letter-spacing: 1.5px;
    text-transform: uppercase; color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace; margin-bottom: 10px;
  }
  .stat-value { font-size: 32px; font-weight: 800; letter-spacing: -1px; }
  .stat-value.yellow { color: ${PALETTE.accent}; }
  .stat-value.red { color: ${PALETTE.red}; }
  .stat-value.green { color: ${PALETTE.green}; }
  .stat-value.blue { color: ${PALETTE.blue}; }
  .stat-sub { font-size: 12px; color: ${PALETTE.muted}; margin-top: 6px; font-family: 'DM Mono', monospace; }

  /* CHARTS GRID */
  .charts-grid { display: grid; grid-template-columns: 1.3fr 1fr; gap: 20px; margin-bottom: 20px; }
  .charts-row { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 20px; }
  .chart-card {
    background: ${PALETTE.card};
    border: 1px solid ${PALETTE.border};
    border-radius: 16px;
    padding: 24px;
  }
  .chart-title {
    font-size: 13px; font-weight: 700; letter-spacing: 1px;
    text-transform: uppercase; color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace; margin-bottom: 20px;
  }

  /* INSIGHTS */
  .insights-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-bottom: 28px; }
  .insight-card {
    background: ${PALETTE.card};
    border: 1px solid ${PALETTE.border};
    border-radius: 14px;
    padding: 20px;
    display: flex; gap: 14px; align-items: flex-start;
  }
  .insight-icon { font-size: 28px; flex-shrink: 0; }
  .insight-text h4 { font-size: 13px; font-weight: 700; color: ${PALETTE.text}; margin-bottom: 4px; }
  .insight-text p { font-size: 12px; color: ${PALETTE.muted}; line-height: 1.5; font-family: 'DM Mono', monospace; }
  .insight-highlight { color: ${PALETTE.accent}; }

  /* TABLE */
  .table-card {
    background: ${PALETTE.card};
    border: 1px solid ${PALETTE.border};
    border-radius: 16px;
    overflow: hidden;
  }
  .table-header {
    padding: 20px 24px;
    display: flex; align-items: center; justify-content: space-between;
    border-bottom: 1px solid ${PALETTE.border};
  }
  .table-title {
    font-size: 13px; font-weight: 700; letter-spacing: 1px;
    text-transform: uppercase; color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace;
  }
  .table-search {
    background: ${PALETTE.surface};
    border: 1px solid ${PALETTE.border};
    color: ${PALETTE.text};
    padding: 8px 16px;
    border-radius: 40px;
    font-size: 13px;
    font-family: 'DM Mono', monospace;
    outline: none;
    width: 200px;
    transition: border-color 0.2s;
  }
  .table-search:focus { border-color: ${PALETTE.accent}; }
  .table-search::placeholder { color: ${PALETTE.muted}; }

  table { width: 100%; border-collapse: collapse; }
  thead th {
    text-align: left; padding: 14px 24px;
    font-size: 11px; font-weight: 700; letter-spacing: 1px;
    text-transform: uppercase; color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace;
    background: ${PALETTE.surface};
  }
  tbody tr { border-top: 1px solid ${PALETTE.border}; transition: background 0.15s; }
  tbody tr:hover { background: rgba(240,192,64,0.04); }
  tbody td { padding: 14px 24px; font-size: 14px; }
  .td-category {
    display: inline-flex; align-items: center;
    gap: 8px; padding: 4px 12px;
    border-radius: 20px; font-size: 12px; font-weight: 700;
    font-family: 'DM Mono', monospace;
  }
  .td-amount { font-family: 'DM Mono', monospace; font-weight: 500; color: ${PALETTE.red}; }
  .td-date { font-family: 'DM Mono', monospace; font-size: 13px; color: ${PALETTE.muted}; }

  .reset-btn {
    background: none;
    border: 1px solid ${PALETTE.border};
    color: ${PALETTE.muted};
    padding: 8px 20px;
    border-radius: 40px;
    font-size: 12px;
    cursor: pointer;
    font-family: 'DM Mono', monospace;
    transition: all 0.2s;
  }
  .reset-btn:hover { border-color: ${PALETTE.red}; color: ${PALETTE.red}; }

  .section-label {
    font-size: 11px; font-weight: 700; letter-spacing: 2px;
    text-transform: uppercase; color: ${PALETTE.muted};
    font-family: 'DM Mono', monospace;
    margin-bottom: 16px; display: flex; align-items: center; gap: 10px;
  }
  .section-label::after { content: ''; flex: 1; height: 1px; background: ${PALETTE.border}; }

  .pagination {
    display: flex; align-items: center; justify-content: space-between;
    padding: 16px 24px; border-top: 1px solid ${PALETTE.border};
  }
  .page-info { font-size: 12px; color: ${PALETTE.muted}; font-family: 'DM Mono', monospace; }
  .page-btns { display: flex; gap: 8px; }
  .page-btn {
    background: ${PALETTE.surface};
    border: 1px solid ${PALETTE.border};
    color: ${PALETTE.text};
    padding: 6px 14px;
    border-radius: 8px;
    font-size: 13px;
    cursor: pointer;
    transition: all 0.2s;
    font-family: 'DM Mono', monospace;
  }
  .page-btn:hover { border-color: ${PALETTE.accent}; color: ${PALETTE.accent}; }
  .page-btn:disabled { opacity: 0.3; cursor: default; }

  @media (max-width: 900px) {
    .main { padding: 20px 16px 60px; }
    .header { padding: 20px 16px 0; }
    .stats-grid { grid-template-columns: 1fr 1fr; }
    .charts-grid, .charts-row { grid-template-columns: 1fr; }
    .insights-grid { grid-template-columns: 1fr; }
  }
`;

function categoryColor(cat) {
    const map = {
        "Food": "#f0c040", "Restaurant": "#f0c040", "Groceries": "#3dffa0",
        "Transport": "#4f9eff", "Travel": "#4f9eff", "Shopping": "#b47fff",
        "Entertainment": "#ff8c4f", "Health": "#3dffa0", "Utilities": "#4fffec",
        "Rent": "#ff4f6a", "Housing": "#ff4f6a", "Education": "#ff4fb4",
        "Other": "#6b6b8a",
    };
    for (const k in map) {
        if (cat?.toLowerCase().includes(k.toLowerCase())) return map[k];
    }
    const colors = Object.values(map);
    let h = 0;
    for (let i = 0; i < (cat?.length || 0); i++) h = (h * 31 + cat.charCodeAt(i)) % colors.length;
    return colors[h];
}

function fmt(n) {
    return new Intl.NumberFormat("en-US", { style: "currency", currency: "NIS", minimumFractionDigits: 0, maximumFractionDigits: 0 }).format(n);
}

function parseDate(val) {
    if (!val) return null;
    if (val instanceof Date) return val;
    if (typeof val === "number") {
        const d = new Date(Math.round((val - 25569) * 86400 * 1000));
        return isNaN(d) ? null : d;
    }
    const d = new Date(val);
    return isNaN(d) ? null : d;
}

function generateSampleData() {
    const categories = ["Food", "Transport", "Shopping", "Entertainment", "Utilities", "Health", "Rent", "Education"];
    const descs = {
        "Food": ["Whole Foods", "Trader Joe's", "Chipotle", "Starbucks", "DoorDash"],
        "Transport": ["Uber", "Gas Station", "Metro Card", "Lyft", "Parking"],
        "Shopping": ["Amazon", "Zara", "Target", "Best Buy", "Nike"],
        "Entertainment": ["Netflix", "Spotify", "Cinema", "Concert", "Steam"],
        "Utilities": ["Electric Bill", "Water Bill", "Internet", "Phone Plan"],
        "Health": ["Gym", "CVS Pharmacy", "Doctor Visit", "Vitamins"],
        "Rent": ["Monthly Rent"],
        "Education": ["Udemy Course", "Books", "Online Subscription"],
    };
    const rows = [];
    const now = new Date();
    for (let i = 0; i < 45; i++) {
        const d = new Date(now);
        d.setDate(d.getDate() - Math.floor(Math.random() * 90));
        const cat = categories[Math.floor(Math.random() * categories.length)];
        const descList = descs[cat];
        const desc = descList[Math.floor(Math.random() * descList.length)];
        const amount = cat === "Rent" ? 1500 : Math.round(Math.random() * 200 + 5);
        rows.push({ date: d, description: desc, category: cat, amount });
    }
    return rows.sort((a, b) => b.date - a.date);
}

const PAGE_SIZE = 10;

export default function App() {
    const [data, setData] = useState(null);
    const [drag, setDrag] = useState(false);
    const [search, setSearch] = useState("");
    const [page, setPage] = useState(1);

    const processFile = useCallback((file) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const wb = XLSX.read(e.target.result, { type: "array" });
                const ws = wb.Sheets[wb.SheetNames[0]];
                const raw = XLSX.utils.sheet_to_json(ws, { header: 1 });

                if (raw.length < 2) return;

                const amtKeys = ["amount", "cost", "price", "sum", "total", "expense", "value", "charge", "debit", "סכום", "סך", "עלות", "מחיר", "חיוב"];
                const dateKeys = ["date", "time", "day", "תאריך", "יום"];
                const catKeys = ["category", "type", "cat", "קטגוריה", "סוג"];
                const descKeys = ["description", "desc", "name", "merchant", "note", "details", "memo", "reference", "תיאור", "פירוט", "הערות", "פרטים", "שם", "בית עסק","שם בית העסק"];

                const findCol = (headers, ...keys) => {
                    for (const k of keys) {
                        const i = headers.findIndex(h => h.includes(k));
                        if (i !== -1) return i;
                    }
                    return -1;
                };

                // Scan first 10 rows to find the actual header row (skip metadata rows)
                let headerRowIdx = -1;
                let headers;
                for (let r = 0; r < Math.min(raw.length, 10); r++) {
                    if (!raw[r]) continue;
                    const candidate = Array.from(raw[r], h => String(h ?? "").toLowerCase().trim());
                    if (findCol(candidate, ...amtKeys) !== -1) {
                        headers = candidate;
                        headerRowIdx = r;
                        break;
                    }
                }

                if (headerRowIdx === -1) {
                    const firstRow = Array.from(raw[0], h => String(h ?? "").toLowerCase().trim());
                    alert("Could not find an amount column. Expected: Amount, Sum, סכום, עלות, חיוב, etc.\n\nDetected columns in first row: " + firstRow.join(", "));
                    return;
                }

                const dateIdx = findCol(headers, ...dateKeys);
                const amtIdx = findCol(headers, ...amtKeys);
                const catIdx = findCol(headers, ...catKeys);
                const descIdx = findCol(headers, ...descKeys);

                const rows = [];
                for (let i = headerRowIdx + 1; i < raw.length; i++) {
                    const row = raw[i];
                    if (!row || row.every(c => c === undefined || c === null || c === "")) continue;
                    const amt = parseFloat(row[amtIdx]);
                    if (isNaN(amt)) continue;
                    rows.push({
                        date: parseDate(row[dateIdx]) || new Date(),
                        businessName: String(row[1] ?? ""),
                        description: descIdx !== -1 ? String(row[descIdx] ?? "") : "Expense",
                        category: catIdx !== -1 ? String(row[catIdx] ?? "Other") : "Other",
                        amount: Math.abs(amt),
                    });
                }
                if (rows.length > 0) { setData(rows); setPage(1); }
                else { alert("No valid rows found. Make sure your amount column contains numeric values."); }
            } catch (err) { console.error("Excel parse error:", err); alert("Could not parse file: " + err.message); }
        };
        reader.readAsArrayBuffer(file);
    }, []);

    const onDrop = useCallback((e) => {
        e.preventDefault(); setDrag(false);
        const f = e.dataTransfer.files[0];
        if (f) processFile(f);
    }, [processFile]);

    const onFileChange = useCallback((e) => {
        const f = e.target.files[0];
        if (f) processFile(f);
    }, [processFile]);

    const loadSample = () => { setData(generateSampleData()); setPage(1); };

    const insights = useMemo(() => {
        if (!data) return null;

        const total = data.reduce((s, r) => s + r.amount, 0);
        const byCategory = {};
        const byMonth = {};

        data.forEach(r => {
            byCategory[r.category] = (byCategory[r.category] || 0) + r.amount;
            const mk = r.date ? `${r.date.getFullYear()}-${String(r.date.getMonth() + 1).padStart(2, "0")}` : "Unknown";
            byMonth[mk] = (byMonth[mk] || 0) + r.amount;
        });

        const catArr = Object.entries(byCategory).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
        const monthArr = Object.entries(byMonth).sort((a, b) => a[0].localeCompare(b[0])).map(([key, value]) => {
            const [y, m] = key.split("-");
            return { name: new Date(+y, +m - 1).toLocaleString("default", { month: "short" }) + " " + y.slice(2), value };
        });

        const topCat = catArr[0];
        const avgMonthly = monthArr.length > 0 ? total / monthArr.length : total;
        const maxMonth = monthArr.reduce((a, b) => b.value > a.value ? b : a, monthArr[0] || { name: "-", value: 0 });

        const days = new Set(data.map(r => r.date?.toDateString())).size || 1;
        const avgDay = total / days;

        return { total, byCategory, catArr, monthArr, topCat, avgMonthly, maxMonth, avgDay, count: data.length };
    }, [data]);

    const filtered = useMemo(() => {
        if (!data) return [];
        const q = search.toLowerCase();
        return data.filter(r =>
            r.description?.toLowerCase().includes(q) ||
            r.category?.toLowerCase().includes(q) ||
            String(r.amount).includes(q)
        );
    }, [data, search]);

    const pageData = useMemo(() => {
        const start = (page - 1) * PAGE_SIZE;
        return filtered.slice(start, start + PAGE_SIZE);
    }, [filtered, page]);

    const totalPages = Math.ceil(filtered.length / PAGE_SIZE);

    return (
        <>
            <style>{STYLE}</style>
            <div className="app">
                <header className="header">
                    <div className="logo">
                        <span className="logo-title">ExpenseIQ</span>
                        <span className="logo-badge">Beta</span>
                    </div>
                    {data && (
                        <button className="reset-btn" onClick={() => { setData(null); setSearch(""); setPage(1); }}>
                            ← Upload New File
                        </button>
                    )}
                </header>

                <main className="main">
                    {!data ? (
                        <div
                            className={`upload-zone${drag ? " drag" : ""}`}
                            onDragOver={e => { e.preventDefault(); setDrag(true); }}
                            onDragLeave={() => setDrag(false)}
                            onDrop={onDrop}
                            onClick={() => document.getElementById("file-input").click()}
                        >
                            <div className="upload-icon">📊</div>
                            <div className="upload-title">Drop your Excel file here</div>
                            <div className="upload-sub">Supports .xlsx · .xls · Auto-detects columns</div>
                            <button className="upload-btn">Browse File</button>
                            <div className="sample-hint">
                                No file yet? <button onClick={e => { e.stopPropagation(); loadSample(); }}>load sample data</button>
                            </div>
                            <input id="file-input" type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={onFileChange} />
                        </div>
                    ) : (
                        <>
                            {/* STATS */}
                            <div className="section-label">Overview</div>
                            <div className="stats-grid">
                                <div className="stat-card yellow">
                                    <div className="stat-label">Total Spent</div>
                                    <div className="stat-value yellow">{fmt(insights.total)}</div>
                                    <div className="stat-sub">{insights.count} transactions</div>
                                </div>
                                <div className="stat-card blue">
                                    <div className="stat-label">Monthly Avg</div>
                                    <div className="stat-value blue">{fmt(insights.avgMonthly)}</div>
                                    <div className="stat-sub">per month</div>
                                </div>
                                <div className="stat-card red">
                                    <div className="stat-label">Biggest Month</div>
                                    <div className="stat-value red">{fmt(insights.maxMonth.value)}</div>
                                    <div className="stat-sub">{insights.maxMonth.name}</div>
                                </div>
                                <div className="stat-card green">
                                    <div className="stat-label">Daily Avg</div>
                                    <div className="stat-value green">{fmt(insights.avgDay)}</div>
                                    <div className="stat-sub">per day</div>
                                </div>
                            </div>

                            {/* CHARTS */}
                            <div className="section-label">Spending Breakdown</div>
                            <div className="charts-grid" style={{ marginBottom: 20 }}>
                                <div className="chart-card">
                                    <div className="chart-title">Monthly Spending</div>
                                    <ResponsiveContainer width="100%" height={220}>
                                        <BarChart data={insights.monthArr} margin={{ top: 0, right: 0, bottom: 0, left: -10 }}>
                                            <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                                            <XAxis dataKey="name" tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} />
                                            <YAxis tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} tickFormatter={v => "$" + (v >= 1000 ? (v / 1000).toFixed(0) + "k" : v)} />
                                            <Tooltip
                                                contentStyle={{ background: PALETTE.card, border: `1px solid ${PALETTE.border}`, borderRadius: 10, fontFamily: "DM Mono", fontSize: 13 }}
                                                formatter={v => [fmt(v), "Spent"]}
                                                labelStyle={{ color: PALETTE.text }}
                                            />
                                            <Bar dataKey="value" fill={PALETTE.accent} radius={[6, 6, 0, 0]} />
                                        </BarChart>
                                    </ResponsiveContainer>
                                </div>

                                <div className="chart-card">
                                    <div className="chart-title">By Category</div>
                                    <ResponsiveContainer width="100%" height={220}>
                                        <PieChart>
                                            <Pie data={insights.catArr} cx="50%" cy="50%" innerRadius={55} outerRadius={90}
                                                 paddingAngle={3} dataKey="value">
                                                {insights.catArr.map((entry, i) => (
                                                    <Cell key={i} fill={CHART_COLORS[i % CHART_COLORS.length]} />
                                                ))}
                                            </Pie>
                                            <Tooltip
                                                contentStyle={{ background: PALETTE.card, border: `1px solid ${PALETTE.border}`, borderRadius: 10, fontFamily: "DM Mono", fontSize: 13 }}
                                                formatter={v => [fmt(v)]}
                                                labelStyle={{ color: PALETTE.text }}
                                            />
                                            <Legend
                                                formatter={(value) => <span style={{ color: PALETTE.muted, fontFamily: "DM Mono", fontSize: 11 }}>{value}</span>}
                                            />
                                        </PieChart>
                                    </ResponsiveContainer>
                                </div>
                            </div>

                            <div className="charts-row" style={{ marginBottom: 20 }}>
                                <div className="chart-card">
                                    <div className="chart-title">Top Categories by Amount</div>
                                    <ResponsiveContainer width="100%" height={180}>
                                        <BarChart layout="vertical" data={insights.catArr.slice(0, 6)} margin={{ top: 0, right: 20, bottom: 0, left: 0 }}>
                                            <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} horizontal={false} />
                                            <XAxis type="number" tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} tickFormatter={v => "$" + (v >= 1000 ? (v / 1000).toFixed(0) + "k" : v)} />
                                            <YAxis type="category" dataKey="name" tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} width={80} />
                                            <Tooltip
                                                contentStyle={{ background: PALETTE.card, border: `1px solid ${PALETTE.border}`, borderRadius: 10, fontFamily: "DM Mono", fontSize: 13 }}
                                                formatter={v => [fmt(v), "Total"]}
                                            />
                                            {insights.catArr.slice(0, 6).map((entry, i) => (
                                                <Bar key={i} dataKey="value" fill={CHART_COLORS[i % CHART_COLORS.length]} radius={[0, 4, 4, 0]} />
                                            ))}
                                        </BarChart>
                                    </ResponsiveContainer>
                                </div>

                                <div className="chart-card">
                                    <div className="chart-title">Spending Trend</div>
                                    <ResponsiveContainer width="100%" height={180}>
                                        <LineChart data={insights.monthArr} margin={{ top: 0, right: 10, bottom: 0, left: -10 }}>
                                            <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                                            <XAxis dataKey="name" tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} />
                                            <YAxis tick={{ fill: PALETTE.muted, fontSize: 11, fontFamily: "DM Mono" }} tickFormatter={v => "$" + (v >= 1000 ? (v / 1000).toFixed(0) + "k" : v)} />
                                            <Tooltip
                                                contentStyle={{ background: PALETTE.card, border: `1px solid ${PALETTE.border}`, borderRadius: 10, fontFamily: "DM Mono", fontSize: 13 }}
                                                formatter={v => [fmt(v), "Spent"]}
                                            />
                                            <Line type="monotone" dataKey="value" stroke={PALETTE.blue} strokeWidth={2.5} dot={{ fill: PALETTE.blue, r: 4 }} />
                                        </LineChart>
                                    </ResponsiveContainer>
                                </div>
                            </div>

                            {/* INSIGHTS */}
                            <div className="section-label">Insights</div>
                            <div className="insights-grid" style={{ marginBottom: 28 }}>
                                <div className="insight-card">
                                    <div className="insight-icon">🔥</div>
                                    <div className="insight-text">
                                        <h4>Biggest Spender</h4>
                                        <p>You spend the most on <span className="insight-highlight">{insights.topCat?.name}</span> — totaling <span className="insight-highlight">{fmt(insights.topCat?.value)}</span>, which is {Math.round((insights.topCat?.value / insights.total) * 100)}% of your budget.</p>
                                    </div>
                                </div>
                                <div className="insight-card">
                                    <div className="insight-icon">📅</div>
                                    <div className="insight-text">
                                        <h4>Peak Spending Month</h4>
                                        <p>Your highest spending month was <span className="insight-highlight">{insights.maxMonth.name}</span> with <span className="insight-highlight">{fmt(insights.maxMonth.value)}</span> in total expenses.</p>
                                    </div>
                                </div>
                                <div className="insight-card">
                                    <div className="insight-icon">💡</div>
                                    <div className="insight-text">
                                        <h4>Daily Average</h4>
                                        <p>On average, you spend <span className="insight-highlight">{fmt(insights.avgDay)}</span> per day. That's <span className="insight-highlight">{fmt(insights.avgDay * 7)}</span> per week.</p>
                                    </div>
                                </div>
                                <div className="insight-card">
                                    <div className="insight-icon">📦</div>
                                    <div className="insight-text">
                                        <h4>Category Diversity</h4>
                                        <p>Your spending is spread across <span className="insight-highlight">{insights.catArr.length} categories</span>. Top 3 account for {Math.round((insights.catArr.slice(0, 3).reduce((s, c) => s + c.value, 0) / insights.total) * 100)}% of total.</p>
                                    </div>
                                </div>
                                <div className="insight-card">
                                    <div className="insight-icon">📈</div>
                                    <div className="insight-text">
                                        <h4>Monthly Rhythm</h4>
                                        <p>Tracked over <span className="insight-highlight">{insights.monthArr.length} month{insights.monthArr.length !== 1 ? "s" : ""}</span> with an average of <span className="insight-highlight">{fmt(insights.avgMonthly)}</span> per month.</p>
                                    </div>
                                </div>
                                <div className="insight-card">
                                    <div className="insight-icon">🎯</div>
                                    <div className="insight-text">
                                        <h4>Transaction Count</h4>
                                        <p>You logged <span className="insight-highlight">{insights.count} transactions</span> with an average ticket of <span className="insight-highlight">{fmt(insights.total / insights.count)}</span> per transaction.</p>
                                    </div>
                                </div>
                            </div>

                            {/* TABLE */}
                            <div className="section-label">All Transactions</div>
                            <div className="table-card">
                                <div className="table-header">
                                    <span className="table-title">Transactions ({filtered.length})</span>
                                    <input
                                        className="table-search"
                                        placeholder="Search..."
                                        value={search}
                                        onChange={e => { setSearch(e.target.value); setPage(1); }}
                                    />
                                </div>
                                <table>
                                    <thead>
                                    <tr>
                                        <th>Date</th>
                                        <th>business name</th>
                                        <th>Description</th>
                                        <th>Category</th>
                                        <th>Amount</th>
                                    </tr>
                                    </thead>
                                    <tbody>
                                    {pageData.map((r, i) => (
                                        <tr key={i}>
                                            <td className="td-date">
                                                {r.date ? r.date.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" }) : "—"}
                                            </td
                                            > <td className="td-business">
                                                {r.businessName}
                                            </td>
                                            <td style={{ fontWeight: 500 }}>{r.description}</td>
                                            <td>
                          <span className="td-category" style={{ background: categoryColor(r.category) + "22", color: categoryColor(r.category) }}>
                            {r.category}
                          </span>
                                            </td>
                                            <td className="td-amount">{fmt(r.amount)}</td>
                                        </tr>
                                    ))}
                                    </tbody>
                                </table>
                                {totalPages > 1 && (
                                    <div className="pagination">
                                        <span className="page-info">Page {page} of {totalPages} · {filtered.length} rows</span>
                                        <div className="page-btns">
                                            <button className="page-btn" disabled={page === 1} onClick={() => setPage(p => p - 1)}>← Prev</button>
                                            <button className="page-btn" disabled={page === totalPages} onClick={() => setPage(p => p + 1)}>Next →</button>
                                        </div>
                                    </div>
                                )}
                            </div>
                        </>
                    )}
                </main>
            </div>
        </>
    );
}
