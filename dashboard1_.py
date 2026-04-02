import re
from html import escape
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Suraasa QA Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

FILE    = "qa_groq_report.xlsx"
PILLARS = ["opening", "engagement", "positioning", "value_comm", "commitment", "closure"]
PILLAR_LABELS = {
    "opening":     "Opening",
    "engagement":  "Engagement",
    "positioning": "Positioning",
    "value_comm":  "Value Comm.",
    "commitment":  "Commitment",
    "closure":     "Closure",
}

C = {
    "navy":      "#0F172A",
    "blue":      "#2563EB",
    "blue_pale": "#EFF6FF",
    "teal":      "#0D9488",
    "teal_pale": "#F0FDFA",
    "amber":     "#D97706",
    "amber_pale":"#FFFBEB",
    "rose":      "#E11D48",
    "rose_pale": "#FFF1F2",
    "green":     "#16A34A",
    "green_pale":"#F0FDF4",
    "slate":     "#64748B",
    "slate_pale":"#F8FAFC",
    "border":    "rgba(15,23,42,0.09)",
    "bg":        "#F0F4F9",
}

BAND_COLOR = {"Strong": C["teal"], "Average": C["amber"], "Weak": C["rose"], "Unknown": C["slate"]}
BAND_PALE  = {"Strong": C["teal_pale"], "Average": C["amber_pale"], "Weak": C["rose_pale"], "Unknown": C["slate_pale"]}

PRIORITY_COLOR = {"High": C["rose"], "Med": C["amber"], "Low": C["teal"]}

# ── THEME ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&family=Space+Grotesk:wght@500;700&display=swap');

html, body, [class*="css"] { font-family: 'Manrope', sans-serif; }

.stApp {
    background:
        radial-gradient(circle at top left, rgba(37,99,235,0.08), transparent 24%),
        radial-gradient(circle at 90% 10%, rgba(13,148,136,0.08), transparent 20%),
        linear-gradient(180deg, #F8FBFF 0%, #F0F4F9 45%, #EAF0F7 100%);
    color: #0F172A;
}

section[data-testid="stSidebar"] {
    background: #FFFFFF;
    border-right: 1px solid rgba(15,23,42,0.09);
}

section[data-testid="stSidebar"] .stMarkdown h3 {
    color: #0F172A;
    font-size: 0.78rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    margin-bottom: 0.75rem;
    padding-bottom: 0.5rem;
    border-bottom: 1px solid rgba(15,23,42,0.09);
}

.block-container { padding: 1.4rem 2rem 3rem; max-width: 1500px; }

.page-header {
    position: relative;
    overflow: hidden;
    background:
        radial-gradient(circle at 18% 22%, rgba(56,189,248,0.18), transparent 18%),
        radial-gradient(circle at 82% 20%, rgba(13,148,136,0.18), transparent 20%),
        linear-gradient(135deg, #0F172A 0%, #1E3A5F 52%, #1D4ED8 100%);
    border-radius: 28px;
    padding: 2.15rem 2.5rem 1.4rem;
    color: white;
    margin-bottom: 1.1rem;
    box-shadow: 0 24px 60px rgba(15,23,42,0.14);
}

.page-header h1 {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 2rem;
    font-weight: 700;
    margin: 0 0 0.35rem;
    color: white;
    letter-spacing: -0.02em;
}

.page-header p {
    font-size: 0.95rem;
    color: rgba(255,255,255,0.78);
    margin: 0;
    line-height: 1.6;
}

.hero-metrics {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 0.8rem;
    margin-top: 1.35rem;
}

.hero-chip {
    background: rgba(255,255,255,0.1);
    border: 1px solid rgba(255,255,255,0.14);
    border-radius: 18px;
    padding: 0.9rem 1rem;
    backdrop-filter: blur(10px);
}

.hero-chip-label {
    font-size: 0.72rem;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: rgba(255,255,255,0.66);
    margin-bottom: 0.3rem;
    font-weight: 700;
}

.hero-chip-value {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.18rem;
    font-weight: 700;
    color: white;
}

.kpi-card {
    background: rgba(255,255,255,0.88);
    border: 1px solid rgba(15,23,42,0.09);
    border-radius: 20px;
    padding: 1.1rem 1.25rem;
    box-shadow: 0 14px 30px rgba(15,23,42,0.06);
}

.kpi-label {
    font-size: 0.72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #64748B;
    margin-bottom: 0.4rem;
}

.kpi-value {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.9rem;
    font-weight: 700;
    color: #0F172A;
    line-height: 1;
    margin-bottom: 0.3rem;
}

.kpi-delta {
    font-size: 0.78rem;
    color: #64748B;
}

.section-card {
    background: rgba(255,255,255,0.86);
    backdrop-filter: blur(16px);
    border: 1px solid rgba(15,23,42,0.09);
    border-radius: 22px;
    padding: 1.25rem 1.4rem;
    margin-bottom: 1rem;
    box-shadow: 0 14px 30px rgba(15,23,42,0.05);
}

.section-title {
    font-size: 0.82rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #64748B;
    margin-bottom: 1rem;
    padding-bottom: 0.6rem;
    border-bottom: 1px solid rgba(15,23,42,0.07);
}

.mini-stat-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 0.8rem;
}

.mini-stat {
    padding: 0.95rem 1rem;
    border-radius: 16px;
    background: linear-gradient(180deg, rgba(248,250,252,0.98), rgba(241,245,249,0.94));
    border: 1px solid rgba(15,23,42,0.08);
}

.mini-stat-label {
    font-size: 0.72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #64748B;
    margin-bottom: 0.3rem;
}

.mini-stat-value {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.2rem;
    color: #0F172A;
    font-weight: 700;
}

.mini-stat-sub {
    font-size: 0.78rem;
    color: #64748B;
    margin-top: 0.15rem;
}

.verdict-pill {
    display: inline-block;
    border-radius: 999px;
    padding: 0.2rem 0.65rem;
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 0.04em;
}

.counsellor-row {
    display: flex;
    align-items: center;
    gap: 0.75rem;
    padding: 0.7rem 0.9rem;
    border-radius: 12px;
    margin-bottom: 0.4rem;
    background: #F8FAFC;
    border: 1px solid rgba(15,23,42,0.07);
}

.avatar {
    width: 36px;
    height: 36px;
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 0.75rem;
    font-weight: 700;
    flex-shrink: 0;
}

.pillar-bar-wrap {
    display: flex;
    align-items: center;
    gap: 0.6rem;
    margin-bottom: 0.55rem;
}

.pillar-bar-label {
    font-size: 0.78rem;
    color: #64748B;
    width: 80px;
    flex-shrink: 0;
}

.pillar-bar-track {
    flex: 1;
    height: 8px;
    border-radius: 999px;
    background: #E2E8F0;
    overflow: hidden;
}

.pillar-bar-score {
    font-size: 0.78rem;
    font-weight: 600;
    width: 28px;
    text-align: right;
    flex-shrink: 0;
}

.call-card {
    background: linear-gradient(180deg, #F8FAFC, #F2F7FB);
    border: 1px solid rgba(15,23,42,0.09);
    border-radius: 14px;
    padding: 1rem 1.1rem;
    margin-bottom: 0.75rem;
}

.coaching-row {
    display: flex;
    align-items: flex-start;
    gap: 0.75rem;
    padding: 0.8rem 1rem;
    border-radius: 12px;
    border-left: 3px solid transparent;
    background: #F8FAFC;
    margin-bottom: 0.4rem;
}

.priority-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    flex-shrink: 0;
    margin-top: 5px;
}

.tab-header {
    font-size: 1rem;
    font-weight: 700;
    color: #0F172A;
    margin-bottom: 0.15rem;
}

.tab-sub {
    font-size: 0.82rem;
    color: #64748B;
    margin-bottom: 1.25rem;
}

.insight-box {
    background: linear-gradient(135deg, #EFF6FF, #F0FDFA);
    border: 1px solid rgba(37,99,235,0.15);
    border-radius: 12px;
    padding: 0.85rem 1rem;
    font-size: 0.84rem;
    color: #1E3A5F;
    line-height: 1.6;
    margin-top: 0.75rem;
}

.footer-note {
    text-align: center;
    font-size: 0.78rem;
    color: #64748B;
    padding: 0.5rem 0 0.2rem;
}

.stTabs [data-baseweb="tab-list"] {
    background: white;
    border-radius: 14px;
    padding: 4px;
    border: 1px solid rgba(15,23,42,0.09);
    gap: 2px;
}

.stTabs [data-baseweb="tab"] {
    border-radius: 10px;
    padding: 0.5rem 1rem;
    font-size: 0.84rem;
    font-weight: 500;
}

.stTabs [aria-selected="true"] {
    background: #0F172A !important;
    color: white !important;
    box-shadow: 0 10px 22px rgba(15,23,42,0.12);
}

div[data-testid="stDataFrame"] {
    border: 1px solid rgba(15,23,42,0.09);
    border-radius: 14px;
    overflow: hidden;
}

.stSelectbox > div, .stMultiSelect > div {
    border-radius: 10px !important;
}

@media (max-width: 900px) {
    .hero-metrics, .mini-stat-grid {
        grid-template-columns: 1fr;
    }
}
</style>
""", unsafe_allow_html=True)


# ── HELPERS ─────────────────────────────────────────────────────────────────────
def normalize(val: str) -> str:
    s = str(val).strip().lower()
    s = re.sub(r"[.&]", lambda m: "" if m.group()=="." else "and", s)
    s = re.sub(r"[^a-z0-9]+", "_", s)
    return re.sub(r"_+", "_", s).strip("_")

def band(score) -> str:
    try:
        v = float(score)
        if v >= 8: return "Strong"
        if v >= 5: return "Average"
        return "Weak"
    except: return "Unknown"

def score_color(score) -> str:
    b = band(score)
    return BAND_COLOR.get(b, C["slate"])

def initials(name: str) -> str:
    parts = str(name).strip().split()
    return ("".join(p[0] for p in parts[:2])).upper()

def pill_html(label: str, color: str, pale: str) -> str:
    return (f'<span class="verdict-pill" style="background:{pale};color:{color};">'
            f'{label}</span>')

def chart_cfg(fig):
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=12, r=12, t=40, b=12),
        font=dict(family="Inter, sans-serif", size=12, color=C["navy"]),
        title_font=dict(family="Inter, sans-serif", size=13, color=C["navy"]),
        showlegend=True,
        legend=dict(
            orientation="h", yanchor="bottom", y=1.01,
            xanchor="right", x=1,
            bgcolor="rgba(255,255,255,0.8)",
            bordercolor="rgba(0,0,0,0)",
            font=dict(size=11),
        ),
    )
    return fig


def rgba(hex_color: str, alpha: float) -> str:
    hex_color = hex_color.lstrip("#")
    if len(hex_color) != 6:
        return f"rgba(15,23,42,{alpha})"
    r = int(hex_color[0:2], 16)
    g = int(hex_color[2:4], 16)
    b = int(hex_color[4:6], 16)
    return f"rgba({r},{g},{b},{alpha})"


# ── DATA LOADERS ────────────────────────────────────────────────────────────────
@st.cache_data
def load_heatmap() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="📊 Master Heatmap", header=None)
    header_row = 3  # row index of the column header row (0-based)
    # Find the header row by scanning for "counsellor" / "setter"
    for i, row in raw.iterrows():
        vals = [str(v).lower() for v in row.tolist()]
        if any("counsellor" in v or "setter" in v for v in vals):
            header_row = i
            break

    df = raw.iloc[header_row + 1:].copy()
    df.columns = [normalize(c) for c in raw.iloc[header_row].tolist()]
    df = df.dropna(how="all")

    # find the counsellor column (may be named counsellor_setter etc)
    cname_col = next((c for c in df.columns if "counsellor" in c or "setter" in c), None)
    if cname_col is None:
        return pd.DataFrame()

    df = df.rename(columns={cname_col: "counsellor"})
    df = df[df["counsellor"].notna()].copy()
    df["counsellor"] = df["counsellor"].astype(str).str.strip()

    # drop legend/footer rows
    df = df[~df["counsellor"].str.startswith("Score")].copy()
    df = df[df["counsellor"].str.len() > 1].copy()

    # normalise numeric pillar columns
    num_candidates = ["opening","engagement","positioning","value_comm","commitment","closure","overall"]
    for col in num_candidates:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # verdict column
    vcol = next((c for c in df.columns if "verdict" in c), None)
    if vcol:
        df = df.rename(columns={vcol: "verdict"})
        df["verdict"] = df["verdict"].astype(str).str.strip().str.title()
    else:
        df["verdict"] = df["overall"].apply(band) if "overall" in df.columns else "Unknown"

    # owner column
    ocol = next((c for c in df.columns if "owner" in c), None)
    if ocol:
        df = df.rename(columns={ocol: "owner"})
    else:
        df["owner"] = "—"

    df["band"] = df["overall"].apply(band) if "overall" in df.columns else "Unknown"

    return df.reset_index(drop=True)


@st.cache_data
def load_call_details() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="🔍 Call Detail", header=None).fillna("")
    records = []
    idx = 0
    while idx < len(raw):
        title = str(raw.iloc[idx, 0]).strip()
        if "score:" not in title.lower():
            idx += 1
            continue

        # parse header line
        m = re.search(r"Score:\s*([0-9.]+)/10\s*[·.]\s*(.+?)(?:\s*$)", title)
        overall_score = float(m.group(1)) if m else None
        verdict = m.group(2).strip().title() if m else ""

        # extract counsellor name (first segment before ·)
        parts = [p.strip() for p in title.split("·")]
        counsellor = parts[0].strip().lstrip() if parts else title

        # summary is next row
        summary = str(raw.iloc[idx + 1, 0]).strip() if idx + 1 < len(raw) else ""

        # pillar rows start 3 rows after header (header + summary + subheader)
        j = idx + 3
        while j < len(raw):
            label = str(raw.iloc[j, 0]).strip()
            if not label or "score:" in label.lower():
                break
            if label in {"Strengths", "Key Gaps"}:
                j += 1
                continue

            score    = pd.to_numeric(raw.iloc[j, 1], errors="coerce")
            analysis = str(raw.iloc[j, 2]).strip()
            quote    = str(raw.iloc[j, 3]).strip()

            records.append({
                "counsellor":    counsellor,
                "overall_score": overall_score,
                "verdict":       verdict,
                "summary":       summary,
                "pillar":        label,
                "score":         score,
                "analysis":      analysis,
                "quote":         quote,
            })
            j += 1

        idx = j + 1

    return pd.DataFrame(records)


@st.cache_data
def load_coaching() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="📋 Coaching Tracker", header=None).fillna("")
    df = raw.iloc[2:].copy()
    df.columns = ["counsellor","pillar","score","coaching_action","evidence_quote","priority","status"]

    df["counsellor"]     = df["counsellor"].replace("", pd.NA).ffill()
    df["pillar"]         = df["pillar"].replace("", pd.NA).ffill()
    df["score"]          = pd.to_numeric(df["score"].astype("string").replace("", pd.NA).ffill(), errors="coerce")
    df["priority"]       = df["priority"].replace("", pd.NA).ffill()
    df["status"]         = df["status"].replace("", "Pending")
    df["coaching_action"]= df["coaching_action"].astype(str).str.replace(r"^[①②③]\s*","",regex=True).str.strip()
    df["priority"]       = df["priority"].astype(str).str.replace(r"[🟢🟡🔴]","",regex=True).str.strip()
    df["status"]         = df["status"].astype(str).str.replace(r"[⏳✅]","",regex=True).str.strip().str.title()
    df["band"]           = df["score"].apply(band)

    # drop empty/legend rows
    df = df[df["counsellor"].notna() & (df["counsellor"].astype(str).str.len() > 1)].copy()
    df = df[df["coaching_action"].astype(str).str.len() > 3].copy()

    return df.reset_index(drop=True)


# ── LOAD DATA ──────────────────────────────────────────────────────────────────
try:
    hm   = load_heatmap()
    det  = load_call_details()
    coach = load_coaching()
except Exception as e:
    st.error(f"Could not load Excel file `{FILE}`. Make sure it's in the same folder as this script.\n\n`{e}`")
    st.stop()

if hm.empty:
    st.error("Heatmap sheet parsed empty. Check that the Excel file structure matches the expected format.")
    st.stop()

# available pillars (only those actually in the dataframe)
avail_pillars = [p for p in PILLARS if p in hm.columns]

# ── SIDEBAR ─────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### Filters")

    all_counsellors = sorted(hm["counsellor"].dropna().unique().tolist())
    selected_counsellors = st.multiselect(
        "Counsellor", all_counsellors, default=all_counsellors, placeholder="All counsellors"
    )

    band_options = ["Strong", "Average", "Weak"]
    selected_bands = st.multiselect(
        "Performance band", band_options, default=band_options
    )

    date_range_note = st.empty()

    st.markdown("### Sort")
    sort_order = st.radio("Leaderboard order", ["Best first", "Worst first"], index=0)

    st.markdown("### Coaching")
    priority_opts = sorted(coach["priority"].dropna().unique().tolist())
    selected_priorities = st.multiselect(
        "Priority", priority_opts, default=priority_opts
    )
    status_opts = sorted(coach["status"].dropna().unique().tolist())
    selected_statuses = st.multiselect(
        "Status", status_opts, default=status_opts
    )

    st.divider()
    st.caption(f"Source: `{FILE}`")


# ── FILTERED VIEWS ─────────────────────────────────────────────────────────────
fhm = hm[
    hm["counsellor"].isin(selected_counsellors) & hm["band"].isin(selected_bands)
].copy()

fdet = det[det["counsellor"].isin(fhm["counsellor"])].copy() if not det.empty else det
fcoach = coach[
    coach["counsellor"].isin(fhm["counsellor"]) &
    coach["priority"].isin(selected_priorities) &
    coach["status"].isin(selected_statuses)
].copy() if not coach.empty else coach

if fhm.empty:
    st.warning("No records match the current filters. Adjust the sidebar.")
    st.stop()

# ── KPI CALCULATIONS ───────────────────────────────────────────────────────────
avg_overall       = fhm["overall"].mean() if "overall" in fhm.columns else 0
pct_strong        = (fhm["band"] == "Strong").mean() * 100
n_coaching_open   = (fcoach["status"].str.lower() == "pending").sum() if not fcoach.empty else 0
n_calls           = len(fhm)
top_call          = fhm.sort_values("overall", ascending=False).iloc[0] if not fhm.empty else None
attention_call    = fhm.sort_values("overall", ascending=True).iloc[0] if not fhm.empty else None
weakest_pillar    = ""
weakest_score     = 0
if avail_pillars:
    pillar_means   = fhm[avail_pillars].mean()
    weakest_pillar = PILLAR_LABELS.get(pillar_means.idxmin(), pillar_means.idxmin())
    weakest_score  = pillar_means.min()


# ── PAGE HEADER ─────────────────────────────────────────────────────────────────
st.markdown(f"""
<div class="page-header">
    <h1>Suraasa QA Intelligence Dashboard</h1>
    <p>Call quality analytics for leadership reviews, coaching conversations, and daily QA tracking. The current view covers <strong>{n_calls} calls</strong> with the clearest team opportunity in <strong>{weakest_pillar} ({weakest_score:.1f}/10)</strong>.</p>
    <div class="hero-metrics">
        <div class="hero-chip">
            <div class="hero-chip-label">Top Performer</div>
            <div class="hero-chip-value">{top_call["counsellor"] if top_call is not None else "—"} · {top_call["overall"]:.2f}/10</div>
        </div>
        <div class="hero-chip">
            <div class="hero-chip-label">Needs Attention</div>
            <div class="hero-chip-value">{attention_call["counsellor"] if attention_call is not None else "—"} · {attention_call["overall"]:.2f}/10</div>
        </div>
        <div class="hero-chip">
            <div class="hero-chip-label">Coaching Queue</div>
            <div class="hero-chip-value">{n_coaching_open} pending actions</div>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

# ── KPI ROW ─────────────────────────────────────────────────────────────────────
k1, k2, k3, k4, k5 = st.columns(5)

kpi_data = [
    (k1, "Average QA Score",   f"{avg_overall:.2f}/10",      f"{n_calls} calls in view"),
    (k2, "Strong Calls",        f"{pct_strong:.0f}%",         "Scoring 8.0+ overall"),
    (k3, "Counsellors",         str(len(fhm)),                "In current filter"),
    (k4, "Open Coaching Items", str(n_coaching_open),          "Status: Pending"),
    (k5, "Weakest Pillar",      weakest_pillar,               f"{weakest_score:.1f}/10 avg"),
]

for col, label, value, sub in kpi_data:
    with col:
        st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-delta">{sub}</div>
        </div>
        """, unsafe_allow_html=True)

st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)

# ── TABS ────────────────────────────────────────────────────────────────────────
tabs = st.tabs(["Overview", "Leaderboard", "Call Deep Dive", "Coaching Tracker", "Raw Data"])


# ═══════════════════════════════════════════════════════════════════
# TAB 1 — OVERVIEW
# ═══════════════════════════════════════════════════════════════════
with tabs[0]:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Executive Snapshot</div>', unsafe_allow_html=True)
    score_spread = (fhm["overall"].max() - fhm["overall"].min()) if "overall" in fhm.columns else 0
    avg_closure = fhm["closure"].mean() if "closure" in fhm.columns else 0
    st.markdown(f"""
    <div class="mini-stat-grid">
        <div class="mini-stat">
            <div class="mini-stat-label">Top Performer</div>
            <div class="mini-stat-value">{top_call["counsellor"] if top_call is not None else "—"}</div>
            <div class="mini-stat-sub">Highest overall score in current selection</div>
        </div>
        <div class="mini-stat">
            <div class="mini-stat-label">Performance Spread</div>
            <div class="mini-stat-value">{score_spread:.2f} pts</div>
            <div class="mini-stat-sub">Gap between best and lowest call</div>
        </div>
        <div class="mini-stat">
            <div class="mini-stat-label">Closure Average</div>
            <div class="mini-stat-value">{avg_closure:.1f}/10</div>
            <div class="mini-stat-sub">How consistently next steps are secured</div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

    left, right = st.columns([1.1, 1], gap="medium")

    with left:
        # QA Score Gauge
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">QA Index Gauge</div>', unsafe_allow_html=True)
        gauge = go.Figure(go.Indicator(
            mode="gauge+number",
            value=round(avg_overall, 2),
            number={"suffix": "/10", "font": {"size": 44, "color": C["navy"]}},
            gauge={
                "axis": {"range": [0, 10], "tickwidth": 1, "tickcolor": C["slate"]},
                "bar":  {"color": C["blue"], "thickness": 0.28},
                "bgcolor": "white",
                "borderwidth": 0,
                "steps": [
                    {"range": [0, 5], "color": "#FEE2E2"},
                    {"range": [5, 8], "color": "#FEF3C7"},
                    {"range": [8, 10],"color": "#D1FAE5"},
                ],
                "threshold": {
                    "line": {"color": C["teal"], "width": 4},
                    "thickness": 0.8,
                    "value": 8,
                },
            },
        ))
        gauge.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=20, r=20, t=20, b=0),
            height=230,
            font=dict(family="Inter, sans-serif", color=C["navy"]),
        )
        st.plotly_chart(gauge, use_container_width=True)

        insight = (
            f"The team is averaging <strong>{avg_overall:.2f}/10</strong> across "
            f"<strong>{n_calls} calls</strong>. "
            f"<strong>{pct_strong:.0f}%</strong> of calls are scoring Strong (8+). "
            f"The biggest coaching opportunity is <strong>{weakest_pillar}</strong>, "
            f"currently at <strong>{weakest_score:.1f}/10</strong>."
        )
        st.markdown(f'<div class="insight-box">{insight}</div>', unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

        # Pillar bars
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Team Pillar Averages</div>', unsafe_allow_html=True)
        if avail_pillars:
            pm = fhm[avail_pillars].mean()
            for pk in avail_pillars:
                sc  = pm.get(pk, 0)
                pct = max(0, min(100, sc * 10))
                col = score_color(sc)
                lbl = PILLAR_LABELS.get(pk, pk)
                st.markdown(f"""
                <div class="pillar-bar-wrap">
                    <span class="pillar-bar-label">{lbl}</span>
                    <div class="pillar-bar-track">
                        <div style="height:8px;border-radius:999px;background:{col};width:{pct}%;transition:width .4s"></div>
                    </div>
                    <span class="pillar-bar-score" style="color:{col}">{sc:.1f}</span>
                </div>
                """, unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with right:
        # Performance mix donut
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Performance Mix</div>', unsafe_allow_html=True)
        band_counts = fhm["band"].value_counts().rename_axis("band").reset_index(name="count")
        donut = px.pie(
            band_counts, names="band", values="count", hole=0.6,
            color="band",
            color_discrete_map=BAND_COLOR,
        )
        donut.update_traces(textposition="inside", textinfo="percent+label",
                            marker=dict(line=dict(color="white", width=2)))
        donut.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=10, r=10, t=10, b=10),
            height=220,
            showlegend=False,
            font=dict(family="Inter, sans-serif", color=C["navy"]),
        )
        st.plotly_chart(donut, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Score Heatmap</div>', unsafe_allow_html=True)
        heatmap_cols = [c for c in avail_pillars + ["overall"] if c in fhm.columns]
        heatmap_frame = fhm[["counsellor"] + heatmap_cols].copy().set_index("counsellor")
        heatmap_labels = [PILLAR_LABELS.get(c, c.title()) if c != "overall" else "Overall" for c in heatmap_cols]
        heat = go.Figure(
            data=go.Heatmap(
                z=heatmap_frame[heatmap_cols].values,
                x=heatmap_labels,
                y=heatmap_frame.index.tolist(),
                colorscale=[
                    [0.0, "#FDE68A"],
                    [0.5, "#93C5FD"],
                    [1.0, "#2DD4BF"],
                ],
                zmin=0,
                zmax=10,
                text=heatmap_frame[heatmap_cols].round(1).values,
                texttemplate="%{text}",
                hovertemplate="Counsellor: %{y}<br>Metric: %{x}<br>Score: %{z:.1f}<extra></extra>",
                showscale=False,
            )
        )
        heat.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=10, r=10, t=8, b=8),
            height=max(210, 68 + len(heatmap_frame) * 56),
            font=dict(family="Manrope", color=C["navy"], size=11),
        )
        st.plotly_chart(heat, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

        # Pillar radar (all counsellors overlaid)
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Pillar Shape — All Counsellors</div>', unsafe_allow_html=True)
        radar_colors = [C["blue"], C["teal"], C["amber"], C["rose"], "#8B5CF6", "#EC4899"]
        radar = go.Figure()
        for i, (_, row) in enumerate(fhm.iterrows()):
            vals = [row.get(p, 0) for p in avail_pillars]
            labels = [PILLAR_LABELS.get(p, p) for p in avail_pillars]
            radar.add_trace(go.Scatterpolar(
                r=vals + [vals[0]],
                theta=labels + [labels[0]],
                fill="toself",
                name=str(row["counsellor"]).split("(")[0].strip(),
                line=dict(color=radar_colors[i % len(radar_colors)], width=2),
                fillcolor=rgba(radar_colors[i % len(radar_colors)], 0.14),
                opacity=0.9,
            ))
        radar.update_layout(
            polar=dict(
                radialaxis=dict(visible=True, range=[0,10], tickfont=dict(size=10)),
                angularaxis=dict(tickfont=dict(size=11)),
            ),
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=20, r=20, t=20, b=10),
            height=280,
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5,
                        font=dict(size=10)),
            font=dict(family="Inter, sans-serif", color=C["navy"]),
        )
        st.plotly_chart(radar, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════════
# TAB 2 — LEADERBOARD
# ═══════════════════════════════════════════════════════════════════
with tabs[1]:
    st.markdown('<div class="tab-header">Counsellor Leaderboard</div>', unsafe_allow_html=True)
    st.markdown('<div class="tab-sub">Ranked by overall QA score. Click a counsellor in the Call Deep Dive tab to inspect individual calls.</div>', unsafe_allow_html=True)

    ascending = sort_order == "Worst first"
    lb = fhm.sort_values("overall", ascending=ascending).copy()
    lb["rank"] = range(1, len(lb) + 1)

    lb_left, lb_right = st.columns([1.05, 1], gap="medium")

    with lb_left:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Overall Score Bar Chart</div>', unsafe_allow_html=True)
        bar = px.bar(
            lb, x="counsellor", y="overall",
            color="band",
            text_auto=".1f",
            color_discrete_map=BAND_COLOR,
        )
        bar.update_traces(marker_line_width=0, textfont_size=11)
        bar.update_yaxes(range=[0, 10], title=None, gridcolor="#F1F5F9")
        bar.update_xaxes(title=None)
        bar.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=8, r=8, t=8, b=8),
            height=280,
            font=dict(family="Inter", color=C["navy"]),
            legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1,
                        font=dict(size=11), bgcolor="rgba(0,0,0,0)"),
        )
        st.plotly_chart(chart_cfg(bar), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with lb_right:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Counsellor Cards</div>', unsafe_allow_html=True)
        for _, row in lb.iterrows():
            b   = row.get("band", "Unknown")
            col = BAND_COLOR.get(b, C["slate"])
            pale= BAND_PALE.get(b, C["slate_pale"])
            name = str(row["counsellor"]).split("(")[0].strip()
            ini  = initials(name)
            ov   = row.get("overall", 0)
            st.markdown(f"""
            <div class="counsellor-row">
                <div class="avatar" style="background:{pale};color:{col};">{ini}</div>
                <div style="flex:1;min-width:0;">
                    <div style="font-weight:600;font-size:0.88rem;color:#0F172A;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">{name}</div>
                    <div style="font-size:0.75rem;color:#64748B;">{row.get('owner','—')}</div>
                </div>
                <div style="text-align:right;flex-shrink:0;">
                    <div style="font-size:1rem;font-weight:700;color:{col};">{ov:.1f}</div>
                    {pill_html(b, col, pale)}
                </div>
            </div>
            """, unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    # Full pillar table
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Full Score Table</div>', unsafe_allow_html=True)
    show_cols = ["rank", "counsellor"] + avail_pillars + ["overall", "band"]
    show_df   = lb[[c for c in show_cols if c in lb.columns]].copy()
    show_df.columns = (
        ["#", "Counsellor"] +
        [PILLAR_LABELS.get(p, p) for p in avail_pillars] +
        (["Overall"] if "overall" in lb.columns else []) +
        (["Band"] if "band" in lb.columns else [])
    )
    st.dataframe(show_df, use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════════
# TAB 3 — CALL DEEP DIVE
# ═══════════════════════════════════════════════════════════════════
with tabs[2]:
    st.markdown('<div class="tab-header">Call Deep Dive</div>', unsafe_allow_html=True)
    st.markdown('<div class="tab-sub">Inspect individual call pillar scores, analysis and verbatim quotes.</div>', unsafe_allow_html=True)

    if det.empty:
        st.info("No call detail data found in the Excel. Make sure the '🔍 Call Detail' sheet is present.")
    else:
        counsellor_options = sorted(fdet["counsellor"].dropna().unique().tolist())
        sel_c = st.selectbox("Choose a counsellor", counsellor_options)
        call_rows = fdet[fdet["counsellor"] == sel_c].copy()

        if not call_rows.empty:
            headline = call_rows.iloc[0]
            ov   = headline.get("overall_score", 0) or 0
            verd = headline.get("verdict", "—")
            bcol = score_color(ov)
            bpale= BAND_PALE.get(band(ov), C["slate_pale"])
            ini  = initials(str(sel_c).split("(")[0])
            summary_text = escape(str(headline.get("summary", "")).strip())
            safe_name = escape(str(sel_c).split("(")[0].strip())

            dv_top, dv_right = st.columns([1, 1.1], gap="medium")

            with dv_top:
                st.markdown(f"""
                <div class="section-card">
                    <div style="display:flex;align-items:center;gap:0.85rem;margin-bottom:0.85rem;">
                        <div class="avatar" style="width:46px;height:46px;font-size:0.9rem;background:{bpale};color:{bcol};">{ini}</div>
                        <div>
                            <div style="font-size:1.05rem;font-weight:700;color:#0F172A;">{safe_name}</div>
                        </div>
                    </div>
                    <div style="display:flex;gap:0.5rem;align-items:center;flex-wrap:wrap;">
                        <span style="font-size:1.6rem;font-weight:700;color:{bcol};">{ov:.1f}<span style="font-size:0.9rem;color:#64748B;">/10</span></span>
                        {pill_html(verd, bcol, bpale)}
                    </div>
                    <div style="font-size:0.82rem;color:#475569;line-height:1.7;margin-top:0.85rem;">{summary_text}</div>
                </div>
                """, unsafe_allow_html=True)

            with dv_right:
                # Pillar line chart
                st.markdown('<div class="section-card">', unsafe_allow_html=True)
                st.markdown('<div class="section-title">Pillar Profile</div>', unsafe_allow_html=True)
                pv = call_rows[["pillar","score"]].copy()
                line = px.line(pv, x="pillar", y="score", markers=True)
                line.add_hline(y=8, line_dash="dot", line_color=C["teal"], annotation_text="Strong", annotation_font_size=10)
                line.add_hline(y=5, line_dash="dot", line_color=C["amber"], annotation_text="Average", annotation_font_size=10)
                line.update_traces(line=dict(color=C["blue"], width=3), marker=dict(size=9, color=C["blue"]))
                line.update_yaxes(range=[0,10], title=None, gridcolor="#F1F5F9")
                line.update_xaxes(title=None)
                line.update_layout(
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    margin=dict(l=8,r=8,t=8,b=8),
                    height=180,
                    showlegend=False,
                    font=dict(family="Inter", color=C["navy"], size=11),
                )
                st.plotly_chart(chart_cfg(line), use_container_width=True)
                st.markdown("</div>", unsafe_allow_html=True)

            # Pillar detail cards
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Pillar Breakdown</div>', unsafe_allow_html=True)
            for _, pr in call_rows.iterrows():
                sc   = pr.get("score", 0) or 0
                col  = score_color(sc)
                pale = BAND_PALE.get(band(sc), C["slate_pale"])
                analysis = str(pr.get("analysis",""))
                quote    = escape(str(pr.get("quote","")).strip().strip("❝❞").strip())
                # split analysis from coaching pointers
                lines = analysis.split("\n")
                analysis_text = escape(lines[0] if lines else analysis)
                pointers = [escape(l.strip().lstrip("▸").strip()) for l in lines[1:] if l.strip()]
                pillar_name = escape(str(pr.get("pillar","")))

                st.markdown(f"""
                <div class="call-card">
                    <div style="display:flex;align-items:center;gap:0.6rem;margin-bottom:0.6rem;">
                        <div style="font-weight:700;font-size:0.88rem;color:#0F172A;">{pillar_name}</div>
                        <span style="font-size:1rem;font-weight:700;color:{col};margin-left:auto;">{sc:.0f}<span style="font-size:0.75rem;color:#64748B;">/10</span></span>
                        {pill_html(band(sc), col, pale)}
                    </div>
                    <div style="font-size:0.83rem;color:#334155;line-height:1.6;margin-bottom:0.55rem;">{analysis_text}</div>
                    {"".join(f'<div style="font-size:0.8rem;color:#475569;margin-bottom:0.25rem;padding-left:0.75rem;border-left:2px solid {C["blue"]};">▸ {p}</div>' for p in pointers)}
                    {f'<div style="font-size:0.78rem;color:{C["teal"]};font-style:italic;margin-top:0.5rem;padding:0.4rem 0.6rem;background:{C["teal_pale"]};border-radius:8px;">❝ {quote} ❞</div>' if quote and quote != "nan" else ""}
                </div>
                """, unsafe_allow_html=True)
            st.markdown("</div>", unsafe_allow_html=True)
        else:
            st.info("No call details found for this counsellor.")


# ═══════════════════════════════════════════════════════════════════
# TAB 4 — COACHING TRACKER
# ═══════════════════════════════════════════════════════════════════
with tabs[3]:
    st.markdown('<div class="tab-header">Coaching Action Tracker</div>', unsafe_allow_html=True)
    st.markdown('<div class="tab-sub">All coaching actions extracted from call analysis. Update status in the source Excel file and re-run.</div>', unsafe_allow_html=True)

    if fcoach.empty:
        st.info("No coaching actions match the current filters.")
    else:
        ct_left, ct_right = st.columns([1.1, 1], gap="medium")

        with ct_left:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Actions by Pillar & Priority</div>', unsafe_allow_html=True)
            ac = fcoach.groupby(["pillar","priority"]).size().reset_index(name="count")
            cbar = px.bar(
                ac, x="pillar", y="count", color="priority", barmode="stack",
                color_discrete_map=PRIORITY_COLOR,
            )
            cbar.update_xaxes(title=None)
            cbar.update_yaxes(title=None, gridcolor="#F1F5F9")
            cbar.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                margin=dict(l=8,r=8,t=8,b=8),
                height=250,
                font=dict(family="Inter", color=C["navy"], size=11),
                legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1,
                            font=dict(size=11), bgcolor="rgba(0,0,0,0)"),
            )
            st.plotly_chart(chart_cfg(cbar), use_container_width=True)
            st.markdown("</div>", unsafe_allow_html=True)

        with ct_right:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Priority Distribution</div>', unsafe_allow_html=True)
            pc = fcoach["priority"].value_counts().rename_axis("priority").reset_index(name="count")
            ring = px.pie(
                pc, names="priority", values="count", hole=0.62,
                color="priority", color_discrete_map=PRIORITY_COLOR,
            )
            ring.update_traces(textposition="inside", textinfo="percent+label",
                               marker=dict(line=dict(color="white",width=2)))
            ring.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                margin=dict(l=10,r=10,t=10,b=10),
                height=250,
                showlegend=False,
                font=dict(family="Inter", color=C["navy"]),
            )
            st.plotly_chart(chart_cfg(ring), use_container_width=True)
            st.markdown("</div>", unsafe_allow_html=True)

        # Action rows
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Action Items</div>', unsafe_allow_html=True)

        for _, row in fcoach.iterrows():
            pri   = str(row.get("priority","")).strip()
            pcol  = PRIORITY_COLOR.get(pri, C["slate"])
            stat  = str(row.get("status","")).strip()
            scol  = C["green"] if "done" in stat.lower() else C["amber"]
            spare = C["green_pale"] if "done" in stat.lower() else C["amber_pale"]
            counsellor_text = escape(str(row.get("counsellor","")))
            pillar_text = escape(str(row.get("pillar","")))
            action_text = escape(str(row.get("coaching_action","")))
            evidence_text = escape(str(row.get("evidence_quote","")).strip("❝❞").strip())
            st.markdown(
                f"""
                <div class="coaching-row" style="border-left-color:{pcol};">
                    <div style="flex:1;">
                        <div style="display:flex;align-items:center;justify-content:space-between;gap:0.75rem;flex-wrap:wrap;">
                            <div style="display:flex;align-items:center;gap:0.5rem;flex-wrap:wrap;">
                                <span style="font-weight:700;font-size:0.84rem;color:#0F172A;">{counsellor_text}</span>
                                <span style="font-size:0.75rem;color:#64748B;">{pillar_text}</span>
                                <span style="font-size:0.74rem;color:{pcol};font-weight:700;">{escape(pri)}</span>
                            </div>
                            <span style="background:{spare};color:{scol};font-size:0.72rem;font-weight:700;padding:0.2rem 0.55rem;border-radius:999px;">{escape(stat)}</span>
                        </div>
                        <div style="font-size:0.82rem;color:#334155;line-height:1.55;margin-top:0.45rem;">{action_text}</div>
                        {f'<div style="font-size:0.75rem;color:{C["teal"]};font-style:italic;margin-top:0.35rem;">Quote: {evidence_text}</div>' if evidence_text else ""}
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        st.markdown("</div>", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════════════
# TAB 5 — RAW DATA
# ═══════════════════════════════════════════════════════════════════
with tabs[4]:
    st.markdown('<div class="tab-header">Raw Data Explorer</div>', unsafe_allow_html=True)
    st.markdown('<div class="tab-sub">Browse the parsed data from each sheet of the Excel report.</div>', unsafe_allow_html=True)

    ds_choice = st.selectbox("Dataset", ["Heatmap", "Call Detail", "Coaching Tracker"])
    ds_map = {"Heatmap": fhm, "Call Detail": fdet, "Coaching Tracker": fcoach}
    chosen_df = ds_map[ds_choice]

    col1, col2 = st.columns([3, 1])
    with col2:
        search_term = st.text_input("Search", placeholder="Filter rows...")
    if search_term:
        mask = chosen_df.apply(lambda c: c.astype(str).str.contains(search_term, case=False, na=False)).any(axis=1)
        chosen_df = chosen_df[mask]

    with col1:
        st.caption(f"{len(chosen_df)} rows")

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.dataframe(chosen_df, use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="footer-note">Prepared from <code>qa_groq_report.xlsx</code> · Refresh the workbook and rerun to update the dashboard.</div>', unsafe_allow_html=True)
#streamlit run dashboard1_.py
