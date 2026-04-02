import re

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

FILE = "qa_groq_report.xlsx"
PILLARS = ["opening", "engagement", "positioning", "value_comm", "commitment", "closure"]
PALETTE = {
    "navy": "#0F172A",
    "blue": "#2563EB",
    "sky": "#38BDF8",
    "mint": "#14B8A6",
    "amber": "#F59E0B",
    "rose": "#F43F5E",
    "slate": "#475569",
    "border": "rgba(15, 23, 42, 0.08)",
    "panel": "rgba(255, 255, 255, 0.82)",
    "panel_strong": "rgba(255, 255, 255, 0.94)",
    "bg": "#F4F7FB",
}


def apply_theme() -> None:
    st.markdown(
        f"""
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@500;700;800&family=Space+Grotesk:wght@500;700&display=swap');

            .stApp {{
                background:
                    radial-gradient(circle at top left, rgba(56, 189, 248, 0.18), transparent 28%),
                    radial-gradient(circle at top right, rgba(37, 99, 235, 0.18), transparent 24%),
                    linear-gradient(180deg, #F8FBFF 0%, {PALETTE["bg"]} 48%, #EEF4FA 100%);
                color: {PALETTE["navy"]};
            }}

            .block-container {{
                padding-top: 2rem;
                padding-bottom: 2rem;
            }}

            h1, h2, h3 {{
                font-family: "Space Grotesk", sans-serif !important;
                color: {PALETTE["navy"]};
                letter-spacing: -0.02em;
            }}

            p, label, div[data-testid="stMetricValue"], div[data-testid="stMetricLabel"], div[data-testid="stMarkdownContainer"] {{
                font-family: "Manrope", sans-serif !important;
            }}

            [data-testid="stSidebar"] {{
                background: rgba(255, 255, 255, 0.8);
                border-right: 1px solid {PALETTE["border"]};
                backdrop-filter: blur(18px);
            }}

            .hero {{
                position: relative;
                overflow: hidden;
                padding: 2rem 2.2rem;
                border-radius: 28px;
                background:
                    radial-gradient(circle at 15% 20%, rgba(56, 189, 248, 0.22), transparent 20%),
                    radial-gradient(circle at 82% 18%, rgba(20, 184, 166, 0.18), transparent 22%),
                    linear-gradient(135deg, #0F172A 0%, #12284F 44%, #164E8A 100%);
                color: white;
                box-shadow: 0 24px 60px rgba(15, 23, 42, 0.18);
                margin-bottom: 1.4rem;
            }}

            .hero h1 {{
                color: white !important;
                font-size: 2.5rem;
                margin-bottom: 0.5rem;
            }}

            .hero p {{
                font-size: 1rem;
                line-height: 1.7;
                max-width: 58rem;
                margin-bottom: 0;
                color: rgba(255,255,255,0.84);
            }}

            .section-card {{
                background: {PALETTE["panel"]};
                border: 1px solid {PALETTE["border"]};
                backdrop-filter: blur(20px);
                border-radius: 24px;
                padding: 1.15rem 1.2rem;
                box-shadow: 0 16px 40px rgba(15, 23, 42, 0.06);
            }}

            .metric-card {{
                background: {PALETTE["panel_strong"]};
                border: 1px solid {PALETTE["border"]};
                border-radius: 22px;
                padding: 1rem 1.1rem;
                box-shadow: 0 14px 32px rgba(15, 23, 42, 0.07);
            }}

            .metric-label {{
                font-size: 0.8rem;
                text-transform: uppercase;
                letter-spacing: 0.08em;
                color: {PALETTE["slate"]};
                margin-bottom: 0.35rem;
            }}

            .metric-value {{
                font-family: "Space Grotesk", sans-serif;
                font-size: 2rem;
                font-weight: 700;
                color: {PALETTE["navy"]};
                margin-bottom: 0.25rem;
            }}

            .metric-sub {{
                color: {PALETTE["slate"]};
                font-size: 0.92rem;
            }}

            .insight-band {{
                border-radius: 22px;
                padding: 1rem 1.1rem;
                background: linear-gradient(135deg, rgba(37, 99, 235, 0.09), rgba(20, 184, 166, 0.09));
                border: 1px solid rgba(37, 99, 235, 0.12);
                margin-top: 0.75rem;
            }}

            .pill {{
                display: inline-block;
                border-radius: 999px;
                padding: 0.3rem 0.65rem;
                font-size: 0.78rem;
                font-weight: 700;
                margin-right: 0.35rem;
                margin-bottom: 0.35rem;
                color: white;
            }}

            .pill-strong {{ background: {PALETTE["mint"]}; }}
            .pill-average {{ background: {PALETTE["amber"]}; }}
            .pill-weak {{ background: {PALETTE["rose"]}; }}

            .stTabs [data-baseweb="tab-list"] {{
                gap: 0.5rem;
                background: rgba(255,255,255,0.55);
                border-radius: 20px;
                padding: 0.45rem;
                border: 1px solid {PALETTE["border"]};
            }}

            .stTabs [data-baseweb="tab"] {{
                border-radius: 14px;
                padding: 0.65rem 1rem;
                height: auto;
            }}

            .stTabs [aria-selected="true"] {{
                background: white !important;
                box-shadow: 0 8px 18px rgba(15, 23, 42, 0.08);
            }}

            div[data-testid="stDataFrame"] {{
                border: 1px solid {PALETTE["border"]};
                border-radius: 18px;
                overflow: hidden;
            }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def normalize_column_name(value: str) -> str:
    cleaned = str(value).strip().lower()
    cleaned = cleaned.replace(".", "")
    cleaned = cleaned.replace("&", "and")
    cleaned = re.sub(r"[^a-z0-9]+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned


@st.cache_data
def load_heatmap() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="📊 Master Heatmap", header=None)
    header_row = 2
    df = raw.iloc[header_row + 1 :].copy()
    df.columns = [normalize_column_name(col) for col in raw.iloc[header_row].tolist()]
    df = df.dropna(how="all")
    df = df[df["counsellor"].notna()].copy()
    df["counsellor"] = df["counsellor"].astype(str).str.strip()

    numeric_columns = ["opening", "engagement", "positioning", "value_comm", "commitment", "closure", "overall"]
    for col in numeric_columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df["verdict"] = df["verdict"].astype(str).str.strip().str.title()
    return df.reset_index(drop=True)


@st.cache_data
def load_call_details() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="🔍 Call Detail", header=None).fillna("")
    records = []
    idx = 1

    while idx < len(raw):
        title = str(raw.iloc[idx, 0]).strip()
        if "score:" not in title.lower():
            idx += 1
            continue

        summary = str(raw.iloc[idx + 1, 0]).strip() if idx + 1 < len(raw) else ""
        match = re.match(r"\s*(.*?)\s*·\s*Score:\s*([0-9.]+)/10\s*·\s*(.*)", title)
        counsellor = match.group(1).strip() if match else title
        overall_score = float(match.group(2)) if match else None
        verdict = match.group(3).strip().title() if match else ""

        pillar_start = idx + 3
        j = pillar_start
        while j < len(raw):
            label = str(raw.iloc[j, 0]).strip()
            if not label:
                break
            if "score:" in label.lower():
                break
            if label in {"Strengths", "Key Gaps"}:
                j += 1
                continue

            score = pd.to_numeric(raw.iloc[j, 1], errors="coerce")
            analysis = str(raw.iloc[j, 2]).strip()
            quote = str(raw.iloc[j, 3]).strip()
            records.append(
                {
                    "counsellor": counsellor,
                    "overall_score": overall_score,
                    "verdict": verdict,
                    "summary": summary,
                    "pillar": label,
                    "score": score,
                    "analysis": analysis,
                    "quote": quote,
                }
            )
            j += 1

        idx = j + 1

    return pd.DataFrame(records)


@st.cache_data
def load_coaching_tracker() -> pd.DataFrame:
    raw = pd.read_excel(FILE, sheet_name="📋 Coaching Tracker", header=None).fillna("")
    df = raw.iloc[2:].copy()
    df.columns = [
        "counsellor",
        "pillar",
        "score",
        "coaching_action",
        "evidence_quote",
        "priority",
        "status",
    ]

    df["counsellor"] = df["counsellor"].replace("", pd.NA).ffill()
    df["pillar"] = df["pillar"].replace("", pd.NA).ffill()
    score_series = df["score"].astype("string").replace("", pd.NA).ffill()
    df["score"] = pd.to_numeric(score_series, errors="coerce")
    df["priority"] = df["priority"].replace("", pd.NA).ffill()
    df["status"] = df["status"].replace("", "Pending")
    df["coaching_action"] = df["coaching_action"].astype(str).str.replace(r"^[①②③]\s*", "", regex=True)
    df["priority"] = df["priority"].astype(str).str.replace("🟢", "", regex=False).str.replace("🟡", "", regex=False).str.replace("🔴", "", regex=False).str.strip()
    df["status"] = df["status"].astype(str).str.strip().str.title()
    return df.reset_index(drop=True)


def verdict_bucket(score: float) -> str:
    if pd.isna(score):
        return "Unknown"
    if score >= 8:
        return "Strong"
    if score >= 5:
        return "Average"
    return "Weak"


def make_metric_card(label: str, value: str, subtext: str) -> None:
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="metric-label">{label}</div>
            <div class="metric-value">{value}</div>
            <div class="metric-sub">{subtext}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def chart_layout(fig: go.Figure) -> go.Figure:
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.5)",
        margin=dict(l=18, r=18, t=48, b=18),
        font=dict(family="Manrope, sans-serif", color=PALETTE["navy"]),
        title_font=dict(family="Space Grotesk, sans-serif", size=20, color=PALETTE["navy"]),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1,
            bgcolor="rgba(255,255,255,0.72)",
        ),
    )
    return fig


apply_theme()

heatmap_df = load_heatmap()
detail_df = load_call_details()
coaching_df = load_coaching_tracker()

if heatmap_df.empty:
    st.error("Could not load the QA heatmap from the Excel file.")
    st.stop()

heatmap_df["performance_band"] = heatmap_df["overall"].apply(verdict_bucket)
pillar_scores = (
    heatmap_df[PILLARS]
    .mean()
    .rename_axis("pillar")
    .reset_index(name="avg_score")
)
pillar_scores["pillar_label"] = pillar_scores["pillar"].str.replace("_", " ").str.title()

best_call = heatmap_df.sort_values("overall", ascending=False).iloc[0]
lowest_pillar = pillar_scores.sort_values("avg_score", ascending=True).iloc[0]
with st.sidebar:
    st.markdown("### Dashboard Controls")
    selected_counsellors = st.multiselect(
        "Counsellor",
        options=heatmap_df["counsellor"].tolist(),
        default=heatmap_df["counsellor"].tolist(),
    )
    verdict_filter = st.multiselect(
        "Performance Band",
        options=["Strong", "Average", "Weak"],
        default=["Strong", "Average", "Weak"],
    )
    sort_choice = st.radio("Leaderboard Sort", ["Highest score", "Lowest score"], index=0)

filtered_heatmap = heatmap_df[
    heatmap_df["counsellor"].isin(selected_counsellors)
    & heatmap_df["performance_band"].isin(verdict_filter)
].copy()

filtered_details = detail_df[detail_df["counsellor"].isin(filtered_heatmap["counsellor"])].copy()
filtered_coaching = coaching_df[coaching_df["counsellor"].isin(filtered_heatmap["counsellor"])].copy()
priority_counts = filtered_coaching["priority"].value_counts().rename_axis("priority").reset_index(name="count")

if filtered_heatmap.empty:
    st.warning("No records match the current filters.")
    st.stop()

avg_score = filtered_heatmap["overall"].mean()
strong_share = (filtered_heatmap["performance_band"].eq("Strong").mean()) * 100
coaching_actions = len(filtered_coaching)
avg_commitment = filtered_heatmap["commitment"].mean()

st.markdown(
    f"""
    <section class="hero">
        <h1>Suraasa QA Intelligence Dashboard</h1>
        <p>
            A view of call quality, coaching signals, and performance patterns 
            <strong>{FILE}</strong>. This layout turns the workbook into an executive snapshot with quick drilldowns.
        </p>
        <div style="margin-top: 1rem;">
            <span class="pill pill-strong">Top Call: {best_call["counsellor"].strip()} ({best_call["overall"]:.2f})</span>
            <span class="pill pill-average">Focus Area: {lowest_pillar["pillar_label"]} ({lowest_pillar["avg_score"]:.2f})</span>
            <span class="pill pill-weak">{coaching_actions} Coaching Actions Open</span>
        </div>
    </section>
    """,
    unsafe_allow_html=True,
)

metric_cols = st.columns(4)
with metric_cols[0]:
    make_metric_card("Average QA Score", f"{avg_score:.2f}/10", f"{len(filtered_heatmap)} calls in current view")
with metric_cols[1]:
    make_metric_card("Strong Call Share", f"{strong_share:.0f}%", "Calls scoring 8+ overall")
with metric_cols[2]:
    make_metric_card("Coaching Actions", str(coaching_actions), "Action items extracted from call reviews")
with metric_cols[3]:
    make_metric_card("Commitment Avg", f"{avg_commitment:.1f}/10", "Readiness and buy-in quality")

tabs = st.tabs(["Overview", "Performance", "Call Deep Dive", "Coaching Tracker", "Raw Data"])

with tabs[0]:
    top_left, top_right = st.columns([1.15, 1])

    with top_left:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        gauge = go.Figure(
            go.Indicator(
                mode="gauge+number",
                value=avg_score,
                number={"suffix": "/10", "font": {"size": 42}},
                title={"text": "Current QA Index"},
                gauge={
                    "axis": {"range": [0, 10], "tickwidth": 1},
                    "bar": {"color": PALETTE["blue"]},
                    "steps": [
                        {"range": [0, 5], "color": "rgba(244, 63, 94, 0.18)"},
                        {"range": [5, 8], "color": "rgba(245, 158, 11, 0.18)"},
                        {"range": [8, 10], "color": "rgba(20, 184, 166, 0.22)"},
                    ],
                    "threshold": {
                        "line": {"color": PALETTE["mint"], "width": 5},
                        "thickness": 0.75,
                        "value": 8,
                    },
                },
            )
        )
        gauge.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            margin=dict(l=20, r=20, t=50, b=10),
            font=dict(family="Manrope, sans-serif", color=PALETTE["navy"]),
        )
        st.plotly_chart(gauge, use_container_width=True)
        st.markdown(
            f"""
            <div class="insight-band">
                <strong>Readout:</strong> the team is averaging <strong>{avg_score:.2f}</strong>, with
                <strong>{strong_share:.0f}% strong calls</strong>. The biggest upside currently sits in
                <strong>{lowest_pillar["pillar_label"]}</strong>, which trails the other pillars.
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("</div>", unsafe_allow_html=True)

    with top_right:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        donut_data = (
            filtered_heatmap["performance_band"]
            .value_counts()
            .rename_axis("band")
            .reset_index(name="count")
        )
        donut = px.pie(
            donut_data,
            names="band",
            values="count",
            hole=0.62,
            color="band",
            color_discrete_map={
                "Strong": PALETTE["mint"],
                "Average": PALETTE["amber"],
                "Weak": PALETTE["rose"],
            },
            title="Performance Mix",
        )
        donut.update_traces(textposition="inside", textinfo="percent+label")
        st.plotly_chart(chart_layout(donut), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    bottom_left, bottom_right = st.columns([1.1, 1])

    with bottom_left:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        pillar_chart = px.bar(
            pillar_scores,
            x="avg_score",
            y="pillar_label",
            orientation="h",
            color="avg_score",
            color_continuous_scale=[PALETTE["amber"], PALETTE["sky"], PALETTE["mint"]],
            title="Average Score by Pillar",
            text_auto=".2f",
        )
        pillar_chart.update_yaxes(categoryorder="total ascending")
        pillar_chart.update_xaxes(range=[0, 10], title=None)
        pillar_chart.update_yaxes(title=None)
        st.plotly_chart(chart_layout(pillar_chart), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with bottom_right:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        summary_table = filtered_heatmap[["counsellor", "overall", "performance_band"]].copy()
        summary_table["overall"] = summary_table["overall"].map(lambda x: f"{x:.2f}")
        summary_table.columns = ["Counsellor", "Overall Score", "Band"]
        st.markdown("#### Snapshot Table")
        st.dataframe(summary_table, use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

with tabs[1]:
    performance_left, performance_right = st.columns([1.2, 1])

    leaderboard = filtered_heatmap.sort_values(
        "overall", ascending=(sort_choice == "Lowest score")
    ).copy()
    leaderboard["rank"] = range(1, len(leaderboard) + 1)

    with performance_left:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        bar = px.bar(
            leaderboard,
            x="counsellor",
            y="overall",
            color="performance_band",
            text_auto=".2f",
            title="Leaderboard",
            color_discrete_map={
                "Strong": PALETTE["mint"],
                "Average": PALETTE["amber"],
                "Weak": PALETTE["rose"],
            },
        )
        bar.update_yaxes(range=[0, 10], title=None)
        bar.update_xaxes(title=None)
        st.plotly_chart(chart_layout(bar), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with performance_right:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        radar = go.Figure()
        for _, row in filtered_heatmap.iterrows():
            radar.add_trace(
                go.Scatterpolar(
                    r=[row[p] for p in PILLARS] + [row[PILLARS[0]]],
                    theta=[p.replace("_", " ").title() for p in PILLARS] + [PILLARS[0].replace("_", " ").title()],
                    fill="toself",
                    name=row["counsellor"],
                    opacity=0.35,
                )
            )
        radar.update_layout(
            title="Pillar Shape Comparison",
            polar=dict(radialaxis=dict(visible=True, range=[0, 10])),
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(family="Manrope, sans-serif", color=PALETTE["navy"]),
            margin=dict(l=20, r=20, t=50, b=20),
        )
        st.plotly_chart(radar, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    leaderboard_table = leaderboard[
        ["rank", "counsellor", "opening", "engagement", "positioning", "value_comm", "commitment", "closure", "overall", "performance_band"]
    ].copy()
    leaderboard_table.columns = [
        "Rank",
        "Counsellor",
        "Opening",
        "Engagement",
        "Positioning",
        "Value Comm.",
        "Commitment",
        "Closure",
        "Overall",
        "Band",
    ]
    st.dataframe(leaderboard_table, use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)

with tabs[2]:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    call_options = filtered_details["counsellor"].drop_duplicates().tolist()
    if call_options:
        selected_call = st.selectbox("Choose a call to inspect", call_options)
        selected_detail = filtered_details[filtered_details["counsellor"] == selected_call].copy()
    else:
        selected_detail = pd.DataFrame()

    if not selected_detail.empty:
        headline = selected_detail.iloc[0]
        score_color = PALETTE["mint"] if headline["overall_score"] >= 8 else PALETTE["amber"]
        st.markdown(
            f"""
            <div style="padding: 0.2rem 0 0.8rem 0;">
                <div class="metric-label">Selected Call</div>
                <div style="font-family: 'Space Grotesk', sans-serif; font-size: 2rem; color: {PALETTE["navy"]};">{headline["counsellor"]}</div>
                <div style="display:flex; gap:0.6rem; flex-wrap:wrap; margin:0.45rem 0 0.85rem 0;">
                    <span class="pill pill-strong" style="background:{score_color};">{headline["overall_score"]:.2f}/10</span>
                    <span class="pill pill-average">{headline["verdict"]}</span>
                </div>
                <p style="color:{PALETTE["slate"]}; margin-bottom:0.2rem;">{headline["summary"]}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        pillar_view = selected_detail[["pillar", "score"]].copy()
        detail_chart = px.line(
            pillar_view,
            x="pillar",
            y="score",
            markers=True,
            title="Pillar-by-Pillar Call Profile",
        )
        detail_chart.update_traces(line=dict(color=PALETTE["blue"], width=4), marker=dict(size=11, color=PALETTE["mint"]))
        detail_chart.update_yaxes(range=[0, 10], title=None)
        detail_chart.update_xaxes(title=None)
        st.plotly_chart(chart_layout(detail_chart), use_container_width=True)

        display_detail = selected_detail[["pillar", "score", "analysis", "quote"]].copy()
        display_detail.columns = ["Pillar", "Score", "Analysis + Coaching", "Quote from Call"]
        st.dataframe(display_detail, use_container_width=True, hide_index=True)
    else:
        st.info("No call detail rows found for the current selection.")
    st.markdown("</div>", unsafe_allow_html=True)

with tabs[3]:
    coaching_left, coaching_right = st.columns([1.2, 1])

    with coaching_left:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        action_counts = (
            filtered_coaching.groupby(["pillar", "priority"])
            .size()
            .reset_index(name="count")
        )
        coaching_chart = px.bar(
            action_counts,
            x="pillar",
            y="count",
            color="priority",
            barmode="stack",
            title="Coaching Actions by Pillar",
            color_discrete_map={
                "Low": PALETTE["mint"],
                "Med": PALETTE["amber"],
                "High": PALETTE["rose"],
            },
        )
        coaching_chart.update_xaxes(title=None)
        coaching_chart.update_yaxes(title=None)
        st.plotly_chart(chart_layout(coaching_chart), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with coaching_right:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        if not priority_counts.empty:
            priority_ring = px.pie(
                priority_counts,
                names="priority",
                values="count",
                hole=0.58,
                title="Priority Split",
                color="priority",
                color_discrete_map={
                    "Low": PALETTE["mint"],
                    "Med": PALETTE["amber"],
                    "High": PALETTE["rose"],
                },
            )
            st.plotly_chart(chart_layout(priority_ring), use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    status_options = sorted(filtered_coaching["status"].dropna().unique().tolist())
    status_filter = st.multiselect(
        "Status Filter",
        options=status_options,
        default=status_options,
    )
    coaching_view = filtered_coaching[filtered_coaching["status"].isin(status_filter)].copy()
    coaching_view.columns = [
        "Counsellor",
        "Pillar",
        "Score",
        "Coaching Action",
        "Evidence Quote",
        "Priority",
        "Status",
    ]
    st.dataframe(coaching_view, use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)

with tabs[4]:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    raw_choice = st.selectbox("Select dataset", ["Heatmap", "Call Detail", "Coaching Tracker"])
    raw_map = {
        "Heatmap": filtered_heatmap,
        "Call Detail": filtered_details,
        "Coaching Tracker": filtered_coaching,
    }
    st.dataframe(raw_map[raw_choice], use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)
 #streamlit run dashboard.py