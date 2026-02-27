"""
OCR Model Evaluation Dashboard
================================
Pure viewer + simulator. Upload your results Excel, pick a sheet, explore.

Install:  pip install streamlit plotly pandas openpyxl numpy
Run:      streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
import io

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="OCR Eval · Model Intelligence",
    page_icon="◈",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── CSS ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@300;400;500&family=DM+Sans:wght@300;400;500&display=swap');

*, *::before, *::after { box-sizing: border-box; }
html, body, [class*="css"], .stApp {
    font-family: 'DM Sans', sans-serif;
    background: #060910 !important;
    color: #dde4f0;
}
.stApp::before {
    content: '';
    position: fixed; inset: 0;
    background:
        radial-gradient(ellipse 80% 50% at 15% 10%, rgba(56,139,253,0.07) 0%, transparent 60%),
        radial-gradient(ellipse 60% 40% at 85% 85%, rgba(63,185,80,0.04) 0%, transparent 60%);
    pointer-events: none; z-index: 0;
}

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: #080c14 !important;
    border-right: 1px solid rgba(255,255,255,0.06) !important;
}
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] .stRadio label { color: #8899b8 !important; }
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    font-family: 'Syne', sans-serif !important;
    color: #dde4f0 !important; font-size: 1rem !important;
}

/* ── Typography ── */
h1, h2, h3 { font-family: 'Syne', sans-serif !important; }
h1 { font-size: 1.7rem !important; font-weight: 800 !important; letter-spacing: -0.03em; }
h2 { font-size: 1.1rem !important; font-weight: 700 !important; }

/* ── Section label ── */
.sec-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.62rem; letter-spacing: 0.18em; text-transform: uppercase;
    color: #388bfd; margin: 1.8rem 0 0.7rem 0;
    display: flex; align-items: center; gap: 10px;
}
.sec-label::after {
    content: ''; flex: 1; height: 1px;
    background: rgba(56,139,253,0.2);
}

/* ── KPI cards ── */
.kpi-grid { display: grid; grid-template-columns: repeat(5,1fr); gap: 10px; margin: 0.8rem 0 1.4rem; }
.kpi-card {
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.07);
    border-radius: 10px; padding: 16px 18px;
    position: relative; overflow: hidden;
}
.kpi-card::before {
    content: ''; position: absolute;
    top:0; left:0; right:0; height:2px;
    background: linear-gradient(90deg,#388bfd,#58a6ff);
}
.kpi-card:nth-child(2)::before{background:linear-gradient(90deg,#3fb950,#56d364);}
.kpi-card:nth-child(3)::before{background:linear-gradient(90deg,#d29922,#e3b341);}
.kpi-card:nth-child(4)::before{background:linear-gradient(90deg,#bc8cff,#d2a8ff);}
.kpi-card:nth-child(5)::before{background:linear-gradient(90deg,#39c5cf,#79c0ff);}
.kpi-val {
    font-family: 'Syne', sans-serif;
    font-size: 1.9rem; font-weight: 800;
    color: #f0f6ff; line-height: 1; letter-spacing: -0.04em;
}
.kpi-lbl {
    font-family: 'DM Mono', monospace;
    font-size: 0.62rem; letter-spacing: 0.1em; text-transform: uppercase;
    color: #556070; margin-top: 6px;
}
.kpi-sub { font-size: 0.73rem; color: #3fb950; margin-top: 4px; font-family: 'DM Mono', monospace; }

/* ── Info box ── */
.info-box {
    background: rgba(56,139,253,0.06);
    border: 1px solid rgba(56,139,253,0.2);
    border-radius: 9px; padding: 12px 16px;
    font-size: 0.83rem; color: #79c0ff; margin: 10px 0;
}

/* ── Tables ── */
[data-testid="stDataFrame"] {
    border: 1px solid rgba(255,255,255,0.06) !important;
    border-radius: 10px !important; overflow: hidden;
}

/* ── Rank badge ── */
.rank-badge {
    display: inline-flex; align-items: center; justify-content: center;
    width: 28px; height: 28px; border-radius: 50%;
    background: rgba(56,139,253,0.15); border: 1px solid rgba(56,139,253,0.3);
    font-family: 'DM Mono', monospace; font-size: 0.75rem; color: #79c0ff;
    font-weight: 600;
}

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {
    background: transparent !important;
    border-bottom: 1px solid rgba(255,255,255,0.08) !important; gap: 0 !important;
}
.stTabs [data-baseweb="tab"] {
    background: transparent !important; border: none !important;
    color: #556070 !important;
    font-family: 'DM Mono', monospace !important;
    font-size: 0.72rem !important; letter-spacing: 0.08em !important;
    padding: 10px 22px !important; text-transform: uppercase !important;
}
.stTabs [aria-selected="true"] {
    color: #58a6ff !important; border-bottom: 2px solid #58a6ff !important;
    background: transparent !important;
}

/* ── Buttons ── */
.stButton > button {
    background: #1a3a6e !important; color: #79c0ff !important;
    border: 1px solid rgba(56,139,253,0.3) !important;
    border-radius: 8px !important; font-family: 'DM Mono', monospace !important;
    font-size: 0.78rem !important;
}
.stButton > button:hover {
    background: #1f6feb !important; border-color: #388bfd !important; color: #fff !important;
}
[data-testid="stFileUploader"] {
    background: rgba(255,255,255,0.02) !important;
    border: 1px dashed rgba(56,139,253,0.3) !important;
    border-radius: 10px !important;
}

/* ── Metric pill ── */
.pill {
    display: inline-block; border-radius: 20px;
    padding: 2px 10px; font-size: 0.72rem;
    font-family: 'DM Mono', monospace;
}
.pill-green  { background:rgba(63,185,80,0.12);  border:1px solid rgba(63,185,80,0.3);  color:#56d364; }
.pill-blue   { background:rgba(56,139,253,0.12); border:1px solid rgba(56,139,253,0.3); color:#79c0ff; }
.pill-yellow { background:rgba(210,153,34,0.12); border:1px solid rgba(210,153,34,0.3); color:#e3b341; }
.pill-red    { background:rgba(248,81,73,0.12);  border:1px solid rgba(248,81,73,0.3);  color:#ffa198; }
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────
ACCENT = ["#388bfd","#3fb950","#d29922","#f85149","#bc8cff",
          "#39c5cf","#ff7b72","#ffa657","#79c0ff","#56d364",
          "#e3b341","#d2a8ff","#7ee787","#ffa198","#a5d6ff"]
CHART_BG    = "#060910"
CHART_PAPER = "#0d1117"
GRID_COL    = "rgba(255,255,255,0.05)"
FONT_COL    = "#c9d1d9"

def clayout(**kw):
    base = dict(
        paper_bgcolor=CHART_PAPER, plot_bgcolor=CHART_BG,
        font=dict(color=FONT_COL, family="DM Sans"),
        margin=dict(t=30, b=40, l=10, r=180),
        legend=dict(
            bgcolor="rgba(13,17,23,0.92)",
            bordercolor="rgba(255,255,255,0.12)", borderwidth=1,
            font=dict(size=11), x=1.01, y=1, xanchor="left",
        ),
    )
    base.update(kw)
    return base

def saxes(fig, rows=1, cols=1):
    for r in range(1, rows+1):
        for c in range(1, cols+1):
            fig.update_xaxes(gridcolor=GRID_COL, zerolinecolor=GRID_COL, row=r, col=c)
            fig.update_yaxes(gridcolor=GRID_COL, zerolinecolor=GRID_COL, row=r, col=c)
    return fig

# ── Data helpers ──────────────────────────────────────────────────────────────
def clean_name(n):
    return str(n).replace("_character_extracted_data","").replace("_entities","").strip()

@st.cache_data
def load_sheet(fb_hash, fb, sheet):
    df = pd.read_excel(io.BytesIO(fb), sheet_name=sheet, header=0)
    df.columns = df.columns.str.strip()
    if "Total Cost" in df.columns:
        df = df.rename(columns={"Total Cost": "Cost"})
    if "Model" in df.columns:
        df["Model"] = df["Model"].ffill()
    df = df.dropna(how="all")
    if "Model" in df.columns:
        df["Model"] = df["Model"].apply(clean_name)
    for col in ["Total_Images_in_Dataset","Valid_JSON_Outputs","Invalid_JSON_Outputs",
                "Valid_JSON_Rate","Total_Comparisons_Made","Images_Processed",
                "Total_Fields","Correct_Fields","Accuracy_Percent","Average_CER",
                "Average_WER","Exact_Match_Rate","Total Cost","Latency","Scaled Accuracy"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df

def minmax_norm(s, invert=False):
    lo, hi = s.min(), s.max()
    if hi == lo:
        return pd.Series(0.5, index=s.index)
    n = (s - lo) / (hi - lo)
    return 1 - n if invert else n

def get_acc_col(df):
    return "Scaled Accuracy" if "Scaled Accuracy" in df.columns else "Accuracy_Percent"

def safe_val(row, col):
    v = row.get(col, None)
    try:
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return None
        return v
    except Exception:
        return None

def fmt_cost(v):
    """Format cost in cents (¢) with 2 decimal places."""
    if v is None: return "—"
    return f"¢{v * 100:.2f}"

def fmt_lat(v):
    """Format latency in seconds."""
    if v is None: return "—"
    return f"{v:.1f}s"

def fmt_acc(v):
    if v is None: return "—"
    return f"{v:.2f}%"

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("## ◈ OCR Eval")
    st.markdown("""<div style='font-family:DM Mono;font-size:0.59rem;color:#388bfd;
                letter-spacing:0.15em;margin-bottom:14px'>MODEL INTELLIGENCE DASHBOARD</div>""",
                unsafe_allow_html=True)

    uploaded = st.file_uploader("Upload Evaluation Excel", type=["xlsx","xls"])
    file_bytes, sheet_name, df_raw = None, None, pd.DataFrame()

    if uploaded:
        file_bytes = uploaded.read()
        xl = pd.ExcelFile(io.BytesIO(file_bytes))
        sheets = xl.sheet_names
        st.markdown("---")
        st.markdown("**Select Sheet**")
        sheet_name = st.selectbox("Sheet", sheets, label_visibility="collapsed")
        if sheet_name:
            df_raw = load_sheet(hash(file_bytes), file_bytes, sheet_name)
            nm = df_raw["Model"].nunique() if "Model" in df_raw.columns else "?"
            nr = len(df_raw)
            st.markdown(f"""<div class='info-box' style='margin-top:8px'>
                ✓ <b>{nr}</b> rows · <b>{nm}</b> models</div>""",
                unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("**Filters**")
    entity_opts = sorted(df_raw["Entity_Type"].dropna().unique()) if "Entity_Type" in df_raw.columns else []
    sel_entities = st.multiselect("Entity Type", entity_opts, default=entity_opts)
    model_opts   = sorted(df_raw["Model"].dropna().unique()) if "Model" in df_raw.columns else []
    sel_models   = st.multiselect("Models", model_opts, default=model_opts)

    st.markdown("---")
    page = st.radio("", [
        "📊  Overview",
        "🏅  Rankings",
        "🎯  Simulator",
        "🔍  Compare",
        "📤  Export",
    ], label_visibility="collapsed")

# ── Apply filters ─────────────────────────────────────────────────────────────
df = df_raw.copy()
if sel_entities and "Entity_Type" in df.columns:
    df = df[df["Entity_Type"].isin(sel_entities)]
if sel_models and "Model" in df.columns:
    df = df[df["Model"].isin(sel_models)]
ACC = get_acc_col(df)

# ── Empty / no-upload state ───────────────────────────────────────────────────
if not uploaded:
    st.markdown("# ◈ OCR Model Evaluation Dashboard")
    st.markdown("""<div class='info-box' style='font-size:0.95rem;padding:22px 26px;line-height:1.9'>
    👈 <b>Upload your evaluation Excel</b> in the sidebar to get started.<br><br>
    Supports multi-sheet Excels — each sheet is one evaluation run.<br>
    Expected columns: <code>Model</code> · <code>Entity_Type</code> ·
    <code>Accuracy_Percent</code> · <code>Scaled Accuracy</code> · <code>Average_CER</code>
    · <code>Average_WER</code> · <code>Cost</code> · <code>Latency</code>
    </div>""", unsafe_allow_html=True)
    st.stop()

if df.empty:
    st.warning("No data after applying filters — try widening your selection in the sidebar.")
    st.stop()


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
if "Overview" in page:
    sl = (f"<span style='font-family:DM Mono;font-size:0.76rem;color:#556070;"
          f"font-weight:400'>· {sheet_name}</span>") if sheet_name else ""
    st.markdown(f"# ◈ Overview  {sl}", unsafe_allow_html=True)

    # ── KPI row ──────────────────────────────────────────────────────────────
    best_row   = df.loc[df[ACC].idxmax()] if ACC in df.columns and not df.empty else None
    best_model = best_row["Model"] if best_row is not None else "—"
    best_acc   = df[ACC].max()  if ACC in df.columns else 0
    avg_cer    = df["Average_CER"].mean()  if "Average_CER" in df.columns else 0
    min_cost   = df["Cost"].min()    if "Cost" in df.columns and df["Cost"].notna().any() else None
    min_lat    = df["Latency"].min() if "Latency" in df.columns and df["Latency"].notna().any() else None

    # Format cost as cents for KPI display
    cost_display = f"¢{min_cost * 100:.2f}" if min_cost is not None else "N/A"
    lat_display  = f"{min_lat:.1f}s" if min_lat is not None else "N/A"

    st.markdown(f"""
    <div class='kpi-grid'>
      <div class='kpi-card'>
        <div class='kpi-val'>{df["Model"].nunique()}</div>
        <div class='kpi-lbl'>Models</div>
        <div class='kpi-sub'>{df["Entity_Type"].nunique() if "Entity_Type" in df.columns else "—"} entity types</div>
      </div>
      <div class='kpi-card'>
        <div class='kpi-val'>{best_acc:.1f}%</div>
        <div class='kpi-lbl'>Peak Accuracy</div>
        <div class='kpi-sub'>{best_model[:22]}</div>
      </div>
      <div class='kpi-card'>
        <div class='kpi-val'>{avg_cer:.3f}</div>
        <div class='kpi-lbl'>Avg CER</div>
        <div class='kpi-sub'>across all models</div>
      </div>
      <div class='kpi-card'>
        <div class='kpi-val'>{cost_display}</div>
        <div class='kpi-lbl'>Min Cost</div>
        <div class='kpi-sub'>per 100 docs</div>
      </div>
      <div class='kpi-card'>
        <div class='kpi-val'>{lat_display}</div>
        <div class='kpi-lbl'>Fastest</div>
        <div class='kpi-sub'>latency</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    # ── FULL-WIDTH accuracy bar ───────────────────────────────────────────────
    st.markdown("<div class='sec-label'>Scaled Accuracy — All Models × Entity Types (sorted best → worst)</div>",
                unsafe_allow_html=True)

    plot_df = (df.groupby(["Model","Entity_Type"])[ACC]
                 .mean().reset_index()
                 .sort_values(ACC, ascending=True))
    plot_df["_short_model"] = plot_df["Model"].str[:32]
    plot_df["_label"] = plot_df["_short_model"] + "  ·  " + plot_df["Entity_Type"]
    plot_df["_text"]  = plot_df[ACC].round(1).astype(str) + "%"

    bar_h   = max(520, len(plot_df) * 32)
    x_max   = max(plot_df[ACC].max() * 1.20, 15)
    lm = min(int(plot_df["_label"].str.len().max() * 7.2), 460)

    fig_acc = px.bar(
        plot_df, x=ACC, y="_label",
        orientation="h",
        color="Entity_Type",
        color_discrete_sequence=ACCENT,
        text="_text",
        hover_data={"_label": False, "_short_model": False, "_text": False,
                    "Model": True, "Entity_Type": True, ACC: ":.2f"},
        labels={ACC: "Accuracy (%)", "_label": ""},
    )
    fig_acc.update_traces(
        textposition="outside",
        textfont=dict(size=10, color="#c9d1d9"),
        cliponaxis=False,
    )
    fig_acc.update_layout(**clayout(
        height=bar_h,
        xaxis=dict(range=[0, x_max], title="Accuracy (%)", gridcolor=GRID_COL,
                   zerolinecolor=GRID_COL, tickfont=dict(size=11)),
        yaxis=dict(categoryorder="total ascending", title="",
                   tickfont=dict(size=11), automargin=True),
        margin=dict(t=20, b=40, l=lm, r=120),
        legend=dict(orientation="v", x=1.01, y=1, xanchor="left",
                    bgcolor="rgba(13,17,23,0.9)",
                    bordercolor="rgba(255,255,255,0.12)", borderwidth=1,
                    title=dict(text="Entity Type", font=dict(size=11))),
    ))
    st.plotly_chart(fig_acc, use_container_width=True)

    # ── Entity type summary + JSON reliability ────────────────────────────────
    st.markdown("<div class='sec-label'>Entity Type Summary & JSON Reliability</div>",
                unsafe_allow_html=True)
    c_et, c_json = st.columns(2)
    with c_et:
        if "Entity_Type" in df.columns:
            et = (df.groupby("Entity_Type")[ACC]
                    .agg(["mean","max","min","count"])
                    .reset_index().round(2))
            et.columns = ["Entity Type","Avg %","Best %","Worst %","# Rows"]
            st.dataframe(et, hide_index=True, use_container_width=True)
    with c_json:
        if "Valid_JSON_Rate" in df.columns:
            vj = (df.groupby("Model")["Valid_JSON_Rate"]
                    .mean().reset_index()
                    .sort_values("Valid_JSON_Rate", ascending=False)
                    .round(3))
            vj.columns = ["Model","JSON Success Rate"]
            st.dataframe(vj, hide_index=True, use_container_width=True)

    # ── FULL-WIDTH Accuracy vs Cost scatter ──────────────────────────────────
    st.markdown("<div class='sec-label'>Accuracy vs Cost  ·  bubble size = latency  ·  hover for details</div>",
                unsafe_allow_html=True)
    has_cost = "Cost" in df.columns and df["Cost"].notna().any()
    has_lat  = "Latency" in df.columns and df["Latency"].notna().any()

    if has_cost:
        sc = df.dropna(subset=["Cost", ACC]).copy()
        # Convert cost to cents for display
        sc["_cost_cents"] = sc["Cost"] * 100
        if has_lat and sc["Latency"].notna().any():
            p95 = sc["Latency"].quantile(0.95)
            sc["_sz"] = sc["Latency"].clip(upper=p95).fillna(p95 * 0.3)
        else:
            sc["_sz"] = None

        sc["_jcost"] = sc["_cost_cents"] + np.random.default_rng(42).uniform(
            -sc["_cost_cents"].std()*0.01, sc["_cost_cents"].std()*0.01, len(sc))
        use_sz = "_sz" if sc["_sz"].notna().any() else None
        fig_sc = px.scatter(
            sc, x="_jcost", y=ACC,
            color="Entity_Type",
            size=use_sz, size_max=50,
            hover_name="Model",
            hover_data={
                "Average_CER": ":.4f",
                "_cost_cents": ":.2f",
                "Latency": ":.1f",
                "_jcost": False,
                "_sz": False,
            },
            text="Model",
            color_discrete_sequence=ACCENT,
            labels={"_jcost": "Cost (¢)", ACC: "Accuracy (%)"},
        )
        fig_sc.update_traces(
            textposition="top center",
            textfont=dict(size=8, color="#8899b8"),
            marker=dict(line=dict(width=0.5, color="#060910")),
        )
        fig_sc.update_layout(**clayout(
            height=600,
            xaxis_title="Cost (¢) per 100 docs",
            yaxis_title="Accuracy (%)",
            margin=dict(t=20, b=50, l=20, r=180),
        ))
        saxes(fig_sc)
        st.plotly_chart(fig_sc, use_container_width=True)
    else:
        st.info("Add 'Cost' and 'Latency' columns to your data to enable this chart.")

    # ── FULL-WIDTH CER / WER ─────────────────────────────────────────────────
    # FIX: Use separate subplots with independent y-axes so labels don't overlap
    st.markdown("<div class='sec-label'>Error Rates per Model  ·  CER & WER  ·  lower is better</div>",
                unsafe_allow_html=True)
    err = (df.groupby("Model")[["Average_CER","Average_WER"]]
             .mean().reset_index().sort_values("Average_CER"))

    err_h = max(420, len(err) * 34)

    # Build left chart (CER)
    fig_cer = px.bar(
        err.sort_values("Average_CER"),
        x="Average_CER", y="Model",
        orientation="h",
        text=err.sort_values("Average_CER")["Average_CER"].round(4).astype(str),
        color_discrete_sequence=["#f85149"],
        labels={"Average_CER": "CER ↓", "Model": ""},
    )
    fig_cer.update_traces(
        textposition="outside",
        textfont=dict(size=10, color="#c9d1d9"),
        cliponaxis=False,
        marker_color="#f85149",
        name="CER",
    )
    fig_cer.update_layout(**clayout(
        height=err_h,
        showlegend=False,
        title=dict(text="Character Error Rate (CER ↓)", font=dict(size=13, color=FONT_COL), x=0.5),
        xaxis=dict(range=[0, err["Average_CER"].max() * 1.35], gridcolor=GRID_COL,
                   zerolinecolor=GRID_COL),
        yaxis=dict(categoryorder="total ascending", automargin=True,
                   tickfont=dict(size=11)),
        margin=dict(t=40, b=30, l=10, r=80),
    ))

    # Build right chart (WER)
    fig_wer = px.bar(
        err.sort_values("Average_WER"),
        x="Average_WER", y="Model",
        orientation="h",
        text=err.sort_values("Average_WER")["Average_WER"].round(4).astype(str),
        color_discrete_sequence=["#d29922"],
        labels={"Average_WER": "WER ↓", "Model": ""},
    )
    fig_wer.update_traces(
        textposition="outside",
        textfont=dict(size=10, color="#c9d1d9"),
        cliponaxis=False,
        marker_color="#d29922",
        name="WER",
    )
    fig_wer.update_layout(**clayout(
        height=err_h,
        showlegend=False,
        title=dict(text="Word Error Rate (WER ↓)", font=dict(size=13, color=FONT_COL), x=0.5),
        xaxis=dict(range=[0, err["Average_WER"].max() * 1.35], gridcolor=GRID_COL,
                   zerolinecolor=GRID_COL),
        yaxis=dict(categoryorder="total ascending", automargin=True,
                   tickfont=dict(size=11)),
        margin=dict(t=40, b=30, l=10, r=80),
    ))

    col_cer, col_wer = st.columns(2)
    with col_cer:
        st.plotly_chart(fig_cer, use_container_width=True)
    with col_wer:
        st.plotly_chart(fig_wer, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: RANKINGS
# ══════════════════════════════════════════════════════════════════════════════
elif "Rankings" in page:
    st.markdown("# 🏅 Rankings")
    st.markdown("""<div class='info-box'>
        Default ranking is by <b>Scaled Accuracy ↑</b>.
        Use the controls to change the sort metric, filter entity types, or switch to
        composite mode. The table always shows: Rank · Model · Entity Type ·
        Scaled Accuracy · Cost · Latency · CER · WER.
    </div>""", unsafe_allow_html=True)

    ctrl1, ctrl2, ctrl3 = st.columns([2, 2, 1])
    with ctrl1:
        rank_opts = [c for c in ["Scaled Accuracy","Accuracy_Percent","Average_CER",
                                  "Average_WER","Cost","Latency","Exact_Match_Rate",
                                  "Valid_JSON_Rate"] if c in df.columns]
        rank_by = st.selectbox("Rank by", rank_opts)
    with ctrl2:
        all_et  = sorted(df["Entity_Type"].unique()) if "Entity_Type" in df.columns else []
        rank_et = st.multiselect("Entity Type filter", all_et, default=all_et, key="rank_et")
    with ctrl3:
        top_n = st.number_input("Top N", 5, 300, min(60, len(df)), step=5)

    lower_is_better = rank_by in ["Average_CER", "Average_WER", "Cost", "Latency"]
    direction_txt = "↓ lower = better" if lower_is_better else "↑ higher = better"

    rank_df = df[df["Entity_Type"].isin(rank_et)] if rank_et and "Entity_Type" in df.columns else df.copy()
    agg_map = {c: "mean" for c in ["Scaled Accuracy","Accuracy_Percent","Average_CER",
                                    "Average_WER","Exact_Match_Rate","Valid_JSON_Rate",
                                    "Cost","Latency"] if c in rank_df.columns}
    numeric_cols = rank_df.select_dtypes(include=[np.number]).columns.tolist()
    agg_map = {c: "mean" for c in agg_map.keys() if c in numeric_cols}
    rank_df_clean = rank_df[["Model", "Entity_Type"] + list(agg_map.keys())].copy()

    ranked = (rank_df_clean.groupby(["Model","Entity_Type"], as_index=False)
                    .agg(agg_map)
                    .sort_values(rank_by, ascending=lower_is_better)
                    .head(int(top_n))
                    .reset_index(drop=True))
    ranked.insert(0, "Rank", range(1, len(ranked)+1))

    st.markdown(f"<div class='sec-label'>{rank_by.replace('_',' ')} — {direction_txt}</div>",
                unsafe_allow_html=True)

    rc = ranked.sort_values(rank_by, ascending=lower_is_better)
    rc["_label"] = rc["Model"].str[:20] + "  ·  " + rc["Entity_Type"].str[:15]

    rank_h = max(520, len(rc) * 32)
    lm2 = min(int(rc["_label"].str.len().max() * 8), 420)
    x_max2 = rc[rank_by].max() * (1.22 if not lower_is_better else 1)

    fig_rank = px.bar(
        rc, x=rank_by, y="_label", orientation="h",
        color="Entity_Type",
        color_discrete_sequence=ACCENT,
        text=rc[rank_by].round(3).astype(str),
        hover_data={"_label": False,
                    **{c: ":.3f" for c in ["Scaled Accuracy","Cost","Latency","Average_CER"]
                       if c in rc.columns}},
        labels={rank_by: rank_by.replace("_"," "), "_label": ""},
    )
    fig_rank.update_traces(
        textposition="outside", textfont=dict(size=10, color="#c9d1d9"), cliponaxis=False)
    fig_rank.update_layout(**clayout(
        height=rank_h,
        xaxis=dict(range=[0, x_max2] if not lower_is_better else None,
                   title=rank_by.replace("_"," "), gridcolor=GRID_COL),
        yaxis=dict(categoryorder="total ascending" if not lower_is_better else "total descending",
                   title="", tickfont=dict(size=11), automargin=True),
        margin=dict(t=20, b=40, l=lm2, r=120),
        legend=dict(orientation="v", x=1.01, y=1, xanchor="left",
                    bgcolor="rgba(13,17,23,0.9)",
                    bordercolor="rgba(255,255,255,0.12)", borderwidth=1),
    ))
    st.plotly_chart(fig_rank, use_container_width=True)

    st.markdown("<div class='sec-label'>Rankings Table  ·  Scaled Accuracy · Cost (¢) · Latency (s) · CER · WER</div>",
                unsafe_allow_html=True)

    disp_cols_ordered = ["Rank","Model","Entity_Type"]
    core_show = ["Scaled Accuracy","Accuracy_Percent","Cost","Latency",
                 "Average_CER","Average_WER","Valid_JSON_Rate","Exact_Match_Rate"]
    disp_cols_ordered += [c for c in core_show if c in ranked.columns]

    disp = ranked[disp_cols_ordered].copy()
    # Convert cost to cents for display
    if "Cost" in disp.columns:
        disp["Cost_cents"] = (disp["Cost"] * 100).round(2)
    for col in ["Scaled Accuracy","Accuracy_Percent","Exact_Match_Rate","Valid_JSON_Rate"]:
        if col in disp.columns:
            disp[col] = disp[col].round(2)
    for col in ["Average_CER","Average_WER"]:
        if col in disp.columns:
            disp[col] = disp[col].round(4)
    for col in ["Latency"]:
        if col in disp.columns:
            disp[col] = disp[col].round(2)

    # Replace original Cost with cents version in display
    if "Cost" in disp.columns and "Cost_cents" in disp.columns:
        disp = disp.drop(columns=["Cost"])
        disp = disp.rename(columns={"Cost_cents": "Cost (¢)"})

    col_cfg = {
        "Rank":            st.column_config.NumberColumn("Rank", width="small"),
        "Model":           st.column_config.TextColumn("Model", width="medium"),
        "Entity_Type":     st.column_config.TextColumn("Entity Type", width="medium"),
        "Scaled Accuracy": st.column_config.ProgressColumn(
            "Scaled Accuracy (%)", min_value=0, max_value=100, format="%.2f"),
        "Accuracy_Percent":st.column_config.ProgressColumn(
            "Raw Accuracy (%)",    min_value=0, max_value=100, format="%.2f"),
        "Cost (¢)":        st.column_config.NumberColumn("Cost (¢)", format="¢%.2f"),
        "Latency":         st.column_config.NumberColumn("Latency (s)", format="%.2f s"),
        "Average_CER":     st.column_config.NumberColumn("CER ↓", format="%.4f"),
        "Average_WER":     st.column_config.NumberColumn("WER ↓", format="%.4f"),
        "Valid_JSON_Rate":  st.column_config.ProgressColumn(
            "JSON Rate", min_value=0, max_value=1, format="%.3f"),
        "Exact_Match_Rate":st.column_config.ProgressColumn(
            "Exact Match", min_value=0, max_value=1, format="%.3f"),
    }
    active_cfg = {k: v for k, v in col_cfg.items() if k in disp.columns}

    st.dataframe(
        disp,
        column_config=active_cfg,
        hide_index=True,
        use_container_width=True,
        height=min(700, len(disp)*40 + 50),
    )

    # ── Top 3 podium ──────────────────────────────────────────────────────────
    st.markdown("<div class='sec-label'>🥇 Top 3 Podium</div>", unsafe_allow_html=True)
    medals, medal_colors = ["🥇","🥈","🥉"], ["#e3b341","#8b949e","#cd7f32"]
    pod = st.columns(3)
    for i, (_, row) in enumerate(ranked.head(3).iterrows()):
        acc_v  = safe_val(row, "Scaled Accuracy") or safe_val(row, "Accuracy_Percent") or 0
        cost_v = safe_val(row, "Cost")
        lat_v  = safe_val(row, "Latency")
        cer_v  = safe_val(row, "Average_CER")
        wer_v  = safe_val(row, "Average_WER")
        with pod[i]:
            st.markdown(f"""
            <div style='background:rgba(255,255,255,0.03);
                        border:1px solid {medal_colors[i]}44;
                        border-radius:12px;padding:22px 16px;text-align:center'>
              <div style='font-size:2.2rem'>{medals[i]}</div>
              <div style='font-family:Syne,sans-serif;font-size:0.92rem;font-weight:700;
                          color:#f0f6ff;margin:8px 0 2px;line-height:1.3'>{row["Model"]}</div>
              <div style='font-family:DM Mono,monospace;font-size:0.62rem;color:#556070;
                          margin-bottom:14px'>{row.get("Entity_Type","")}</div>
              <div style='font-family:Syne,sans-serif;font-size:1.9rem;font-weight:800;
                          color:{medal_colors[i]};letter-spacing:-0.03em'>{acc_v:.1f}%</div>
              <div style='font-family:DM Mono,monospace;font-size:0.58rem;color:#556070;
                          margin-bottom:14px'>SCALED ACCURACY</div>
              <div style='display:grid;grid-template-columns:1fr 1fr;gap:6px;font-size:0.7rem'>
                <div style='background:rgba(255,255,255,0.04);border-radius:7px;padding:7px 4px'>
                  <div style='color:#d29922;font-family:DM Mono,monospace;font-size:0.78rem'>
                    {fmt_cost(cost_v)}</div>
                  <div style='color:#556070;font-size:0.58rem;margin-top:2px'>COST</div>
                </div>
                <div style='background:rgba(255,255,255,0.04);border-radius:7px;padding:7px 4px'>
                  <div style='color:#79c0ff;font-family:DM Mono,monospace;font-size:0.78rem'>
                    {fmt_lat(lat_v)}</div>
                  <div style='color:#556070;font-size:0.58rem;margin-top:2px'>LATENCY</div>
                </div>
                <div style='background:rgba(255,255,255,0.04);border-radius:7px;padding:7px 4px'>
                  <div style='color:#f85149;font-family:DM Mono,monospace;font-size:0.78rem'>
                    {f"{cer_v:.4f}" if cer_v is not None else "—"}</div>
                  <div style='color:#556070;font-size:0.58rem;margin-top:2px'>CER</div>
                </div>
                <div style='background:rgba(255,255,255,0.04);border-radius:7px;padding:7px 4px'>
                  <div style='color:#bc8cff;font-family:DM Mono,monospace;font-size:0.78rem'>
                    {f"{wer_v:.4f}" if wer_v is not None else "—"}</div>
                  <div style='color:#556070;font-size:0.58rem;margin-top:2px'>WER</div>
                </div>
              </div>
            </div>""", unsafe_allow_html=True)

    # ── Cost & Latency side charts ────────────────────────────────────────────
    has_cost_r = "Cost" in ranked.columns and ranked["Cost"].notna().any()
    has_lat_r  = "Latency" in ranked.columns and ranked["Latency"].notna().any()

    if has_cost_r or has_lat_r:
        st.markdown("<div class='sec-label'>Cost (¢) & Latency (s) Breakdown</div>",
                    unsafe_allow_html=True)
        cl1, cl2 = st.columns(2)

        if has_cost_r:
            with cl1:
                cd = ranked.dropna(subset=["Cost"]).sort_values("Cost").copy()
                cd["_cost_cents"] = cd["Cost"] * 100
                cd["_lbl"] = cd["Model"].str[:28] + "  ·  " + cd["Entity_Type"]
                fig_c = px.bar(cd, x="_cost_cents", y="_lbl", orientation="h",
                                color="Entity_Type", color_discrete_sequence=ACCENT,
                                text=cd["_cost_cents"].round(2).astype(str) + "¢",
                                labels={"_cost_cents":"Cost (¢)","_lbl":""})
                fig_c.update_traces(textposition="outside", textfont=dict(size=9), cliponaxis=False)
                fig_c.update_layout(**clayout(
                    height=max(300, len(cd)*26),
                    title=dict(text="Cost per 100 docs (¢)", font=dict(size=12, color=FONT_COL)),
                    xaxis=dict(range=[0, cd["_cost_cents"].max()*1.35], gridcolor=GRID_COL),
                    yaxis=dict(categoryorder="total ascending", automargin=True, tickfont=dict(size=10)),
                    margin=dict(t=40,b=30,l=10,r=20), showlegend=False))
                st.plotly_chart(fig_c, use_container_width=True)

        if has_lat_r:
            with cl2:
                ld = ranked.dropna(subset=["Latency"]).sort_values("Latency")
                ld["_lbl"] = ld["Model"].str[:28] + "  ·  " + ld["Entity_Type"]
                fig_l = px.bar(ld, x="Latency", y="_lbl", orientation="h",
                                color="Entity_Type", color_discrete_sequence=ACCENT,
                                text=ld["Latency"].round(1).astype(str)+"s",
                                labels={"Latency":"Latency (s)","_lbl":""})
                fig_l.update_traces(textposition="outside", textfont=dict(size=9), cliponaxis=False)
                fig_l.update_layout(**clayout(
                    height=max(300, len(ld)*26),
                    xaxis=dict(range=[0, ld["Latency"].max()*1.35], gridcolor=GRID_COL),
                    yaxis=dict(categoryorder="total ascending", automargin=True, tickfont=dict(size=10)),
                    margin=dict(t=20,b=30,l=10,r=20), showlegend=False))
                st.plotly_chart(fig_l, use_container_width=True)

    if has_cost_r and has_lat_r:
        st.markdown("<div class='sec-label'>Accuracy · Cost · Latency — 3D View</div>",
                    unsafe_allow_html=True)
        tri = ranked.dropna(subset=[ACC, "Cost", "Latency"]).copy()
        tri["_cost_cents"] = tri["Cost"] * 100
        if not tri.empty:
            fig_tri = px.scatter(
                tri, x="Latency", y=ACC,
                color="_cost_cents", size="_cost_cents",
                size_max=40, hover_name="Model",
                color_continuous_scale=["#3fb950","#e3b341","#f85149"],
                hover_data={"Average_CER":":.4f","Entity_Type":True, "_cost_cents":":.2f"},
                text="Model",
                labels={"Latency":"Latency (s)", ACC:"Accuracy (%)", "_cost_cents":"Cost (¢)"},
            )
            fig_tri.update_traces(textposition="top center", textfont=dict(size=8, color="#8899b8"))
            fig_tri.update_coloraxes(colorbar=dict(
                title="Cost (¢)", tickfont=dict(color=FONT_COL)))
            fig_tri.update_layout(**clayout(
                height=520,
                margin=dict(t=20,b=50,l=20,r=120),
                coloraxis_colorbar=dict(x=1.02),
            ))
            saxes(fig_tri)
            st.plotly_chart(fig_tri, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: SIMULATOR
# ══════════════════════════════════════════════════════════════════════════════
elif "Simulator" in page:
    st.markdown("# 🎯 Model Selection Simulator")
    st.markdown("""<div class='info-box'>
        Adjust weights to define your priorities. Composite score updates instantly.
        Hard constraints filter models before scoring. Cost is shown in cents (¢).
    </div>""", unsafe_allow_html=True)

    st.markdown("<div class='sec-label'>Scoring Weights</div>", unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("**Reward**")
        w_acc  = st.slider("⬆ Accuracy",         0.0, 10.0, 6.0, 0.5)
        w_json = st.slider("⬆ JSON Reliability",  0.0, 10.0, 1.0, 0.5)
    with c2:
        st.markdown("**Penalise**")
        w_cost = st.slider("⬇ Cost",     0.0, 10.0, 3.0, 0.5)
        w_lat  = st.slider("⬇ Latency", 0.0, 10.0, 1.5, 0.5)
        w_cer  = st.slider("⬇ CER",     0.0, 10.0, 2.0, 0.5)
    with c3:
        st.markdown("**Hard Constraints**")
        max_cost_cents = st.number_input("Max cost ¢ (0 = off)",    0.0, 100000.0, 0.0, 5.0)
        max_lat  = st.number_input("Max latency s (0 = off)", 0.0, 600.0,  0.0, 5.0)
        min_acc  = st.number_input("Min accuracy % (0 = off)",0.0, 100.0,  0.0, 1.0)
        use_scaled = st.checkbox("Use Scaled Accuracy", value=True)

    acc_m = "Scaled Accuracy" if (use_scaled and "Scaled Accuracy" in df.columns) else "Accuracy_Percent"
    max_cost_dollars = max_cost_cents / 100.0  # convert constraint back to dollars for filtering

    sd = df.copy()
    if max_cost_cents > 0 and "Cost" in sd.columns:
        sd = sd[sd["Cost"].isna() | (sd["Cost"] <= max_cost_dollars)]
    if max_lat > 0 and "Latency" in sd.columns:
        sd = sd[sd["Latency"].isna() | (sd["Latency"] <= max_lat)]
    if min_acc > 0 and acc_m in sd.columns:
        sd = sd[sd[acc_m] >= min_acc]

    if sd.empty:
        st.error("No models satisfy these constraints — loosen the hard limits.")
        st.stop()

    tw = w_acc + w_cost + w_lat + w_cer + w_json or 1
    score = pd.Series(0.0, index=sd.index)
    if acc_m in sd.columns:
        score += (w_acc/tw)  * minmax_norm(sd[acc_m].fillna(0))
    if "Cost" in sd.columns:
        score -= (w_cost/tw) * minmax_norm(sd["Cost"].fillna(sd["Cost"].max()))
    if "Latency" in sd.columns:
        score -= (w_lat/tw)  * minmax_norm(sd["Latency"].fillna(sd["Latency"].max()))
    if "Average_CER" in sd.columns:
        score -= (w_cer/tw)  * minmax_norm(sd["Average_CER"].fillna(sd["Average_CER"].max()))
    if "Valid_JSON_Rate" in sd.columns:
        score += (w_json/tw) * minmax_norm(sd["Valid_JSON_Rate"].fillna(0))
    sd["Composite_Score"] = (score * 100).round(2)
    sd = sd.sort_values("Composite_Score", ascending=False).reset_index(drop=True)
    sd.insert(0,"Rank", range(1,len(sd)+1))

    w = sd.iloc[0]
    w_acc_v  = safe_val(w, acc_m) or 0
    w_cost_v = safe_val(w, "Cost")
    w_lat_v  = safe_val(w, "Latency")
    st.markdown(f"""
    <div style='background:linear-gradient(135deg,rgba(63,185,80,0.08),rgba(56,139,253,0.06));
                border:1px solid rgba(63,185,80,0.25);border-radius:14px;
                padding:18px 26px;margin:14px 0;display:flex;align-items:center;gap:18px'>
      <div style='font-size:2.4rem'>🏆</div>
      <div>
        <div style='font-family:Syne,sans-serif;font-size:1.15rem;font-weight:800;color:#56d364'>
          {w["Model"]}
          <span style='font-family:DM Mono,monospace;font-size:0.65rem;
                       background:rgba(63,185,80,0.15);border:1px solid rgba(63,185,80,0.3);
                       color:#56d364;border-radius:20px;padding:2px 10px;margin-left:8px'>
            RECOMMENDED
          </span>
        </div>
        <div style='color:#8899b8;font-size:0.83rem;margin-top:4px'>
          {w.get("Entity_Type","")}
          · Score <b style='color:#79c0ff'>{w["Composite_Score"]}</b>
          · Accuracy <b style='color:#79c0ff'>{w_acc_v:.1f}%</b>
          {f"· Cost <b style='color:#d29922'>{fmt_cost(w_cost_v)}</b>" if w_cost_v else ""}
          {f"· Latency <b style='color:#79c0ff'>{fmt_lat(w_lat_v)}</b>" if w_lat_v else ""}
        </div>
      </div>
    </div>""", unsafe_allow_html=True)

    st.markdown("<div class='sec-label'>Composite Score Ranking</div>", unsafe_allow_html=True)
    top20 = sd.head(20).copy()
    top20["_label"] = top20["Model"].str[:32] + "  ·  " + top20["Entity_Type"]
    lm_s = min(int(top20["_label"].str.len().max() * 7.2), 460)
    fig_s = px.bar(
        top20.sort_values("Composite_Score"),
        x="Composite_Score", y="_label", orientation="h",
        color="Composite_Score",
        color_continuous_scale=["#0a1628","#1a3a6e","#388bfd","#3fb950"],
        text=top20.sort_values("Composite_Score")["Composite_Score"].astype(str),
        labels={"Composite_Score":"Composite Score","_label":""},
    )
    fig_s.update_traces(textposition="outside", textfont=dict(size=10), cliponaxis=False)
    fig_s.update_layout(**clayout(
        height=max(420, len(top20)*32),
        coloraxis_showscale=False,
        xaxis=dict(range=[0, top20["Composite_Score"].max()*1.2], gridcolor=GRID_COL),
        yaxis=dict(categoryorder="total ascending", automargin=True, tickfont=dict(size=11)),
        margin=dict(t=20, b=40, l=lm_s, r=80),
        showlegend=False,
    ))
    st.plotly_chart(fig_s, use_container_width=True)

    # Scored table — show cost in cents
    show_c = ["Rank","Model","Entity_Type","Composite_Score", acc_m,
              "Average_CER","Average_WER"] + \
             [c for c in ["Cost","Latency","Valid_JSON_Rate"] if c in sd.columns]
    disp_s = sd[[c for c in show_c if c in sd.columns]].copy()
    if "Cost" in disp_s.columns:
        disp_s["Cost (¢)"] = (disp_s["Cost"] * 100).round(2)
        disp_s = disp_s.drop(columns=["Cost"])
    for col in [acc_m,"Composite_Score"]:
        if col in disp_s.columns: disp_s[col] = disp_s[col].round(2)
    for col in ["Average_CER","Average_WER"]:
        if col in disp_s.columns: disp_s[col] = disp_s[col].round(4)
    for col in ["Latency"]:
        if col in disp_s.columns: disp_s[col] = disp_s[col].round(2)

    s_cfg = {
        "Composite_Score": st.column_config.ProgressColumn(
            "Composite Score", min_value=0, max_value=100, format="%.2f"),
        "Scaled Accuracy": st.column_config.ProgressColumn(
            "Scaled Accuracy", min_value=0, max_value=100, format="%.2f"),
        "Accuracy_Percent":st.column_config.ProgressColumn(
            "Accuracy %", min_value=0, max_value=100, format="%.2f"),
        "Cost (¢)":  st.column_config.NumberColumn("Cost (¢)", format="¢%.2f"),
        "Latency": st.column_config.NumberColumn("Latency (s)", format="%.2f s"),
        "Average_CER": st.column_config.NumberColumn("CER ↓", format="%.4f"),
        "Average_WER": st.column_config.NumberColumn("WER ↓", format="%.4f"),
        "Valid_JSON_Rate": st.column_config.ProgressColumn(
            "JSON Rate", min_value=0, max_value=1, format="%.3f"),
    }
    st.dataframe(disp_s, column_config={k:v for k,v in s_cfg.items() if k in disp_s.columns},
                 hide_index=True, use_container_width=True,
                 height=min(700, len(disp_s)*40+50))

    # Pareto — cost axis in cents
    st.markdown("<div class='sec-label'>Pareto Frontier — Accuracy vs Cost (¢)</div>",
                unsafe_allow_html=True)
    if "Cost" in df.columns and df["Cost"].notna().any():
        par = df.dropna(subset=[acc_m,"Cost"]).sort_values("Cost").reset_index(drop=True).copy()
        par["_cost_cents"] = par["Cost"] * 100
        best_so = -np.inf
        is_par  = []
        for _, row in par.iterrows():
            if row[acc_m] > best_so:
                is_par.append(True); best_so = row[acc_m]
            else:
                is_par.append(False)
        par["Pareto"] = is_par
        fig_p = px.scatter(
            par, x="_cost_cents", y=acc_m,
            color="Pareto", color_discrete_map={True:"#3fb950",False:"#388bfd"},
            hover_name="Model",
            hover_data={"Entity_Type":True,"Latency":":.1f","Average_CER":":.4f","_cost_cents":":.2f"},
            symbol="Entity_Type",
            symbol_sequence=["circle","diamond","square","cross","x"],
            labels={"_cost_cents":"Cost (¢)", acc_m:"Accuracy (%)"},
        )
        ppts = par[par["Pareto"]].sort_values("_cost_cents")
        fig_p.add_trace(go.Scatter(x=ppts["_cost_cents"], y=ppts[acc_m],
                                    mode="lines", name="Pareto frontier",
                                    line=dict(color="#3fb950", dash="dot", width=1.5)))
        for _, r in ppts.iterrows():
            fig_p.add_annotation(x=r["_cost_cents"], y=r[acc_m], text=r["Model"][:18],
                                  showarrow=False, yshift=13, font=dict(size=9, color="#56d364"))
        fig_p.update_layout(**clayout(height=500,
                                       xaxis_title="Cost (¢)", yaxis_title="Accuracy (%)"))
        saxes(fig_p)
        st.plotly_chart(fig_p, use_container_width=True)

    # Budget & latency tables — budget in cents
    c_b, c_l = st.columns(2)
    with c_b:
        st.markdown("<div class='sec-label'>Best Model at Each Budget</div>",
                    unsafe_allow_html=True)
        if "Cost" in df.columns and df["Cost"].notna().any():
            brows = []
            # Budget thresholds in cents → convert to dollars for filtering
            for b_cents in [1, 2, 5, 10, 25, 50, 100, 200, 500]:
                b_dollars = b_cents / 100.0
                el = df[df["Cost"] <= b_dollars]
                if not el.empty:
                    bst = el.loc[el[acc_m].idxmax()]
                    brows.append({
                        "Budget": f"≤ ¢{b_cents}",
                        "Model": bst["Model"],
                        "Accuracy %": round(bst.get(acc_m,0),2),
                        "Cost (¢)": round(bst.get("Cost",0)*100, 2),
                        "Latency (s)": fmt_lat(safe_val(bst,"Latency")),
                        "CER": round(bst.get("Average_CER",0),4),
                    })
            if brows: st.dataframe(pd.DataFrame(brows), hide_index=True, use_container_width=True)
        else:
            st.info("No Cost column.")
    with c_l:
        st.markdown("<div class='sec-label'>Best Model at Each Latency Cap</div>",
                    unsafe_allow_html=True)
        if "Latency" in df.columns and df["Latency"].notna().any():
            lrows = []
            for cap in [5,10,20,30,45,60,90,120,200]:
                el = df[df["Latency"]<=cap]
                if not el.empty:
                    bst = el.loc[el[acc_m].idxmax()]
                    lrows.append({
                        "Cap": f"≤ {cap}s",
                        "Model": bst["Model"],
                        "Accuracy %": round(bst.get(acc_m,0),2),
                        "Latency (s)": round(bst.get("Latency",0),1),
                        "Cost (¢)": fmt_cost(safe_val(bst,"Cost")),
                        "CER": round(bst.get("Average_CER",0),4),
                    })
            if lrows: st.dataframe(pd.DataFrame(lrows), hide_index=True, use_container_width=True)
        else:
            st.info("No Latency column.")


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: COMPARE
# ══════════════════════════════════════════════════════════════════════════════
elif "Compare" in page:
    st.markdown("# 🔍 Deep Comparison")

    c1, c2 = st.columns(2)
    with c1:
        all_m  = sorted(df["Model"].unique())
        sel_m  = st.multiselect("Models", all_m,
                                 default=all_m[:min(6, len(all_m))])
    with c2:
        all_et = sorted(df["Entity_Type"].unique()) if "Entity_Type" in df.columns else []
        sel_e  = st.multiselect("Entity Types", all_et, default=all_et)

    flt = df[df["Model"].isin(sel_m)]
    if sel_e and "Entity_Type" in flt.columns:
        flt = flt[flt["Entity_Type"].isin(sel_e)]
    if flt.empty:
        st.warning("No data for this selection.")
        st.stop()

    # Radar
    st.markdown("<div class='sec-label'>Multi-Metric Radar  ·  normalised 0→1  ·  higher = better</div>",
                unsafe_allow_html=True)
    r_cols = [c for c in [ACC,"Average_CER","Average_WER","Exact_Match_Rate","Valid_JSON_Rate"]
              if c in flt.columns]
    fig_r = go.Figure()
    for i, ((m,et), grp) in enumerate(flt.groupby(["Model","Entity_Type"])):
        vals = []
        for col in r_cols:
            v = grp[col].mean()
            if col in ["Average_CER","Average_WER"]: v = max(0, 1-v)
            elif col in ["Scaled Accuracy","Accuracy_Percent","Exact_Match_Rate"]:
                v = v/100 if v > 1 else v
            vals.append(round(v,4))
        lbl = [c.replace("Average_","").replace("_"," ") for c in r_cols]
        fig_r.add_trace(go.Scatterpolar(
            r=vals+[vals[0]], theta=lbl+[lbl[0]], fill="toself",
            name=f"{m} · {et}", line_color=ACCENT[i%len(ACCENT)], opacity=0.72))
    fig_r.update_layout(
        polar=dict(bgcolor=CHART_BG,
                   radialaxis=dict(visible=True,range=[0,1],gridcolor=GRID_COL,color="#556070"),
                   angularaxis=dict(gridcolor=GRID_COL, color=FONT_COL)),
        paper_bgcolor=CHART_PAPER, font=dict(color=FONT_COL, family="DM Sans"),
        height=500, margin=dict(t=40,b=20,l=40,r=40),
        legend=dict(bgcolor="rgba(13,17,23,0.9)", bordercolor="rgba(255,255,255,0.1)", borderwidth=1))
    st.plotly_chart(fig_r, use_container_width=True)

    # Side-by-side table
    st.markdown("<div class='sec-label'>Side-by-Side Metrics Table</div>", unsafe_allow_html=True)
    agg_c = {c:"mean" for c in [ACC,"Average_CER","Average_WER","Exact_Match_Rate",
                                  "Valid_JSON_Rate","Cost","Latency"] if c in flt.columns}
    comp = (flt.groupby(["Model","Entity_Type"]).agg(agg_c)
              .reset_index().sort_values(ACC, ascending=False).round(4))
    # Show cost in cents
    if "Cost" in comp.columns:
        comp["Cost (¢)"] = (comp["Cost"] * 100).round(2)
        comp = comp.drop(columns=["Cost"])
    st.dataframe(comp, hide_index=True, use_container_width=True)

    # CER heatmap
    st.markdown("<div class='sec-label'>CER Heatmap  ·  Model × Entity Type</div>",
                unsafe_allow_html=True)
    if "Average_CER" in flt.columns and "Entity_Type" in flt.columns:
        heat = flt.groupby(["Model","Entity_Type"])["Average_CER"].mean().reset_index()
        hp   = heat.pivot(index="Model", columns="Entity_Type", values="Average_CER")
        fig_h = go.Figure(go.Heatmap(
            z=hp.values, x=hp.columns.tolist(), y=hp.index.tolist(),
            colorscale=[[0,"#0d2137"],[0.35,"#1f6feb"],[0.7,"#d29922"],[1,"#f85149"]],
            text=np.round(hp.values,4), texttemplate="%{text}",
            hovertemplate="Model: %{y}<br>Entity: %{x}<br>CER: %{z:.4f}<extra></extra>",
            colorbar=dict(tickfont=dict(color=FONT_COL))))
        fig_h.update_layout(**clayout(height=max(260,len(hp)*42),
                                       margin=dict(t=20,b=60,l=10,r=20)))
        st.plotly_chart(fig_h, use_container_width=True)

    # Accuracy vs Latency
    if "Latency" in flt.columns and flt["Latency"].notna().any():
        st.markdown("<div class='sec-label'>Accuracy vs Latency (s)</div>", unsafe_allow_html=True)
        fig_al = px.scatter(
            flt.dropna(subset=["Latency",ACC]),
            x="Latency", y=ACC, color="Entity_Type",
            size="Average_CER" if "Average_CER" in flt.columns else None,
            size_max=28, hover_name="Model",
            color_discrete_sequence=ACCENT, text="Model",
            labels={"Latency":"Latency (s)", ACC:"Accuracy (%)"},
        )
        fig_al.update_traces(textposition="top center", textfont=dict(size=8, color="#8899b8"))
        fig_al.update_layout(**clayout(height=430,
                                        xaxis_title="Latency (s)", yaxis_title="Accuracy (%)"))
        saxes(fig_al)
        st.plotly_chart(fig_al, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE: EXPORT
# ══════════════════════════════════════════════════════════════════════════════
elif "Export" in page:
    st.markdown("# 📤 Export")

    st.markdown("<div class='sec-label'>Current Filtered Dataset</div>", unsafe_allow_html=True)
    # Show cost in cents in the display df
    export_display = df.round(4).copy()
    if "Cost" in export_display.columns:
        export_display["Cost (¢)"] = (export_display["Cost"] * 100).round(4)
    st.dataframe(export_display, hide_index=True, use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        st.download_button("⬇ Download filtered CSV",
                            df.to_csv(index=False),
                            "ocr_eval_filtered.csv","text/csv",
                            use_container_width=True)
    with c2:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            df.to_excel(w, sheet_name="Filtered", index=False)
        st.download_button("⬇ Download filtered Excel",
                            buf.getvalue(),"ocr_eval_filtered.xlsx",
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True)

    st.markdown("---")
    st.markdown("<div class='sec-label'>Custom Scored Export  ·  set weights → download</div>",
                unsafe_allow_html=True)
    cc1, cc2, cc3 = st.columns(3)
    with cc1:
        ew_acc  = st.slider("⬆ Accuracy",  0.0,10.0,6.0, key="ex_acc")
        ew_json = st.slider("⬆ JSON Rate", 0.0,10.0,1.0, key="ex_json")
    with cc2:
        ew_cost = st.slider("⬇ Cost",    0.0,10.0,3.0, key="ex_cost")
        ew_cer  = st.slider("⬇ CER",     0.0,10.0,2.0, key="ex_cer")
    with cc3:
        ew_lat  = st.slider("⬇ Latency", 0.0,10.0,1.5, key="ex_lat")

    exp = df.copy()
    tw2 = ew_acc+ew_cost+ew_lat+ew_cer+ew_json or 1
    sc2 = pd.Series(0.0, index=exp.index)
    if ACC in exp.columns:            sc2 += (ew_acc/tw2)  * minmax_norm(exp[ACC].fillna(0))
    if "Cost" in exp.columns:         sc2 -= (ew_cost/tw2) * minmax_norm(exp["Cost"].fillna(exp["Cost"].max()))
    if "Latency" in exp.columns:      sc2 -= (ew_lat/tw2)  * minmax_norm(exp["Latency"].fillna(exp["Latency"].max()))
    if "Average_CER" in exp.columns:  sc2 -= (ew_cer/tw2)  * minmax_norm(exp["Average_CER"].fillna(exp["Average_CER"].max()))
    if "Valid_JSON_Rate" in exp.columns: sc2 += (ew_json/tw2) * minmax_norm(exp["Valid_JSON_Rate"].fillna(0))
    exp["Composite_Score"] = (sc2*100).round(2)
    exp = exp.sort_values("Composite_Score", ascending=False).reset_index(drop=True)
    exp.insert(0,"Rank", range(1,len(exp)+1))

    exp_display = exp.round(4).copy()
    if "Cost" in exp_display.columns:
        exp_display["Cost (¢)"] = (exp_display["Cost"] * 100).round(4)
    st.dataframe(exp_display, hide_index=True, use_container_width=True)
    st.download_button("⬇ Download scored CSV",
                        exp.to_csv(index=False),
                        "ocr_eval_scored.csv","text/csv",
                        use_container_width=True)