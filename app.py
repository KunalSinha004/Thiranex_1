"""
Sales & Revenue Analysis Dashboard
===================================
A premium, interactive Streamlit dashboard for analysing sales data
imported from CSV, Excel, or SQLite.  Features include:

- Auto-detection of column semantics
- Interactive sidebar filters / slicers
- Animated KPI cards with MoM growth indicators
- Revenue trend (daily / weekly / monthly)
- Top-performing products, category mix, regional split, channel comparison
- Cumulative revenue tracker
- Filterable data preview with CSV export
"""

from __future__ import annotations

import datetime as dt
import io
import sqlite3
from dataclasses import dataclass
from typing import Optional

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ──────────────────────────── Design tokens ────────────────────────────

PALETTE = {
    "purple":   "#7C3AED",
    "indigo":   "#6366F1",
    "cyan":     "#06B6D4",
    "emerald":  "#10B981",
    "rose":     "#F43F5E",
    "amber":    "#F59E0B",
    "slate50":  "#F8FAFC",
    "slate200": "#E2E8F0",
    "slate400": "#94A3B8",
    "slate700": "#334155",
    "slate800": "#1E293B",
    "slate900": "#0F172A",
}

# Consistent colour sequence used across all charts
CHART_COLORS = [
    "#7C3AED", "#06B6D4", "#10B981", "#F59E0B", "#F43F5E",
    "#6366F1", "#EC4899", "#14B8A6", "#EF4444", "#8B5CF6",
    "#3B82F6", "#84CC16", "#F97316", "#22D3EE", "#A78BFA",
]

PLOTLY_LAYOUT = dict(
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="rgba(0,0,0,0)",
    font_color=PALETTE["slate200"],
    font_family="Inter, system-ui, sans-serif",
    margin=dict(l=40, r=20, t=40, b=40),
    legend=dict(
        bgcolor="rgba(30,41,59,.6)",
        bordercolor="rgba(148,163,184,.2)",
        borderwidth=1,
        font_size=11,
    ),
    colorway=CHART_COLORS,
)

# ──────────────────────── Custom CSS injection ─────────────────────────

CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');

/* Global font */
html, body, [class*="css"] {
    font-family: 'Inter', system-ui, -apple-system, sans-serif !important;
}

/* KPI cards */
div[data-testid="stMetric"] {
    background: linear-gradient(135deg, rgba(124,58,237,.12) 0%, rgba(99,102,241,.08) 100%);
    border: 1px solid rgba(124,58,237,.25);
    border-radius: 14px;
    padding: 18px 22px;
    backdrop-filter: blur(12px);
    transition: transform .2s ease, box-shadow .2s ease;
}
div[data-testid="stMetric"]:hover {
    transform: translateY(-3px);
    box-shadow: 0 8px 30px rgba(124,58,237,.2);
}
div[data-testid="stMetric"] label {
    color: #94A3B8 !important;
    font-weight: 500 !important;
    font-size: .82rem !important;
    text-transform: uppercase;
    letter-spacing: .06em;
}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    font-weight: 700 !important;
    font-size: 1.6rem !important;
    background: linear-gradient(90deg, #7C3AED, #06B6D4);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
}

/* Sidebar polish */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0F172A 0%, #1a1f3a 100%) !important;
    border-right: 1px solid rgba(124,58,237,.25);
}
section[data-testid="stSidebar"] .stRadio > label,
section[data-testid="stSidebar"] .stSelectbox > label,
section[data-testid="stSidebar"] .stMultiSelect > label {
    color: #CBD5E1 !important;
    font-weight: 500 !important;
}

/* Section headers */
.dashboard-header {
    background: linear-gradient(90deg, rgba(124,58,237,.15), rgba(6,182,212,.1));
    border-left: 4px solid #7C3AED;
    padding: 10px 18px;
    border-radius: 0 10px 10px 0;
    margin: 24px 0 12px;
    font-weight: 600;
    letter-spacing: .02em;
}

/* Tabs styling */
button[data-baseweb="tab"] {
    font-weight: 600 !important;
    font-size: .9rem !important;
}

/* Scrollbar */
::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: #334155; border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: #475569; }

/* Animated gradient border for the hero banner */
.hero-banner {
    background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
    border: 1px solid transparent;
    border-image: linear-gradient(135deg, #7C3AED, #06B6D4, #10B981) 1;
    border-radius: 16px;
    padding: 28px 32px;
    margin-bottom: 28px;
    text-align: center;
}
.hero-banner h1 {
    background: linear-gradient(90deg, #7C3AED, #06B6D4);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    font-size: 2.2rem;
    font-weight: 800;
    margin: 0 0 6px;
}
.hero-banner p {
    color: #94A3B8;
    font-size: .95rem;
    margin: 0;
}
</style>
"""

# ──────────────────────────── Data helpers ─────────────────────────────


@dataclass(frozen=True)
class ColumnMap:
    date: str
    product: str
    quantity: str
    unit_price: Optional[str]
    revenue: Optional[str]
    discount: Optional[str]
    order_id: Optional[str]
    category: Optional[str]
    region: Optional[str]
    channel: Optional[str]


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _guess_col(df: pd.DataFrame, candidates: list[str]) -> Optional[str]:
    cols = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        key = cand.lower().strip()
        if key in cols:
            return cols[key]
    for c in df.columns:
        cl = c.lower().strip()
        if any(token in cl for token in candidates):
            return c
    return None


def _make_default_map(df: pd.DataFrame) -> ColumnMap:
    date = _guess_col(df, ["order_date", "date", "invoice_date", "created_at"])
    product = _guess_col(df, ["product", "product_name", "item", "sku"])
    quantity = _guess_col(df, ["quantity", "qty", "units", "items"])
    unit_price = _guess_col(df, ["unit_price", "price", "unitprice", "sale_price"])
    revenue = _guess_col(df, ["revenue", "sales", "amount", "total", "line_total"])
    discount = _guess_col(df, ["discount", "discount_amount", "disc"])
    order_id = _guess_col(df, ["order_id", "invoice_id", "transaction_id", "bill_no"])
    category = _guess_col(df, ["category", "product_category"])
    region = _guess_col(df, ["region", "state", "area", "territory"])
    channel = _guess_col(df, ["channel", "source", "sales_channel"])

    return ColumnMap(
        date=date or "",
        product=product or "",
        quantity=quantity or "",
        unit_price=unit_price,
        revenue=revenue,
        discount=discount,
        order_id=order_id,
        category=category,
        region=region,
        channel=channel,
    )


def _coerce_date(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce", utc=False).dt.date


def _to_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return series
    return pd.to_numeric(series.astype(str).str.replace(",", "", regex=False), errors="coerce")


# ───── Loaders ─────

def _load_csv(file_bytes: bytes) -> pd.DataFrame:
    return pd.read_csv(io.BytesIO(file_bytes))


def _load_excel(file_bytes: bytes, sheet_name: Optional[str]) -> pd.DataFrame:
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    chosen = sheet_name or (xls.sheet_names[0] if xls.sheet_names else None)
    if chosen is None:
        return pd.DataFrame()
    return pd.read_excel(xls, sheet_name=chosen)


def _load_sqlite(db_path: str, table_or_query: str, is_query: bool) -> pd.DataFrame:
    with sqlite3.connect(db_path) as conn:
        if is_query:
            return pd.read_sql_query(table_or_query, conn)
        return pd.read_sql_query(f"SELECT * FROM {table_or_query}", conn)


# ───── Metric engine ─────

def _compute_metrics(df: pd.DataFrame, cmap: ColumnMap) -> tuple[pd.DataFrame, dict]:
    df = df.copy()

    df[cmap.date] = _coerce_date(df[cmap.date])
    df[cmap.quantity] = _to_numeric(df[cmap.quantity]).fillna(0)

    if cmap.discount and cmap.discount in df.columns:
        df[cmap.discount] = _to_numeric(df[cmap.discount]).fillna(0)
    else:
        cmap = ColumnMap(**{**cmap.__dict__, "discount": None})

    if cmap.revenue and cmap.revenue in df.columns:
        df["_revenue"] = _to_numeric(df[cmap.revenue]).fillna(0)
        if cmap.discount:
            df["_revenue"] = (df["_revenue"] - df[cmap.discount]).clip(lower=0)
    else:
        if not (cmap.unit_price and cmap.unit_price in df.columns):
            raise ValueError("Need either a revenue column or a unit_price column to compute revenue.")
        df[cmap.unit_price] = _to_numeric(df[cmap.unit_price]).fillna(0)
        df["_revenue"] = df[cmap.quantity] * df[cmap.unit_price]
        if cmap.discount:
            df["_revenue"] = (df["_revenue"] - df[cmap.discount]).clip(lower=0)

    df["_product"] = df[cmap.product].astype(str)

    kpis: dict[str, float | int] = {}
    kpis["Total Units Sold"] = int(df[cmap.quantity].sum())
    kpis["Total Revenue"] = float(df["_revenue"].sum())

    if cmap.order_id and cmap.order_id in df.columns:
        orders = df[cmap.order_id].nunique(dropna=True)
        kpis["Orders"] = int(orders)
        kpis["Avg Order Value"] = float(kpis["Total Revenue"] / orders) if orders else 0.0

    if cmap.category and cmap.category in df.columns:
        kpis["Categories"] = int(df[cmap.category].nunique(dropna=True))
    if cmap.region and cmap.region in df.columns:
        kpis["Regions"] = int(df[cmap.region].nunique(dropna=True))

    return df, kpis


# ──────────────────────────── Sidebar ──────────────────────────────────

def _sidebar_filters(df: pd.DataFrame, cmap: ColumnMap) -> pd.DataFrame:
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 🎛️ Filters & Slicers")

    clean = df.dropna(subset=[cmap.date]).copy()
    if clean.empty:
        st.sidebar.info("No valid dates found after parsing.")
        return df.iloc[0:0].copy()

    min_d = clean[cmap.date].min()
    max_d = clean[cmap.date].max()
    date_range = st.sidebar.date_input("📅 Date range", value=(min_d, max_d), min_value=min_d, max_value=max_d)
    if isinstance(date_range, tuple) and len(date_range) == 2:
        start_d, end_d = date_range
    else:
        start_d, end_d = min_d, max_d
    df = df[(df[cmap.date] >= start_d) & (df[cmap.date] <= end_d)]

    product_vals = sorted(df["_product"].dropna().unique().tolist())
    selected_products = st.sidebar.multiselect(
        "📦 Products",
        options=product_vals,
        default=product_vals[:min(20, len(product_vals))],
    )
    if selected_products:
        df = df[df["_product"].isin(selected_products)]

    for label, col, icon in [
        ("Category", cmap.category, "🏷️"),
        ("Region", cmap.region, "🌍"),
        ("Channel", cmap.channel, "📡"),
    ]:
        if col and col in df.columns:
            vals = sorted(df[col].dropna().astype(str).unique().tolist())
            selected = st.sidebar.multiselect(f"{icon} {label}", options=vals)
            if selected:
                df = df[df[col].astype(str).isin(selected)]

    return df


# ──────────────────────────── Chart helpers ────────────────────────────

def _apply_layout(fig: go.Figure, **kw) -> go.Figure:
    layout = {**PLOTLY_LAYOUT, **kw}
    fig.update_layout(**layout)
    fig.update_xaxes(showgrid=True, gridcolor="rgba(148,163,184,.1)")
    fig.update_yaxes(showgrid=True, gridcolor="rgba(148,163,184,.1)")
    return fig


def _fmt_currency(x: float) -> str:
    if abs(x) >= 1_000_000:
        return f"${x / 1_000_000:,.1f}M"
    if abs(x) >= 1_000:
        return f"${x / 1_000:,.1f}K"
    return f"${x:,.2f}"


def _fmt_number(x: float) -> str:
    if abs(x) >= 1_000_000:
        return f"{x / 1_000_000:,.1f}M"
    if abs(x) >= 1_000:
        return f"{x / 1_000:,.1f}K"
    return f"{int(x):,}"


def _section_header(text: str) -> None:
    st.markdown(f'<div class="dashboard-header">{text}</div>', unsafe_allow_html=True)


# ──────────────────────────── Main ─────────────────────────────────────

def main() -> None:
    st.set_page_config(
        page_title="Sales & Revenue Dashboard",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

    # ── Hero banner ──
    st.markdown(
        """
        <div class="hero-banner">
            <h1>📊 Sales & Revenue Dashboard</h1>
            <p>Import your data · Explore interactive KPIs · Discover revenue trends & top products</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ── Sidebar: Import ──
    st.sidebar.markdown("## 📂 Data Import")

    with st.sidebar.expander("ℹ️ Required columns", expanded=False):
        st.markdown(
            """
**Minimum**: Date, Product, Quantity, and either Revenue *or* Unit Price.

**Optional** (richer analysis): category, region, channel, order_id, discount.
            """.strip()
        )

    source = st.sidebar.radio(
        "Source",
        ["Upload CSV", "Upload Excel", "SQLite database"],
        index=0,
        label_visibility="collapsed",
    )

    raw_df: Optional[pd.DataFrame] = None
    load_error: Optional[str] = None

    try:
        if source == "Upload CSV":
            file = st.sidebar.file_uploader("CSV file", type=["csv"])
            if file is not None:
                raw_df = _load_csv(file.getvalue())

        elif source == "Upload Excel":
            file = st.sidebar.file_uploader("Excel file", type=["xlsx", "xls"])
            if file is not None:
                xls = pd.ExcelFile(io.BytesIO(file.getvalue()))
                sheet = (
                    st.sidebar.selectbox("Sheet", options=xls.sheet_names, index=0)
                    if xls.sheet_names
                    else None
                )
                raw_df = pd.read_excel(xls, sheet_name=sheet)

        else:
            db_path = st.sidebar.text_input("SQLite DB path", value="")
            is_query = st.sidebar.toggle("Use custom SQL query", value=False)
            table_or_query = st.sidebar.text_area(
                "Table name" if not is_query else "SQL query", value=""
            )
            if db_path and table_or_query:
                raw_df = _load_sqlite(db_path, table_or_query, is_query=is_query)

    except Exception as e:  # noqa: BLE001
        load_error = str(e)

    # ── Sample-data fallback ──
    if raw_df is None and not load_error:
        st.info("Upload a file from the sidebar, or click below to explore with sample data.")
        if st.button("🚀  Load sample data", type="primary"):
            raw_df = pd.read_csv("data/sample_sales.csv")
        else:
            return

    if load_error:
        st.error(f"Could not load data: {load_error}")
        return

    if raw_df is None:
        return

    raw_df = _normalize_columns(raw_df)
    if raw_df.empty:
        st.warning("Loaded dataset is empty.")
        return

    # ── Column mapping ──
    _section_header("🗂️  Column Mapping")

    cmap0 = _make_default_map(raw_df)
    cols = [""] + raw_df.columns.tolist()

    with st.expander("Map your columns (auto-detected — adjust if needed)", expanded=False):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            date_col = st.selectbox(
                "Date column", options=cols,
                index=cols.index(cmap0.date) if cmap0.date in cols else 0,
            )
            order_id_col = st.selectbox(
                "Order ID (optional)", options=cols,
                index=cols.index(cmap0.order_id) if cmap0.order_id and cmap0.order_id in cols else 0,
            )
            category_col = st.selectbox(
                "Category (optional)", options=cols,
                index=cols.index(cmap0.category) if cmap0.category and cmap0.category in cols else 0,
            )
        with c2:
            product_col = st.selectbox(
                "Product column", options=cols,
                index=cols.index(cmap0.product) if cmap0.product in cols else 0,
            )
            region_col = st.selectbox(
                "Region (optional)", options=cols,
                index=cols.index(cmap0.region) if cmap0.region and cmap0.region in cols else 0,
            )
            channel_col = st.selectbox(
                "Channel (optional)", options=cols,
                index=cols.index(cmap0.channel) if cmap0.channel and cmap0.channel in cols else 0,
            )
        with c3:
            qty_col = st.selectbox(
                "Quantity column", options=cols,
                index=cols.index(cmap0.quantity) if cmap0.quantity in cols else 0,
            )
            unit_price_col = st.selectbox(
                "Unit Price (optional if Revenue provided)", options=cols,
                index=cols.index(cmap0.unit_price) if cmap0.unit_price and cmap0.unit_price in cols else 0,
            )
        with c4:
            revenue_col = st.selectbox(
                "Revenue (optional if Unit Price provided)", options=cols,
                index=cols.index(cmap0.revenue) if cmap0.revenue and cmap0.revenue in cols else 0,
            )
            discount_col = st.selectbox(
                "Discount (optional)", options=cols,
                index=cols.index(cmap0.discount) if cmap0.discount and cmap0.discount in cols else 0,
            )

    # Use detected defaults or user overrides
    date_col = date_col if "date_col" in dir() and date_col else cmap0.date
    product_col = product_col if "product_col" in dir() and product_col else cmap0.product
    qty_col = qty_col if "qty_col" in dir() and qty_col else cmap0.quantity

    required_missing = [
        k for k, v in {"date": date_col, "product": product_col, "quantity": qty_col}.items() if not v
    ]
    if required_missing:
        st.warning(f"Please choose required columns: {', '.join(required_missing)}.")
        st.dataframe(raw_df.head(50), use_container_width=True)
        return

    cmap = ColumnMap(
        date=date_col,
        product=product_col,
        quantity=qty_col,
        unit_price=unit_price_col if "unit_price_col" in dir() else cmap0.unit_price or None,
        revenue=revenue_col if "revenue_col" in dir() else cmap0.revenue or None,
        discount=discount_col if "discount_col" in dir() else cmap0.discount or None,
        order_id=order_id_col if "order_id_col" in dir() else cmap0.order_id or None,
        category=category_col if "category_col" in dir() else cmap0.category or None,
        region=region_col if "region_col" in dir() else cmap0.region or None,
        channel=channel_col if "channel_col" in dir() else cmap0.channel or None,
    )

    try:
        df, kpis = _compute_metrics(raw_df, cmap)
    except Exception as e:  # noqa: BLE001
        st.error(str(e))
        st.dataframe(raw_df.head(50), use_container_width=True)
        return

    df_f = _sidebar_filters(df, cmap)
    if df_f.empty:
        st.warning("No rows match the current filters.")
        return

    # Recompute KPIs on filtered data
    _, filtered_kpis = _compute_metrics(df_f, cmap)

    # ──────────────────────── KPI Section ──────────────────────────────

    _section_header("📈  Key Performance Indicators")

    # Calculate MoM growth
    df_dated = df_f.dropna(subset=[cmap.date]).copy()
    df_dated["_month"] = pd.to_datetime(df_dated[cmap.date]).dt.to_period("M")

    mom_growth = None
    if df_dated["_month"].nunique() >= 2:
        monthly_rev = df_dated.groupby("_month")["_revenue"].sum().sort_index()
        if len(monthly_rev) >= 2:
            curr = monthly_rev.iloc[-1]
            prev = monthly_rev.iloc[-2]
            if prev > 0:
                mom_growth = ((curr - prev) / prev) * 100

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.metric(
            "💰 Total Revenue",
            _fmt_currency(filtered_kpis["Total Revenue"]),
            delta=f"{mom_growth:+.1f}% MoM" if mom_growth is not None else None,
        )
    with k2:
        st.metric("📦 Units Sold", _fmt_number(filtered_kpis["Total Units Sold"]))
    with k3:
        if "Orders" in filtered_kpis:
            st.metric("🧾 Orders", _fmt_number(filtered_kpis["Orders"]))
        elif "Categories" in filtered_kpis:
            st.metric("🏷️ Categories", _fmt_number(filtered_kpis["Categories"]))
    with k4:
        if "Avg Order Value" in filtered_kpis:
            st.metric("💎 Avg Order Value", _fmt_currency(filtered_kpis["Avg Order Value"]))
        elif "Regions" in filtered_kpis:
            st.metric("🌍 Regions", _fmt_number(filtered_kpis["Regions"]))

    # Extra KPIs
    extra_labels = [k for k in filtered_kpis if k not in {"Total Revenue", "Total Units Sold", "Orders", "Avg Order Value"}]
    if extra_labels:
        with st.expander("More KPIs"):
            ex_cols = st.columns(len(extra_labels))
            for i, lbl in enumerate(extra_labels):
                with ex_cols[i]:
                    v = filtered_kpis[lbl]
                    if "Revenue" in lbl or "Value" in lbl:
                        st.metric(lbl, _fmt_currency(v))
                    else:
                        st.metric(lbl, _fmt_number(v))

    # ────────────────── Charts — Tabbed layout ─────────────────────────

    _section_header("📊  Analytics")

    tab_trend, tab_products, tab_breakdown, tab_cumulative, tab_data = st.tabs([
        "📈 Revenue Trend",
        "🏆 Top Products",
        "🔍 Breakdown",
        "📉 Cumulative",
        "📋 Data Preview",
    ])

    # ── TAB 1: Revenue Trend ──
    with tab_trend:
        granularity = st.radio(
            "Granularity",
            ["Daily", "Weekly", "Monthly"],
            index=0,
            horizontal=True,
        )

        trend_df = df_f.dropna(subset=[cmap.date]).copy()
        trend_df["_date_pd"] = pd.to_datetime(trend_df[cmap.date])

        if granularity == "Weekly":
            trend_df["_period"] = trend_df["_date_pd"].dt.to_period("W").apply(lambda p: p.start_time)
        elif granularity == "Monthly":
            trend_df["_period"] = trend_df["_date_pd"].dt.to_period("M").apply(lambda p: p.start_time)
        else:
            trend_df["_period"] = trend_df["_date_pd"]

        trend = trend_df.groupby("_period", as_index=False).agg(
            Revenue=("_revenue", "sum"),
            Units=(cmap.quantity, "sum"),
        ).sort_values("_period")

        fig_trend = go.Figure()
        fig_trend.add_trace(go.Scatter(
            x=trend["_period"], y=trend["Revenue"],
            mode="lines+markers",
            name="Revenue",
            line=dict(color=PALETTE["purple"], width=3),
            marker=dict(size=7, color=PALETTE["purple"]),
            fill="tozeroy",
            fillcolor="rgba(124,58,237,.12)",
            hovertemplate="<b>%{x|%b %d}</b><br>Revenue: $%{y:,.2f}<extra></extra>",
        ))
        _apply_layout(fig_trend, title=f"Revenue Trend ({granularity})")
        st.plotly_chart(fig_trend, use_container_width=True, key="trend_chart")

        # Units sold bar underneath
        fig_units = px.bar(
            trend, x="_period", y="Units",
            labels={"_period": "Period", "Units": "Units Sold"},
            color_discrete_sequence=[PALETTE["cyan"]],
        )
        _apply_layout(fig_units, title="Units Sold", height=280)
        fig_units.update_traces(
            marker_line_width=0,
            opacity=0.85,
            hovertemplate="<b>%{x|%b %d}</b><br>Units: %{y:,}<extra></extra>",
        )
        st.plotly_chart(fig_units, use_container_width=True, key="units_chart")

    # ── TAB 2: Top Products ──
    with tab_products:
        top_n = st.slider("Top N products", min_value=5, max_value=50, value=10, step=1)

        by_prod = (
            df_f.groupby("_product", as_index=False)
            .agg(Revenue=("_revenue", "sum"), Units=(cmap.quantity, "sum"))
            .sort_values("Revenue", ascending=False)
            .head(top_n)
        )

        fig_top = px.bar(
            by_prod, x="Revenue", y="_product", orientation="h",
            color="Revenue",
            color_continuous_scale=["#1E293B", "#7C3AED", "#06B6D4"],
            labels={"_product": "Product", "Revenue": "Revenue ($)"},
        )
        fig_top.update_layout(yaxis={"categoryorder": "total ascending"})
        fig_top.update_coloraxes(showscale=False)
        fig_top.update_traces(
            hovertemplate="<b>%{y}</b><br>Revenue: $%{x:,.2f}<extra></extra>",
            marker_line_width=0,
        )
        _apply_layout(fig_top, title=f"Top {top_n} Products by Revenue", height=max(360, top_n * 36))
        st.plotly_chart(fig_top, use_container_width=True, key="top_products_chart")

        # Products table
        st.dataframe(
            by_prod.rename(columns={"_product": "Product"}).reset_index(drop=True),
            use_container_width=True,
            hide_index=True,
        )

    # ── TAB 3: Breakdown ──
    with tab_breakdown:
        b1, b2 = st.columns(2)

        # Category donut
        with b1:
            if cmap.category and cmap.category in df_f.columns:
                cat_df = (
                    df_f.groupby(cmap.category, as_index=False)["_revenue"]
                    .sum()
                    .sort_values("_revenue", ascending=False)
                )
                fig_cat = px.pie(
                    cat_df, names=cmap.category, values="_revenue",
                    hole=0.55,
                    color_discrete_sequence=CHART_COLORS,
                )
                fig_cat.update_traces(
                    textposition="inside",
                    textinfo="percent+label",
                    hovertemplate="<b>%{label}</b><br>$%{value:,.2f}<br>%{percent}<extra></extra>",
                )
                _apply_layout(fig_cat, title="Revenue by Category")
                st.plotly_chart(fig_cat, use_container_width=True, key="category_donut")
            else:
                st.info("No category column available.")

        # Region donut
        with b2:
            if cmap.region and cmap.region in df_f.columns:
                reg_df = (
                    df_f.groupby(cmap.region, as_index=False)["_revenue"]
                    .sum()
                    .sort_values("_revenue", ascending=False)
                )
                fig_reg = px.pie(
                    reg_df, names=cmap.region, values="_revenue",
                    hole=0.55,
                    color_discrete_sequence=CHART_COLORS[3:],
                )
                fig_reg.update_traces(
                    textposition="inside",
                    textinfo="percent+label",
                    hovertemplate="<b>%{label}</b><br>$%{value:,.2f}<br>%{percent}<extra></extra>",
                )
                _apply_layout(fig_reg, title="Revenue by Region")
                st.plotly_chart(fig_reg, use_container_width=True, key="region_donut")
            else:
                st.info("No region column available.")

        # Channel comparison
        if cmap.channel and cmap.channel in df_f.columns:
            chan_df = (
                df_f.groupby(cmap.channel, as_index=False)
                .agg(Revenue=("_revenue", "sum"), Units=(cmap.quantity, "sum"))
                .sort_values("Revenue", ascending=False)
            )
            fig_chan = px.bar(
                chan_df, x=cmap.channel, y=["Revenue", "Units"],
                barmode="group",
                color_discrete_sequence=[PALETTE["indigo"], PALETTE["cyan"]],
                labels={cmap.channel: "Channel"},
            )
            _apply_layout(fig_chan, title="Channel Comparison")
            fig_chan.update_traces(marker_line_width=0)
            st.plotly_chart(fig_chan, use_container_width=True, key="channel_chart")

        # Monthly breakdown by category (stacked)
        if cmap.category and cmap.category in df_f.columns:
            stacked = df_f.dropna(subset=[cmap.date]).copy()
            stacked["_month"] = pd.to_datetime(stacked[cmap.date]).dt.to_period("M").apply(lambda p: p.start_time)
            stacked_agg = stacked.groupby(["_month", cmap.category], as_index=False)["_revenue"].sum()
            fig_stack = px.bar(
                stacked_agg, x="_month", y="_revenue", color=cmap.category,
                barmode="stack",
                labels={"_month": "Month", "_revenue": "Revenue", cmap.category: "Category"},
                color_discrete_sequence=CHART_COLORS,
            )
            _apply_layout(fig_stack, title="Monthly Revenue by Category (Stacked)")
            fig_stack.update_traces(marker_line_width=0)
            st.plotly_chart(fig_stack, use_container_width=True, key="stacked_chart")

    # ── TAB 4: Cumulative Revenue ──
    with tab_cumulative:
        cum_df = (
            df_f.dropna(subset=[cmap.date])
            .groupby(cmap.date, as_index=False)["_revenue"]
            .sum()
            .sort_values(cmap.date)
        )
        cum_df["Cumulative Revenue"] = cum_df["_revenue"].cumsum()

        fig_cum = go.Figure()
        fig_cum.add_trace(go.Scatter(
            x=cum_df[cmap.date],
            y=cum_df["Cumulative Revenue"],
            mode="lines",
            name="Cumulative Revenue",
            line=dict(color=PALETTE["emerald"], width=3),
            fill="tozeroy",
            fillcolor="rgba(16,185,129,.1)",
            hovertemplate="<b>%{x|%b %d}</b><br>Cumulative: $%{y:,.2f}<extra></extra>",
        ))
        _apply_layout(fig_cum, title="Cumulative Revenue Over Time")
        st.plotly_chart(fig_cum, use_container_width=True, key="cumulative_chart")

    # ── TAB 5: Data Preview ──
    with tab_data:
        preview_df = df_f.drop(columns=["_revenue", "_product", "_month"], errors="ignore")

        col_search, col_download = st.columns([3, 1])
        with col_search:
            search = st.text_input("🔍 Search rows", placeholder="Type to filter rows…")
        with col_download:
            csv_bytes = preview_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "⬇️  Export CSV",
                data=csv_bytes,
                file_name="filtered_sales.csv",
                mime="text/csv",
            )

        if search:
            mask = preview_df.astype(str).apply(lambda row: row.str.contains(search, case=False).any(), axis=1)
            preview_df = preview_df[mask]

        st.dataframe(preview_df.head(500), use_container_width=True, hide_index=True)
        st.caption(f"Showing {min(500, len(preview_df)):,} of {len(preview_df):,} filtered rows.")

    # ── Footer ──
    st.markdown("---")
    st.markdown(
        '<p style="text-align:center;color:#475569;font-size:.8rem;">'
        "Sales & Revenue Dashboard · Built with Streamlit & Plotly · "
        f'{dt.date.today().year}</p>',
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
