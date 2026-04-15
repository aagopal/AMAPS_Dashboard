"""
AMAPS AssetCo Holdings Dashboard
----------------------------------
Reads from the shared network folder:
  L:\\Risk\\Jasjit\\FIG Group\\Fox Hedge\\Project A-MAPS\\Assetco Deployment
"""
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from pathlib import Path
import re
import sys
from datetime import datetime

def _resolve_data_dir() -> Path:
    """
    Finds the SharePoint-synced AssetCo Deployment folder on any machine.
    Works by reading the OneDriveCommercial env var that OneDrive for Business
    sets for every signed-in user — no hardcoded username needed.
    """
    import os
    # Primary: OneDrive for Business env var (set automatically on every machine)
    onedrive = os.environ.get("OneDriveCommercial") or os.environ.get("OneDrive")
    if onedrive:
        p = Path(onedrive) / "AMAPS Global" / "AssetCo Deployment"
        if p.exists():
            return p

    # Fallback: construct from USERPROFILE (covers edge cases)
    user_profile = os.environ.get("USERPROFILE", str(Path.home()))
    p = Path(user_profile) / "OneDrive - Apollo Management L.P" / "AMAPS Global" / "AssetCo Deployment"
    return p

DATA_DIR = _resolve_data_dir()

# ── Page config ────────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="AMAPS AssetCo Dashboard",
    layout="wide",
    page_icon="📊",
)

st.title("AMAPS AssetCo Holdings Dashboard")

ENTITY_COLORS = {
    "AMAPS1": "#003087",
    "AMAPS2": "#0057b8",
    "AMAPS3": "#4a90d9",
    "Grand Total": "#f5a623",
}

# ── Data loading ───────────────────────────────────────────────────────────────

@st.cache_data(show_spinner=False)
def get_file_dates():
    if not DATA_DIR.exists():
        return []
    files = sorted(DATA_DIR.glob("AssetCo Holdings ????????.xlsx"))
    result = []
    for f in files:
        m = re.search(r"(\d{8})\.xlsx$", f.name)
        if m:
            dt = datetime.strptime(m.group(1), "%Y%m%d").date()
            result.append((dt, f))
    return result


@st.cache_data(show_spinner=False)
def load_summary_ts() -> pd.DataFrame:
    TARGET = {"AMAPS1", "AMAPS2", "AMAPS3", "Grand Total"}
    records = []
    for dt, fpath in get_file_dates():
        try:
            raw = pd.read_excel(fpath, sheet_name="Summary by Sub Class", header=None)
            header = [str(c).strip() if pd.notna(c) else None for c in raw.iloc[8]]
            for i in range(9, len(raw)):
                row = raw.iloc[i]
                entity = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
                if entity not in TARGET:
                    continue
                rec = {"Date": dt, "Entity": entity}
                for j in range(1, len(header)):
                    col = header[j]
                    if col and j < len(row) and pd.notna(row.iloc[j]):
                        try:
                            rec[col] = float(row.iloc[j])
                        except (ValueError, TypeError):
                            pass
                records.append(rec)
        except Exception:
            pass
    df = pd.DataFrame(records)
    if not df.empty:
        df["Date"] = pd.to_datetime(df["Date"])
    return df


@st.cache_data(show_spinner=False)
def load_detailed_ts() -> pd.DataFrame:
    records = []
    for dt, fpath in get_file_dates():
        try:
            raw = pd.read_excel(fpath, sheet_name="Detailed Metrics", header=None)
            current_entity = None
            header_cols = None
            for i in range(len(raw)):
                row = raw.iloc[i]
                cell0 = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
                cell1 = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""
                if cell0 == "Entity Group":
                    current_entity = cell1 or None
                    header_cols = None
                    continue
                if "Notional" in cell1 and current_entity:
                    header_cols = [str(c).strip() if pd.notna(c) else None for c in row]
                    continue
                if header_cols and current_entity and cell0:
                    skip = {"", "nan", "Exclude", "Include", "Asset/Liability Flag"}
                    if cell0 in skip or "Summary" in cell0:
                        continue
                    rec = {"Date": dt, "Entity": current_entity, "SubClass": cell0}
                    for j in range(1, len(header_cols)):
                        col = header_cols[j]
                        if col and j < len(row) and pd.notna(row.iloc[j]):
                            try:
                                rec[col] = float(row.iloc[j])
                            except (ValueError, TypeError):
                                pass
                    records.append(rec)
        except Exception:
            pass
    df = pd.DataFrame(records)
    if not df.empty:
        df["Date"] = pd.to_datetime(df["Date"])
    return df


@st.cache_data(show_spinner=False)
def load_sector_ts() -> pd.DataFrame:
    records = []
    for dt, fpath in get_file_dates():
        try:
            raw = pd.read_excel(fpath, sheet_name="Midcap Loans by Sector", header=None)
            for i in range(9, len(raw)):
                row = raw.iloc[i]
                sector = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
                if not sector or sector in ("Grand Total", "Row Labels", "nan", "(blank)"):
                    continue

                def safe(v):
                    return float(v) if pd.notna(v) else 0.0

                records.append({
                    "Date": dt,
                    "Sector": sector,
                    "AMAPS1_MV": safe(row.iloc[1]),
                    "AMAPS2_MV": safe(row.iloc[2]),
                    "AMAPS3_MV": safe(row.iloc[3]),
                    "AMAPS1_Pct": safe(row.iloc[4]),
                    "AMAPS2_Pct": safe(row.iloc[5]),
                    "AMAPS3_Pct": safe(row.iloc[6]),
                })
        except Exception:
            pass
    df = pd.DataFrame(records)
    if not df.empty:
        df["Date"] = pd.to_datetime(df["Date"])
    return df


# ── Load ───────────────────────────────────────────────────────────────────────

if not DATA_DIR.exists():
    st.error(
        f"Data folder not found: **{DATA_DIR}**\n\n"
        "Create a `data_path.txt` file next to this app containing the correct folder path."
    )
    st.stop()

with st.spinner("Loading data…"):
    summary_df  = load_summary_ts()
    detailed_df = load_detailed_ts()
    sector_df   = load_sector_ts()

files = get_file_dates()
if not files:
    st.warning(f"No `AssetCo Holdings YYYYMMDD.xlsx` files found in:\n`{DATA_DIR}`")
    st.stop()

st.caption(
    f"Loaded **{len(files)} files** from `{DATA_DIR}` · "
    f"{files[0][0].strftime('%b %d, %Y')} → {files[-1][0].strftime('%b %d, %Y')}"
)

# ── Sidebar ────────────────────────────────────────────────────────────────────

with st.sidebar:
    st.header("Filters")
    all_entities = ["AMAPS1", "AMAPS2", "AMAPS3"]
    selected_entities = st.multiselect(
        "Entities", all_entities + ["Grand Total"], default=all_entities
    )

    min_d = summary_df["Date"].min().date() if not summary_df.empty else None
    max_d = summary_df["Date"].max().date() if not summary_df.empty else None
    if min_d and max_d:
        date_range = st.date_input(
            "Date Range", value=(min_d, max_d), min_value=min_d, max_value=max_d
        )
    else:
        date_range = (None, None)

    st.divider()
    if st.button("🔄 Refresh Data"):
        st.cache_data.clear()
        st.rerun()


def apply_date_filter(df: pd.DataFrame) -> pd.DataFrame:
    if len(date_range) == 2 and date_range[0] and date_range[1]:
        lo, hi = pd.Timestamp(date_range[0]), pd.Timestamp(date_range[1])
        return df[(df["Date"] >= lo) & (df["Date"] <= hi)]
    return df


def fmt_dollar(v: float) -> str:
    if abs(v) >= 1e9:
        return f"${v/1e9:.2f}B"
    if abs(v) >= 1e6:
        return f"${v/1e6:.0f}M"
    return f"${v:,.0f}"


def fmt_pct(v: float) -> str:
    return f"{v*100:.2f}%" if abs(v) < 10 else f"{v:.2f}%"


# ── Tabs ───────────────────────────────────────────────────────────────────────

tab1, tab2, tab3, tab4 = st.tabs(
    ["📈 Portfolio Summary", "🔍 Sub-Class Breakdown", "🏭 Midcap by Sector", "🗂 Raw Data"]
)

# ─── TAB 1: Portfolio Summary ─────────────────────────────────────────────────
with tab1:
    st.header("Portfolio Summary Over Time")

    filt = apply_date_filter(summary_df[summary_df["Entity"].isin(selected_entities)])
    if filt.empty:
        st.info("No data for the selected filters.")
        st.stop()

    latest_date = filt["Date"].max()
    latest = filt[filt["Date"] == latest_date]

    # KPI cards
    st.subheader(f"Latest — {latest_date.strftime('%B %d, %Y')}")
    kpi_ents = [e for e in all_entities if e in selected_entities]
    if kpi_ents:
        cols = st.columns(len(kpi_ents))
        for i, entity in enumerate(kpi_ents):
            r = latest[latest["Entity"] == entity]
            if r.empty:
                continue
            r = r.iloc[0]
            mv   = r.get("Clean MV ($, mm)", 0)
            yld  = r.get("$ Yield", 0)
            sprd = r.get("Implied Spread (in bps)", 0)
            with cols[i]:
                st.metric(f"{entity} — Clean MV", fmt_dollar(mv))
                st.metric("Yield", fmt_pct(yld))
                st.metric("Implied Spread", f"{sprd:.0f} bps")

    st.divider()

    SUMMARY_METRICS = [
        "Clean MV ($, mm)", "Dirty MV ($, mm)", "Notional ($, mm)",
        "Collateral Value ($, mn)", "$ Yield", "Implied Spread (in bps)",
        "Spread Duration", "Rates Duration",
        "Funded Notional ($, mm)", "Unfunded Notional ($, mm)",
    ]
    avail = [m for m in SUMMARY_METRICS if m in filt.columns]

    c1, c2 = st.columns([1, 3])
    with c1:
        metric = st.selectbox("Metric", avail, key="sum_metric")
        scale  = st.radio("Y-axis", ["Linear", "Log"], horizontal=True, key="sum_scale")

    with c2:
        fig = px.line(
            filt.sort_values("Date"),
            x="Date", y=metric, color="Entity",
            markers=True,
            color_discrete_map=ENTITY_COLORS,
            title=f"{metric} — Time Series",
        )
        fig.update_layout(
            height=420, hovermode="x unified",
            yaxis_type="log" if scale == "Log" else "linear",
            legend=dict(orientation="h", yanchor="bottom", y=1.02),
        )
        st.plotly_chart(fig, use_container_width=True)

    # Balance sheet bar chart (latest)
    st.subheader("Balance Sheet Snapshot (Latest Date)")
    bs_cols = [m for m in ["Notional ($, mm)", "Collateral Value ($, mn)",
                             "Clean MV ($, mm)", "Dirty MV ($, mm)"] if m in latest.columns]
    ent_latest = latest[latest["Entity"].isin(all_entities)]
    if not ent_latest.empty and bs_cols:
        melted = ent_latest.melt(id_vars="Entity", value_vars=bs_cols,
                                  var_name="Metric", value_name="Value")
        fig2 = px.bar(melted, x="Entity", y="Value", color="Metric", barmode="group",
                      color_discrete_sequence=px.colors.qualitative.Set2,
                      title="Balance Sheet Metrics by Entity")
        fig2.update_layout(height=380, yaxis_title="$ (mm)")
        st.plotly_chart(fig2, use_container_width=True)

    # Yield & spread dual-axis
    if "$ Yield" in filt.columns and "Implied Spread (in bps)" in filt.columns:
        st.subheader("Yield & Spread Over Time")
        fig3 = go.Figure()
        for entity in [e for e in all_entities if e in selected_entities]:
            sub = filt[filt["Entity"] == entity].sort_values("Date")
            fig3.add_trace(go.Scatter(
                x=sub["Date"], y=sub["$ Yield"] * 100,
                name=f"{entity} Yield (%)", legendgroup=entity,
                line=dict(color=ENTITY_COLORS.get(entity)),
            ))
            fig3.add_trace(go.Scatter(
                x=sub["Date"], y=sub["Implied Spread (in bps)"],
                name=f"{entity} Spread (bps)", legendgroup=entity,
                line=dict(color=ENTITY_COLORS.get(entity), dash="dot"),
                yaxis="y2",
            ))
        fig3.update_layout(
            height=400, hovermode="x unified",
            yaxis=dict(title="Yield (%)", side="left"),
            yaxis2=dict(title="Spread (bps)", side="right", overlaying="y"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02),
        )
        st.plotly_chart(fig3, use_container_width=True)


# ─── TAB 2: Sub-Class Breakdown ───────────────────────────────────────────────
with tab2:
    st.header("Sub-Class Breakdown Over Time")

    if detailed_df.empty:
        st.info("No detailed metrics data found.")
    else:
        c1, c2, c3 = st.columns(3)
        with c1:
            det_entity = st.selectbox("Entity", all_entities, key="det_entity")

        filt_det = apply_date_filter(detailed_df[detailed_df["Entity"] == det_entity])
        sub_classes = sorted(filt_det["SubClass"].unique())

        DET_METRICS = [
            "Clean MV ($, mm)", "Dirty MV ($, mm)", "Notional (mm)",
            "$ Yield", "Implied Spread (in bps)", "Spread Duration",
            "Rates Duration", "Credit Delta ($, mm)", "IR Delta ($, mm)",
        ]
        avail_det = [m for m in DET_METRICS if m in filt_det.columns]

        with c2:
            det_metric = st.selectbox("Metric", avail_det, key="det_metric")
        with c3:
            chart_type = st.radio("Chart", ["Stacked Area", "Line"], horizontal=True)

        pivot = (
            filt_det.pivot_table(index="Date", columns="SubClass", values=det_metric, aggfunc="sum")
            .fillna(0)
            .reset_index()
        )
        sc_cols = [c for c in pivot.columns if c != "Date"]

        if chart_type == "Stacked Area":
            fig4 = px.area(pivot, x="Date", y=sc_cols,
                           title=f"{det_entity} — {det_metric} by Sub-Class")
        else:
            fig4 = px.line(
                filt_det.sort_values("Date"),
                x="Date", y=det_metric, color="SubClass", markers=True,
                title=f"{det_entity} — {det_metric} by Sub-Class",
            )
        fig4.update_layout(height=460, hovermode="x unified",
                           legend=dict(orientation="h", yanchor="bottom", y=1.02))
        st.plotly_chart(fig4, use_container_width=True)

        st.subheader("Focus View")
        sel_sc = st.multiselect(
            "Select Sub-Classes", sub_classes,
            default=sub_classes[:6] if len(sub_classes) >= 6 else sub_classes,
        )
        if sel_sc:
            fig5 = px.line(
                filt_det[filt_det["SubClass"].isin(sel_sc)].sort_values("Date"),
                x="Date", y=det_metric, color="SubClass", markers=True,
                title=f"{det_entity} — {det_metric} (Selected)",
            )
            fig5.update_layout(height=400, hovermode="x unified")
            st.plotly_chart(fig5, use_container_width=True)

        st.subheader("Latest Sub-Class Snapshot")
        latest_det = filt_det[filt_det["Date"] == filt_det["Date"].max()]
        show_cols = ["SubClass"] + [c for c in avail_det if c in latest_det.columns]
        st.dataframe(
            latest_det[show_cols].sort_values("SubClass").reset_index(drop=True),
            use_container_width=True,
        )


# ─── TAB 3: Midcap by Sector ──────────────────────────────────────────────────
with tab3:
    st.header("Midcap Loans by Sector")

    if sector_df.empty:
        st.info("No sector data found.")
    else:
        filt_sec = apply_date_filter(sector_df)
        c1, c2 = st.columns(2)
        with c1:
            sec_entity = st.selectbox("Entity", all_entities, key="sec_entity")
        with c2:
            sec_view = st.radio("Value", ["Market Value ($)", "Allocation (%)"], horizontal=True)

        mv_col  = f"{sec_entity}_MV"
        pct_col = f"{sec_entity}_Pct"
        y_col   = mv_col if sec_view == "Market Value ($)" else pct_col

        pivot_sec = (
            filt_sec.pivot_table(index="Date", columns="Sector", values=y_col, aggfunc="sum")
            .fillna(0)
            .reset_index()
        )
        fig6 = px.bar(pivot_sec, x="Date",
                      y=[c for c in pivot_sec.columns if c != "Date"],
                      barmode="stack",
                      title=f"{sec_entity} — Midcap Sector {sec_view} Over Time")
        fig6.update_layout(height=450, hovermode="x unified",
                           legend=dict(orientation="h", yanchor="bottom", y=1.02))
        st.plotly_chart(fig6, use_container_width=True)

        c_pie, c_line = st.columns(2)
        latest_sec = filt_sec[(filt_sec["Date"] == filt_sec["Date"].max()) & (filt_sec[mv_col] > 0)]

        with c_pie:
            fig7 = px.pie(latest_sec, names="Sector", values=mv_col,
                          title=f"{sec_entity} Sector Mix (Latest)", hole=0.35)
            fig7.update_layout(height=380)
            st.plotly_chart(fig7, use_container_width=True)

        with c_line:
            top_sectors = filt_sec.groupby("Sector")[mv_col].sum().nlargest(6).index.tolist()
            fig8 = px.line(
                filt_sec[filt_sec["Sector"].isin(top_sectors)].sort_values("Date"),
                x="Date", y=mv_col, color="Sector", markers=True,
                title=f"{sec_entity} — Top Sectors Over Time",
            )
            fig8.update_layout(height=380, hovermode="x unified")
            st.plotly_chart(fig8, use_container_width=True)


# ─── TAB 4: Raw Data ──────────────────────────────────────────────────────────
with tab4:
    st.header("Raw Data Explorer")

    sheet_choice = st.selectbox(
        "Dataset", ["Portfolio Summary", "Detailed Metrics", "Midcap by Sector"]
    )

    if sheet_choice == "Portfolio Summary":
        display = apply_date_filter(
            summary_df[summary_df["Entity"].isin(selected_entities)]
        ).sort_values(["Date", "Entity"])
    elif sheet_choice == "Detailed Metrics":
        display = apply_date_filter(detailed_df).sort_values(["Date", "Entity", "SubClass"])
    else:
        display = apply_date_filter(sector_df).sort_values(["Date", "Sector"])

    st.caption(f"{len(display):,} rows")
    st.dataframe(display.reset_index(drop=True), use_container_width=True, height=500)

    fname = sheet_choice.lower().replace(" ", "_") + ".csv"
    st.download_button(
        "⬇ Download CSV",
        data=display.to_csv(index=False),
        file_name=fname,
        mime="text/csv",
    )
