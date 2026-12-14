import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date, datetime
import os
from io import BytesIO
import requests

st.set_page_config(page_title="GAP Produksi - UNICRAFT NAGURA INDONESIA", layout="wide", page_icon="📊", initial_sidebar_state="expanded")

def download_excel(df, nama_file):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="GAP")
        ws = writer.sheets["GAP"]
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
    return output.getvalue()

# ===== STYLE CORPORATE - NAVY + GOLD =====
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;700;800&family=Playfair+Display:wght@700;800&display=swap');
    html, body, [class*="css"] { font-family: 'Plus Jakarta Sans', sans-serif; }
    .stApp { background: #F2F4F8; }
    .block-container { padding-top: 16px; padding-bottom: 24px; max-width: 1420px; }
    /* TOP GOLD LINE */
    .gold-line { height: 5px; background: linear-gradient(90deg, #B9975B, #F5D67B, #B9975B); border-radius: 100px; margin-bottom: 14px; }
    /* HEADER CORPORATE */
    .header-corp {
        background: linear-gradient(135deg, #071A3D 0%, #0B2A6B 55%, #123A8A 100%);
        padding: 26px 30px; border-radius: 20px; color: white;
        box-shadow: 0 16px 35px rgba(7,26,61,0.30); margin-bottom: 18px;
        display: flex; justify-content: space-between; align-items: center; gap: 20px;
        border-bottom: 4px solid #C9A227; position: relative; overflow: hidden;
    }
    .header-corp::after { content: ""; position: absolute; right: -40px; top: -40px; width: 180px; height: 180px; background: radial-gradient(circle, rgba(201,162,39,0.35), transparent 70%); border-radius: 50%; }
    .header-corp h1 { margin: 0; font-size: 32px; font-weight: 800; letter-spacing: -0.5px; line-height: 1.05; }
    .header-corp h1 span { color: #F5D67B; }
    .header-corp p { margin: 10px 0 0 0; opacity: 0.85; font-size: 14px; }
    .badge-corp { background: #C9A227; color: #071A3D; padding: 6px 14px; border-radius: 100px; font-size: 11px; font-weight: 800; letter-spacing: 1.2px; display: inline-block; }
    .header-right { background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.15); border-radius: 16px; padding: 14px 18px; text-align: right; min-width: 185px; backdrop-filter: blur(6px); z-index: 1; }
    .header-right b { font-size: 17px; display: block; }
    .header-right span { font-size: 12px; opacity: 0.8; }
    .live { color: #4ADE80; font-weight: 800; }
    /* KPI CORPORATE */
    .kpi-row { display: flex; gap: 14px; margin-bottom: 14px; }
    .kpi { flex: 1; background: white; border-radius: 18px; padding: 20px; border: 1px solid #E5E7EB; box-shadow: 0 6px 20px rgba(7,26,61,0.07); position: relative; overflow: hidden; }
    .kpi::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 4px; background: linear-gradient(90deg, #0B2A6B, #C9A227); }
    .kpi label { font-size: 11px; font-weight: 800; letter-spacing: 1px; color: #6B7280; text-transform: uppercase; }
    .kpi .val { font-size: 32px; font-weight: 800; color: #071A3D; margin: 8px 0 4px 0; line-height: 1; }
    .kpi .sub { font-size: 12px; color: #9CA3AF; }
    .kpi .icon { position: absolute; right: 16px; top: 18px; font-size: 28px; }
    /* NG */
    .ng-row { display: flex; gap: 14px; margin-bottom: 18px; }
    .ng-card2 { flex: 1; background: white; border: 1px solid #FECACA; border-radius: 18px; padding: 18px 20px; display: flex; justify-content: space-between; align-items: center; box-shadow: 0 6px 20px rgba(220,38,38,0.08); border-left: 6px solid #DC2626; }
    .ng-card2 b { color: #991B1B; font-size: 13px; letter-spacing: 0.5px; }
    .ng-card2 .big { font-size: 30px; font-weight: 800; color: #991B1B; line-height: 1; margin-top: 6px; }
    .ng-card2 .small { font-size: 12px; color: #7F1D1D; opacity: 0.7; }
    /* SECTION */
    .section-box { background: white; border-radius: 20px; padding: 22px; border: 1px solid #E5E7EB; box-shadow: 0 6px 20px rgba(7,26,61,0.06); margin-bottom: 16px; }
    .section-box h3 { color: #071A3D !important; border-left: 6px solid #C9A227 !important; padding-left: 12px; font-size: 19px !important; }
    /* TABS */
    button[data-baseweb="tab"] { font-size: 15px; font-weight: 700; color: #6B7280; padding: 11px 22px; }
    button[data-baseweb="tab"][aria-selected="true"] { color: white !important; background: #071A3D !important; border-radius: 12px 12px 0 0 !important; }
    .stDownloadButton button, .stButton button { background: linear-gradient(90deg, #071A3D, #1D4ED8) !important; color: white !important; border: none !important; border-radius: 12px !important; font-weight: 700 !important; padding: 11px 18px !important; box-shadow: 0 6px 16px rgba(7,26,61,0.25) !important; border-bottom: 3px solid #C9A227 !important; }
    section[data-testid="stSidebar"] { background: #071A3D; }
    section[data-testid="stSidebar"] * { color: white !important; }
    section[data-testid="stSidebar"] .stSelectbox div, section[data-testid="stSidebar"] .stMultiSelect div { color: #111827 !important; }
    section[data-testid="stSidebar"] input { color: #111827 !important; }
    div[data-testid="stDataFrame"] { border-radius: 14px; overflow: hidden; border: 1px solid #E5E7EB; }
    .footer { text-align: center; color: #9CA3AF; font-size: 12px; margin-top: 18px; letter-spacing: 0.5px; }
    .footer b { color: #C9A227; }
</style>
""", unsafe_allow_html=True)

today_str = datetime.now().strftime("%d %b %Y")
st.markdown('<div class="gold-line"></div>', unsafe_allow_html=True)
st.markdown(f"""<div class="header-corp"><div><span class="badge-corp">PT UNICRAFT NAGURA INDONESIA</span><h1 style="margin-top:12px;">Dashboard GAP <span>Plan vs Actual</span></h1><p>MONITORING PRODUKSI &nbsp;•&nbsp; GAP = Actual - Plan &nbsp;•&nbsp; 🟢 Surplus &nbsp; 🔴 Shortage &nbsp; ❌ NG</p></div><div class="header-right"><b>{today_str}</b><span>Update Terakhir • Hari Ini</span><br><span class="live">● LIVE DASHBOARD</span></div></div>""", unsafe_allow_html=True)

with st.sidebar.expander("1. Input Data", expanded=False):
    uploaded = st.file_uploader("Upload Excel Monitoring", type=["xlsx"])

@st.cache_data
def load_from_excel(file):
    plan_df = pd.read_excel(file, sheet_name="n8n (target)")
    actual_df = pd.read_excel(file, sheet_name="n8n (prod stock)")
    return plan_df, actual_df

def to_date_series(s):
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_datetime(s, unit='D', origin='1899-12-30', errors='coerce')
    return pd.to_datetime(s, errors='coerce', dayfirst=True)

def transform(df, col_name, monitor_value):
    id_cols = df.columns[:6].tolist()
    date_cols = list(df.columns[6:])
    melted = df.melt(id_vars=id_cols, value_vars=date_cols, var_name="tanggal", value_name=col_name)
    melted = melted[melted["Monitoring"] == monitor_value]
    melted["tanggal"] = to_date_series(melted["tanggal"]).dt.date
    melted = melted.rename(columns={"Production Line": "line","Project": "project","Part Number": "part_number","Unique #": "part_name"})
    return melted[["tanggal","line","project","part_number","part_name",col_name]]

def cari_ng_monitor(df_raw):
    if df_raw is None:
        return None
    vals = df_raw["Monitoring"].dropna().unique().tolist()
    for v in vals:
        lv = str(v).lower()
        if "ng" in lv or "defect" in lv or "reject" in lv or "scrap" in lv or "bad" in lv or "cacat" in lv:
            if str(v).strip().lower() not in ["production", "plan"]:
                return v
    return None

if uploaded:
    plan_raw, actual_raw = load_from_excel(uploaded)
    plan = transform(plan_raw, "plan", "Plan")
    actual = transform(actual_raw, "actual", "Production")
    df = pd.merge(plan, actual, on=["tanggal","line","project","part_number","part_name"], how="outer").fillna(0)
    ng_monitor = cari_ng_monitor(actual_raw)
    if ng_monitor:
        ng_df = transform(actual_raw, "ng", ng_monitor)
        df = pd.merge(df, ng_df, on=["tanggal","line","project","part_number","part_name"], how="left").fillna(0)
        st.sidebar.success(f"✅ Data NG ketemu: `{ng_monitor}`")
    else:
        df["ng"] = 0
        st.sidebar.warning("⚠️ Data NG belum ketemu di Excel.")
    stock_raw = actual_raw.copy()
else:
    st.info("👆 Upload dulu file Excel di sidebar (klik ▶ 1. Input Data).")
    df = pd.DataFrame([
        {"tanggal": date(2026,12,1), "line":"Tanzou Cutting","project":"D17N","part_number":"333244-55230","part_name":"Shaft D17N","plan":3600,"actual":3618,"ng":12},
        {"tanggal": date(2026,12,2), "line":"GR C","project":"D21N","part_number":"33242-BZ060","part_name":"Shaft D21N","plan":3330,"actual":977,"ng":25},
    ])
    stock_raw = None
    ng_monitor = "NG (Contoh)"

df["gap"] = df["actual"] - df["plan"]
df["achievement"] = (df["actual"] / df["plan"].replace(0, pd.NA) * 100).fillna(0)
df["ng_rate"] = (df["ng"] / df["actual"].replace(0, pd.NA) * 100).fillna(0)

st.sidebar.header("2. Filter")
all_lines = sorted(df["line"].dropna().unique().tolist())
sel_lines = st.sidebar.multiselect("Line", all_lines, default=all_lines)
df["tanggal"] = to_date_series(df["tanggal"]).dt.date
df = df.dropna(subset=["tanggal"])
if len(df) > 0:
    min_date = min(df["tanggal"]); max_date = max(df["tanggal"])
else:
    min_date = date(2026,12,1); max_date = date(2026,12,9)
date_range = st.sidebar.date_input("Tanggal", [min_date, max_date])
filtered = df[(df["line"].isin(sel_lines)) & (df["tanggal"] >= date_range[0]) & (df["tanggal"] <= date_range[1])]

tab_gap, tab_stock = st.tabs(["📊 GAP Plan vs Actual", "📦 Cek Stock Part Harian"])

with tab_gap:
    total_plan = filtered["plan"].sum(); total_actual = filtered["actual"].sum(); total_gap = total_actual - total_plan
    total_ng = filtered["ng"].sum(); ach = total_actual / total_plan * 100 if total_plan else 0
    ng_rate_total = total_ng / total_actual * 100 if total_actual else 0
    gap_color = "#16A34A" if total_gap >= 0 else "#DC2626"
    gap_emoji = "🟢" if total_gap >= 0 else "🔴"
    st.markdown(f"""
    <div class="kpi-row">
        <div class="kpi"><span class="icon">🎯</span><label>Total Plan</label><div class="val">{total_plan:,.0f}</div><div class="sub">pcs • Target Produksi</div></div>
        <div class="kpi"><span class="icon">✅</span><label>Total Actual</label><div class="val">{total_actual:,.0f}</div><div class="sub">pcs • Realisasi</div></div>
        <div class="kpi"><span class="icon">{gap_emoji}</span><label>Total GAP</label><div class="val" style="color:{gap_color}">{total_gap:+,.0f}</div><div class="sub">pcs • Actual - Plan</div></div>
        <div class="kpi"><span class="icon">🏆</span><label>Achievement</label><div class="val" style="color:#C9A227">{ach:.1f}%</div><div class="sub">Actual / Plan x 100%</div></div>
    </div>
    <div class="ng-row">
        <div class="ng-card2"><div><b>❌ TOTAL NG</b><div class="big">{total_ng:,.0f} pcs</div><div class="small">Dari Total Actual {total_actual:,.0f} pcs</div></div><div style="font-size:38px;">🚨</div></div>
        <div class="ng-card2"><div><b>📉 NG RATE</b><div class="big">{ng_rate_total:.2f}%</div><div class="small">NG / Actual x 100%</div></div><div style="font-size:38px;">📉</div></div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("🏭 GAP + NG Per Line - Semua Line")
    col_sort1, col_sort2 = st.columns([1, 2])
    with col_sort1:
        urut_line = st.selectbox("Urutkan Berdasar:", ["Nama Line A-Z", "Nama Line Z-A", "GAP Paling Defisit (Kecil ke Besar)", "GAP Paling Surplus (Besar ke Kecil)", "NG Paling Banyak", "Achievement Terendah", "Achievement Tertinggi"], key="urut_line")
    with col_sort2:
        cari_line = st.text_input("🔍 Cari Line", placeholder="Contoh: FIP, GR, Tanzou...", key="cari_line")
    per_line = filtered.groupby("line")[["plan","actual","ng"]].sum().reset_index()
    per_line["gap"] = per_line["actual"] - per_line["plan"]
    per_line["achievement"] = (per_line["actual"] / per_line["plan"].replace(0, pd.NA) * 100).fillna(0)
    per_line["achievement"] = per_line["achievement"].round(2)
    per_line["ng_rate"] = (per_line["ng"] / per_line["actual"].replace(0, pd.NA) * 100).fillna(0).round(2)
    per_line["status"] = per_line["gap"].apply(lambda x: "🟢 Surplus" if x > 0 else ("🔴 Shortage" if x < 0 else "⚪ Pas"))
    if cari_line:
        per_line = per_line[per_line["line"].astype(str).str.contains(cari_line, case=False, na=False)]
    if urut_line == "Nama Line A-Z":
        per_line = per_line.sort_values("line", ascending=True)
    elif urut_line == "Nama Line Z-A":
        per_line = per_line.sort_values("line", ascending=False)
    elif urut_line == "GAP Paling Defisit (Kecil ke Besar)":
        per_line = per_line.sort_values("gap", ascending=True)
    elif urut_line == "GAP Paling Surplus (Besar ke Kecil)":
        per_line = per_line.sort_values("gap", ascending=False)
    elif urut_line == "NG Paling Banyak":
        per_line = per_line.sort_values("ng", ascending=False)
    elif urut_line == "Achievement Terendah":
        per_line = per_line.sort_values("achievement", ascending=True)
    else:
        per_line = per_line.sort_values("achievement", ascending=False)
    st.dataframe(per_line, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Download GAP + NG Per Line (Excel)", data=download_excel(per_line, "gap_ng_per_line"), file_name="GAP_NG_Per_Line.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_perline")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("📈 Plan vs Actual + NG Harian Per Line")
    pilihan_grafik = st.selectbox("Pilih Line yang mau diliat grafiknya:", ["Semua Line (Total)"] + sorted(filtered["line"].unique().tolist()))
    if pilihan_grafik == "Semua Line (Total)":
        daily = filtered.groupby("tanggal")[["plan","actual","ng"]].sum().reset_index()
        judul_grafik = "Plan vs Actual vs NG Harian - Semua Line (Total)"
    else:
        daily = filtered[filtered["line"] == pilihan_grafik].groupby("tanggal")[["plan","actual","ng"]].sum().reset_index()
        judul_grafik = f"Plan vs Actual vs NG Harian - Line: {pilihan_grafik}"
    daily["gap"] = daily["actual"] - daily["plan"]
    daily["tanggal"] = daily["tanggal"].astype(str)
    col_a, col_b = st.columns(2)
    with col_a:
        fig1 = px.bar(daily, x="tanggal", y=["plan","actual","ng"], barmode="group", title=judul_grafik, color_discrete_map={"plan":"#071A3D","actual":"#C9A227","ng":"#DC2626"}, template="plotly_white", labels={"value":"Jumlah (pcs)", "tanggal":"Tanggal", "variable":""})
        fig1.update_layout(height=400, legend_title=f"Line: {pilihan_grafik}")
        fig1.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
        st.plotly_chart(fig1, use_container_width=True)
    with col_b:
        fig2 = px.bar(daily, x="tanggal", y="gap", title=f"GAP Harian - {pilihan_grafik}", color="gap", color_continuous_scale=["#DC2626","#F5D67B","#071A3D"], template="plotly_white", labels={"gap":"GAP (pcs)", "tanggal":"Tanggal"})
        fig2.update_layout(height=400)
        fig2.update_traces(texttemplate='%{y:+,.0f}', textposition='outside')
        st.plotly_chart(fig2, use_container_width=True)
    st.download_button("⬇️ Download GAP + NG Harian (Excel)", data=download_excel(daily, "gap_ng_harian"), file_name="GAP_NG_Harian.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_daily")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("❌ Grafik NG Saja")
    col_ng_a, col_ng_b = st.columns(2)
    with col_ng_a:
        fig_ng = px.bar(daily, x="tanggal", y="ng", title=f"Jumlah NG Harian - {pilihan_grafik}", color="ng", color_continuous_scale=["#FECACA","#DC2626","#7F1D1D"], template="plotly_white", labels={"ng":"NG (pcs)", "tanggal":"Tanggal"})
        fig_ng.update_layout(height=380)
        fig_ng.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
        st.plotly_chart(fig_ng, use_container_width=True)
    with col_ng_b:
        daily_line_ng = filtered.groupby(["tanggal","line"])[["ng"]].sum().reset_index()
        daily_line_ng["tanggal"] = daily_line_ng["tanggal"].astype(str)
        fig_ng_line = px.bar(daily_line_ng, x="tanggal", y="ng", color="line", barmode="group", title="NG Per Line Per Hari - Tiap Warna 1 Line", template="plotly_white", labels={"ng":"NG (pcs)", "tanggal":"Tanggal", "line":"Nama Line"})
        fig_ng_line.update_layout(height=380)
        st.plotly_chart(fig_ng_line, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("📊 Actual Per Line & GAP Per Line")
    daily_line = filtered.groupby(["tanggal","line"])[["plan","actual"]].sum().reset_index()
    daily_line["tanggal"] = daily_line["tanggal"].astype(str)
    fig_line = px.bar(daily_line, x="tanggal", y="actual", color="line", barmode="group", title="Actual Per Line Per Hari", template="plotly_white", labels={"actual":"Actual (pcs)", "tanggal":"Tanggal", "line":"Nama Line"}, color_discrete_sequence=["#071A3D","#C9A227","#1D4ED8","#0EA5E9","#64748B"])
    fig_line.update_layout(height=420)
    st.plotly_chart(fig_line, use_container_width=True)
    fig3 = px.bar(per_line, x="gap", y="line", orientation="h", title=f"GAP Per Line - Urut: {urut_line}", color="gap", color_continuous_scale=["#DC2626","#F5D67B","#071A3D"], template="plotly_white", hover_data=["plan","actual","ng","achievement","status"])
    fig3.update_layout(height=max(350, len(per_line)*35))
    st.plotly_chart(fig3, use_container_width=True)
    fig_ng_line2 = px.bar(per_line, x="ng", y="line", orientation="h", title="❌ NG Per Line - Bar Merah", color="ng", color_continuous_scale=["#FECACA","#DC2626","#7F1D1D"], template="plotly_white", hover_data=["plan","actual","ng","ng_rate"])
    fig_ng_line2.update_layout(height=max(350, len(per_line)*35))
    fig_ng_line2.update_traces(texttemplate='%{x:,.0f}', textposition='outside')
    st.plotly_chart(fig_ng_line2, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("🔴 Detail Paling Defisit (Top 20)")
    detail = filtered.groupby(["line","project","part_number","part_name"])[["plan","actual","ng"]].sum().reset_index()
    detail["gap"] = detail["actual"] - detail["plan"]; detail = detail.sort_values("gap").head(20)
    st.dataframe(detail, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Download Defisit Top 20 (Excel)", data=download_excel(detail, "defisit"), file_name="GAP_Defisit_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_def")
    st.subheader("❌ Detail NG Paling Banyak (Top 20)")
    detail_ng = filtered.groupby(["line","project","part_number","part_name"])[["plan","actual","ng"]].sum().reset_index()
    detail_ng["gap"] = detail_ng["actual"] - detail_ng["plan"]; detail_ng = detail_ng.sort_values("ng", ascending=False).head(20)
    st.dataframe(detail_ng, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Download NG Top 20 (Excel)", data=download_excel(detail_ng, "ng_top"), file_name="NG_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_ngtop")
    st.subheader("🟢 Detail Paling Surplus (Top 20)")
    detail2 = filtered.groupby(["line","project","part_number","part_name"])[["plan","actual","ng"]].sum().reset_index()
    detail2["gap"] = detail2["actual"] - detail2["plan"]; detail2 = detail2.sort_values("gap", ascending=False).head(20)
    st.dataframe(detail2, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Download Surplus Top 20 (Excel)", data=download_excel(detail2, "surplus"), file_name="GAP_Surplus_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_sur")
    st.markdown('</div>', unsafe_allow_html=True)

with tab_stock:
    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("📦 Cek Stock Part Harian")
    st.caption("Search bisa pake: Part Number / Nama Part / Project / Line")
    if uploaded and stock_raw is not None:
        monitor_vals = stock_raw["Monitoring"].dropna().unique().tolist()
        stock_candidates = [m for m in monitor_vals if "stock" in str(m).lower() or "ending" in str(m).lower() or "balance" in str(m).lower() or "sisa" in str(m).lower()]
        if not stock_candidates:
            stock_candidates = [m for m in monitor_vals if m != "Production"]
        stock_monitor = stock_candidates[0] if stock_candidates else None
        if stock_monitor:
            st.success(f"Data stock dari Monitoring = `{stock_monitor}`")
            stock_df = transform(stock_raw, "stock", stock_monitor)
            stock_df = stock_df[(stock_df["line"].isin(sel_lines)) & (stock_df["tanggal"] >= date_range[0]) & (stock_df["tanggal"] <= date_range[1])]
            col_s1, col_s2 = st.columns([2,1])
            with col_s1:
                cari = st.text_input("🔍 Cari Part Number / Nama Part / Project / Line", placeholder="Contoh: 333244 / Shaft / D17N / FIP A")
            with col_s2:
                sort_stock = st.selectbox("Urutkan", ["Stock Paling Kecil", "Stock Paling Besar", "Nama Part A-Z"])
            if cari:
                mask = (
                    stock_df["part_number"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_df["part_name"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_df["project"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_df["line"].astype(str).str.contains(cari, case=False, na=False)
                )
                stock_view = stock_df[mask].copy()
            else:
                stock_view = stock_df.copy()
            if len(stock_view) > 0:
                pivot = stock_view.pivot_table(index=["line","project","part_number","part_name"], columns="tanggal", values="stock", aggfunc="sum").fillna(0)
                last_col = pivot.columns.max(); pivot["Stock Terakhir"] = pivot[last_col]; pivot = pivot.reset_index()
                if sort_stock == "Stock Paling Kecil":
                    pivot = pivot.sort_values("Stock Terakhir")
                elif sort_stock == "Stock Paling Besar":
                    pivot = pivot.sort_values("Stock Terakhir", ascending=False)
                else:
                    pivot = pivot.sort_values("part_name")
                st.dataframe(pivot, use_container_width=True, hide_index=True)
                st.download_button("⬇️ Download Stock (Excel Rapi)", data=download_excel(pivot, "stock"), file_name="Stock_Part.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_stock")
                st.markdown("---")
                st.markdown("**📊 Grafik Stock 1 Part**")
                pilihan_part = st.selectbox("Pilih part buat liat grafik harian", stock_view["part_number"].astype(str) + " - " + stock_view["part_name"].astype(str))
                if pilihan_part:
                    kode = pilihan_part.split(" - ")[0]
                    satu = stock_view[stock_view["part_number"].astype(str) == kode].sort_values("tanggal")
                    satu["tanggal_str"] = satu["tanggal"].astype(str)
                    fig_stock = px.line(satu, x="tanggal_str", y="stock", markers=True, title=f"Stock Harian: {pilihan_part}", template="plotly_white", color_discrete_sequence=["#071A3D"])
                    fig_stock.update_layout(height=350); st.plotly_chart(fig_stock, use_container_width=True)
            else:
                st.warning("Tidak ketemu. Coba ketik yang lain, misal D17N atau FIP A.")
    else:
        st.info("Upload Excel dulu biar menu Stock muncul.")
    st.markdown('</div>', unsafe_allow_html=True)

st.divider()
st.subheader("📩 Kirim ke Telegram")
st.write("Pencet tombol ini, laporan langsung masuk ke Telegram.")
if st.button("🚀 Kirim Laporan ke Telegram"):
    try:
        token = st.secrets["TELEGRAM_TOKEN"]
        chat_id = st.secrets["TELEGRAM_CHAT_ID"]
        pesan = "📊 LAPORAN GAP PRODUKSI UNICRAFT NAGURA INDONESIA\n\nData terbaru sudah di-upload.\nCek dashboard lengkap di sini:\nhttps://gap-unicraft.streamlit.app"
        url = f"https://api.telegram.org/bot{token}/sendMessage"
        r = requests.post(url, data={"chat_id": chat_id, "text": pesan})
        if r.status_code == 200:
            st.success("Berhasil terkirim ke Telegram! ✅ Cek Telegram min")
        else:
            st.error(f"Gagal kirim: {r.text}")
    except Exception as e:
        st.error(f"Error: {e}")
        st.info("Pastikan TELEGRAM_TOKEN & TELEGRAM_CHAT_ID udah diisi di Settings > Secrets Streamlit ya min")

st.markdown('<div class="footer"><b>PT UNICRAFT NAGURA INDONESIA</b> • Monitoring Produksi • Corporate Navy & Gold</div>', unsafe_allow_html=True)
