import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date
import os
from io import BytesIO
import requests

st.set_page_config(page_title="GAP Produksi - UNICRAFT", layout="wide", page_icon="📊")

def download_excel(df, nama_file):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="GAP")
        ws = writer.sheets["GAP"]
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
    return output.getvalue()

st.markdown("""
<style>
    .stApp { background: linear-gradient(180deg, #EFF6FF 0%, #DBEAFE 35%, #F8FAFC 100%); }
    .main { background: transparent; }
    .header-blue { background: linear-gradient(90deg, #0B3D91 0%, #1D4ED8 45%, #38BDF8 100%); padding: 22px 28px; border-radius: 18px; color: white; box-shadow: 0 10px 25px rgba(29,78,216,0.35); margin-bottom: 16px; }
    .header-blue h1 { margin: 0; font-size: 30px; font-weight: 800; }
    .header-blue p { margin: 6px 0 0 0; opacity: 0.92; font-size: 14px; }
    .badge-blue { background: rgba(255,255,255,0.22); padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 700; }
    div[data-testid="stMetric"] { background: white; padding: 18px; border-radius: 16px; border: 1px solid #BFDBFE; border-left: 6px solid #2563EB; box-shadow: 0 4px 14px rgba(37,99,235,0.10); }
    div[data-testid="stMetricLabel"] { font-size: 13px; color: #1E40AF; font-weight: 700; text-transform: uppercase; }
    div[data-testid="stMetricValue"] { font-size: 28px; color: #0B3D91; font-weight: 800; }
    h2, h3 { color: #0B3D91 !important; }
    h3 { border-left: 6px solid #2563EB; padding-left: 12px; }
    button[data-baseweb="tab"] { font-size: 16px; font-weight: 700; color: #475569; padding: 12px 22px; }
    button[data-baseweb="tab"][aria-selected="true"] { color: white !important; background: #2563EB !important; }
    .stDownloadButton button, .stButton button { background: linear-gradient(90deg, #1D4ED8, #38BDF8) !important; color: white !important; border: none !important; border-radius: 10px !important; font-weight: 700 !important; padding: 10px 18px !important; box-shadow: 0 4px 12px rgba(37,99,235,0.30) !important; }
    section[data-testid="stSidebar"] { background: linear-gradient(180deg, #FFFFFF 0%, #EFF6FF 100%); border-right: 2px solid #BFDBFE; }
    .ng-card { background: #FEF2F2; border: 1px solid #FECACA; border-left: 6px solid #DC2626; border-radius: 14px; padding: 16px; }
    .ng-card b { color: #991B1B; }
</style>
""", unsafe_allow_html=True)

if os.path.exists("logo.png"):
    c_logo, c_judul = st.columns([1, 4.2])
    with c_logo:
        st.image("logo.png", width=230)
    with c_judul:
        st.markdown("""<div class="header-blue"><div><span class="badge-blue">PT UNICRAFT • MONITORING PRODUKSI</span><h1>📊 Dashboard GAP Plan vs Actual</h1><p>GAP = Actual - Plan &nbsp;|&nbsp; 🟢 Surplus • 🔴 Shortage • ❌ NG</p></div></div>""", unsafe_allow_html=True)
else:
    st.markdown("""<div class="header-blue"><div><span class="badge-blue">PT UNICRAFT • MONITORING PRODUKSI</span><h1>📊 Dashboard GAP Plan vs Actual</h1><p>GAP = Actual - Plan | 🟢 Surplus • 🔴 Shortage • ❌ NG</p></div></div>""", unsafe_allow_html=True)

st.sidebar.header("1. Input Data")
uploaded = st.sidebar.file_uploader("Upload Excel Monitoring", type=["xlsx"])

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
    st.info("👆 Upload dulu file Excel di sidebar.")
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
    # --- KARTU ATAS ---
    total_plan = filtered["plan"].sum(); total_actual = filtered["actual"].sum(); total_gap = total_actual - total_plan
    total_ng = filtered["ng"].sum(); ach = total_actual / total_plan * 100 if total_plan else 0
    ng_rate_total = total_ng / total_actual * 100 if total_actual else 0
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🎯 Total Plan", f"{total_plan:,.0f} pcs")
    c2.metric("✅ Total Actual", f"{total_actual:,.0f} pcs")
    c3.metric("⚖️ Total GAP", f"{total_gap:+,.0f} pcs", delta=f"{total_gap:+,.0f}")
    c4.metric("🏆 Achievement", f"{ach:.1f}%")
    col_ng1, col_ng2 = st.columns(2)
    with col_ng1:
        st.markdown(f"""<div class="ng-card">❌ <b>Total NG</b><br><span style="font-size:28px; font-weight:800; color:#991B1B;">{total_ng:,.0f} pcs</span><br><span style="color:#7F1D1D;">Dari Total Actual {total_actual:,.0f} pcs</span></div>""", unsafe_allow_html=True)
    with col_ng2:
        st.markdown(f"""<div class="ng-card">📉 <b>NG Rate</b><br><span style="font-size:28px; font-weight:800; color:#991B1B;">{ng_rate_total:.2f}%</span><br><span style="color:#7F1D1D;">NG / Actual x 100%</span></div>""", unsafe_allow_html=True)
    st.markdown("---")

    # ============ 1. TABEL GAP + NG PER LINE - PINDAH KE ATAS ============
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
    st.markdown("---")

    # ============ 2. GRAFIK-GRAFIK PINDAH KE BAWAH ============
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
        fig1 = px.bar(daily, x="tanggal", y=["plan","actual","ng"], barmode="group", title=judul_grafik, color_discrete_map={"plan":"#1D4ED8","actual":"#38BDF8","ng":"#DC2626"}, template="plotly_white", labels={"value":"Jumlah (pcs)", "tanggal":"Tanggal", "variable":""})
        fig1.update_layout(height=400, legend_title=f"Line: {pilihan_grafik}")
        fig1.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
        st.plotly_chart(fig1, use_container_width=True)
    with col_b:
        fig2 = px.bar(daily, x="tanggal", y="gap", title=f"GAP Harian - {pilihan_grafik}", color="gap", color_continuous_scale=["#DC2626","#DBEAFE","#1D4ED8"], template="plotly_white", labels={"gap":"GAP (pcs)", "tanggal":"Tanggal"})
        fig2.update_layout(height=400)
        fig2.update_traces(texttemplate='%{y:+,.0f}', textposition='outside')
        st.plotly_chart(fig2, use_container_width=True)
    st.download_button("⬇️ Download GAP + NG Harian (Excel)", data=download_excel(daily, "gap_ng_harian"), file_name="GAP_NG_Harian.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_daily")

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

    st.subheader("📊 Actual Per Line")
    daily_line = filtered.groupby(["tanggal","line"])[["plan","actual"]].sum().reset_index()
    daily_line["tanggal"] = daily_line["tanggal"].astype(str)
    fig_line = px.bar(daily_line, x="tanggal", y="actual", color="line", barmode="group", title="Actual Per Line Per Hari", template="plotly_white", labels={"actual":"Actual (pcs)", "tanggal":"Tanggal", "line":"Nama Line"}, color_discrete_sequence=px.colors.sequential.Blues_r)
    fig_line.update_layout(height=420)
    st.plotly_chart(fig_line, use_container_width=True)

    st.subheader("📊 Grafik GAP Per Line")
    fig3 = px.bar(per_line, x="gap", y="line", orientation="h", title=f"GAP Per Line - Urut: {urut_line}", color="gap", color_continuous_scale=["#DC2626","#DBEAFE","#1D4ED8"], template="plotly_white", hover_data=["plan","actual","ng","achievement","status"])
    fig3.update_layout(height=max(350, len(per_line)*35))
    st.plotly_chart(fig3, use_container_width=True)
    fig_ng_line2 = px.bar(per_line, x="ng", y="line", orientation="h", title="❌ NG Per Line - Bar Merah", color="ng", color_continuous_scale=["#FECACA","#DC2626","#7F1D1D"], template="plotly_white", hover_data=["plan","actual","ng","ng_rate"])
    fig_ng_line2.update_layout(height=max(350, len(per_line)*35))
    fig_ng_line2.update_traces(texttemplate='%{x:,.0f}', textposition='outside')
    st.plotly_chart(fig_ng_line2, use_container_width=True)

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

with tab_stock:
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
                    fig_stock = px.line(satu, x="tanggal_str", y="stock", markers=True, title=f"Stock Harian: {pilihan_part}", template="plotly_white", color_discrete_sequence=["#1D4ED8"])
                    fig_stock.update_layout(height=350); st.plotly_chart(fig_stock, use_container_width=True)
            else:
                st.warning("Tidak ketemu. Coba ketik yang lain, misal D17N atau FIP A.")
    else:
        st.info("Upload Excel dulu biar menu Stock muncul.")

# --- KIRIM KE TELEGRAM ---
st.divider()
st.subheader("📩 Kirim ke Telegram")
st.write("Pencet tombol ini, laporan langsung masuk ke Telegram.")

if st.button("🚀 Kirim Laporan ke Telegram"):
    try:
        token = st.secrets["TELEGRAM_TOKEN"]
        chat_id = st.secrets["TELEGRAM_CHAT_ID"]
        pesan = "📊 LAPORAN GAP PRODUKSI UNICRAFT\n\nData terbaru sudah di-upload.\nCek dashboard lengkap di sini:\nhttps://gap-unicraft.streamlit.app"
        url = f"https://api.telegram.org/bot{token}/sendMessage"
        r = requests.post(url, data={"chat_id": chat_id, "text": pesan})
        if r.status_code == 200:
            st.success("Berhasil terkirim ke Telegram! ✅ Cek Telegram min")
        else:
            st.error(f"Gagal kirim: {r.text}")
    except Exception as e:
        st.error(f"Error: {e}")
        st.info("Pastikan TELEGRAM_TOKEN & TELEGRAM_CHAT_ID udah diisi di Settings > Secrets Streamlit ya min")

st.caption("PT UNICRAFT • Made for Monitoring Produksi • Nuansa Biru • NG Merah")
