import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date, datetime
import os
from io import BytesIO
import requests
import time

st.set_page_config(page_title="GAP Produksi - UNICRAFT NAGURA INDONESIA", layout="wide", page_icon="📊", initial_sidebar_state="expanded")

try:
    from streamlit_autorefresh import st_autorefresh
    ADA_AUTOREfresh = True
except:
    ADA_AUTOREfresh = False

# ===== FILE EXCEL DI SERVER - NAMA PATEN, DITIMPA n8n TERUS =====
FILE_SERVER = r"\\vidnsv01\PPIC\UNI_Automation\justcalc\Production Plan & Stock Monitoring.xlsx"
# Kalau di komputer yang ada Z:-nya, ini sama aja:
# FILE_SERVER = r"Z:\PPIC\UNI_Automation\justcalc\Production Plan & Stock Monitoring.xlsx"

with st.sidebar:
    st.header("📺 Mode TV / Monitor")
    auto_on = st.checkbox("✅ Auto Refresh (buat TV)", value=True)
    if auto_on:
        interval_pilih = st.selectbox("Refresh tiap:", ["30 detik", "1 menit", "5 menit", "10 menit"], index=1)
        interval_ms = {"30 detik": 30000, "1 menit": 60000, "5 menit": 300000, "10 menit": 600000}[interval_pilih]
        if ADA_AUTOREfresh:
            st_autorefresh(interval=interval_ms, key="autorefresh_tv")
            st.success(f"🔄 Auto refresh ON - tiap {interval_pilih}")
        else:
            st.warning("Tambahin `streamlit-autorefresh` di requirements.txt dulu min.")
            time.sleep(interval_ms // 1000)
            st.rerun()
    st.divider()
    st.header("📂 Sumber Data")
    st.caption("Data dari server, di-update otomatis sama n8n. TV gak usah upload lagi.")
    if os.path.exists(FILE_SERVER):
        mtime = datetime.fromtimestamp(os.path.getmtime(FILE_SERVER))
        st.success(f"✅ File ketemu\n{os.path.basename(FILE_SERVER)}\nTerakhir update: {mtime.strftime('%d %b %Y %H:%M:%S')}")
    else:
        st.error(f"❌ File belum ketemu:\n{FILE_SERVER}\nCek n8n-nya min.")

def download_excel(df, nama_file):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="GAP")
        ws = writer.sheets["GAP"]
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
    return output.getvalue()

COLGROUP = '<colgroup><col style="width:20%"><col style="width:11%"><col style="width:11%"><col style="width:11%"><col style="width:12%"><col style="width:10%"><col style="width:11%"><col style="width:14%"></colgroup>'
COLGROUP_PART = '<colgroup><col style="width:10%"><col style="width:16%"><col style="width:18%"><col style="width:8%"><col style="width:8%"><col style="width:8%"><col style="width:8%"><col style="width:7%"><col style="width:7%"><col style="width:10%"></colgroup>'

def buat_tabel_cantik(df_tabel, kolom_angka=[]):
    cols = df_tabel.columns.tolist()
    html = f'<div class="tabel-wrap"><table class="tabel-cantik">{COLGROUP}<thead><tr>'
    for c in cols:
        html += f'<th>{c}</th>'
    html += '</tr></thead><tbody>'
    for _, row in df_tabel.iterrows():
        is_total = "TOTAL" in str(row[cols[0]])
        tr_class = ' class="baris-total-grup"' if is_total else ''
        html += f'<tr{tr_class}>'
        for c in cols:
            v = row[c]
            cls = ""
            txt = str(v)
            if c in kolom_angka and isinstance(v, (int, float)):
                txt = f"{v:,.2f}" if c in ["achievement","ng_rate"] else f"{v:,.0f}"
                cls = "num"
                if c == "gap":
                    cls += " gap-plus" if v > 0 else (" gap-minus" if v < 0 else "")
            if c == "status":
                if "Surplus" in str(v):
                    txt = '<span class="badge-sukses">🟢 Surplus</span>'
                elif "Shortage" in str(v):
                    txt = '<span class="badge-bahaya">🔴 Shortage</span>'
                else:
                    txt = '<span class="badge-netral">⚪ Pas</span>'
                html += f'<td>{txt}</td>'
                continue
            html += f'<td class="{cls}">{txt}</td>'
        html += '</tr>'
    html += '</tbody></table></div>'
    return html

def buat_tabel_sticky(df_tabel):
    cols = df_tabel.columns.tolist()
    html = '<div class="sticky-wrap"><table class="sticky-table tabel-cantik"><thead><tr>'
    for c in cols:
        html += f'<th>{c}</th>'
    html += '</tr></thead><tbody>'
    for _, row in df_tabel.iterrows():
        html += '<tr>'
        for c in cols:
            v = row[c]
            if isinstance(v, (int, float)):
                html += f'<td class="num">{v:,.0f}</td>'
            else:
                html += f'<td>{v}</td>'
        html += '</tr>'
    html += '</tbody></table></div>'
    return html

def ambil_grup_line(nama_line):
    teks = str(nama_line).strip()
    teks_low = teks.lower()
    if teks_low.startswith("delivery") or teks_low.startswith("incoming") or teks_low.startswith("outgoing"):
        return "PPIC"
    if teks_low.startswith("gr") or teks_low.startswith("tb") or teks_low.startswith("polishing"):
        return "GR & TB"
    if teks_low.startswith("str") or teks_low.startswith("washing") or teks_low.startswith("ihr") or teks_low.startswith("jikitan"):
        return "STR-Washing-IHR-Jikitan"
    if teks_low.startswith("tanzou") or teks_low.startswith("star") or teks_low.startswith("handpress"):
        return "Tanzou"
    kata = teks.split()
    if len(kata) == 0:
        return teks
    return kata[0]

def fmt_status(s):
    if "Surplus" in str(s):
        return '<span class="badge-sukses">🟢 Surplus</span>'
    if "Shortage" in str(s):
        return '<span class="badge-bahaya">🔴 Shortage</span>'
    return '<span class="badge-netral">⚪ Pas</span>'

def buat_tabel_part_html(df_part):
    html = f'<div class="tabel-wrap tabel-part-wrap"><table class="tabel-cantik tabel-part">{COLGROUP_PART}<thead><tr><th>Project</th><th>Part Number</th><th>Part Name</th><th>Plan</th><th>Actual</th><th>GAP</th><th>Ach</th><th>NG</th><th>NG Rate</th><th>Status</th></tr></thead><tbody>'
    for _, r in df_part.iterrows():
        gap_cls = "gap-plus" if r["gap"] > 0 else ("gap-minus" if r["gap"] < 0 else "")
        html += f'<tr><td>{r["project"]}</td><td>{r["part_number"]}</td><td>{r["part_name"]}</td><td class="num">{r["plan"]:,.0f}</td><td class="num">{r["actual"]:,.0f}</td><td class="num {gap_cls}">{r["gap"]:+,.0f}</td><td class="num">{r["achievement"]:.2f}</td><td class="num">{r["ng"]:,.0f}</td><td class="num">{r["ng_rate"]:.2f}</td><td>{fmt_status(r["status"])}</td></tr>'
    html += '</tbody></table></div>'
    return html

def buat_baris_total(nama, plan, act, gap, ach, ng, ngrate, status, is_grup=True):
    gap_cls = "gap-plus" if gap > 0 else ("gap-minus" if gap < 0 else "")
    emoji = "🟢" if gap > 0 else ("🔴" if gap < 0 else "⚪")
    cls = "row-total" if is_grup else "row-line"
    return f'''<div class="{cls}"><span class="c-line">{emoji} {nama}</span><span class="c-num">{plan:,.0f}</span><span class="c-num">{act:,.0f}</span><span class="c-num {gap_cls}">{gap:+,.0f}</span><span class="c-num">{ach:.2f}</span><span class="c-num">{ng:,.0f}</span><span class="c-num">{ngrate:.2f}</span><span class="c-status">{fmt_status(status)}</span></div>'''

def buat_grup_html(nama_grup, tot_plan, tot_act, tot_gap, tot_ach, tot_ng, tot_ngrate, tot_status, df_rinci, df_filtered_grup):
    html = f'''<details class="grup-details"><summary class="grup-summary">{buat_baris_total(f"{nama_grup} - TOTAL", tot_plan, tot_act, tot_gap, tot_ach, tot_ng, tot_ngrate, tot_status, True)}</summary><div class="grup-isi">'''
    for _, r in df_rinci.iterrows():
        nama_line = str(r["line"]).replace("    ↳ ", "").strip()
        html += f'''<details class="line-details"><summary class="line-summary">{buat_baris_total(f"↳ {nama_line}", r["plan"], r["actual"], r["gap"], r["achievement"], r["ng"], r["ng_rate"], r["status"], False)}</summary><div class="line-isi">'''
        df_line = df_filtered_grup[df_filtered_grup["line"] == nama_line]
        if len(df_line) > 0:
            df_part = df_line.groupby(["project","part_number","part_name"])[["plan","actual","ng"]].sum().reset_index()
            df_part["gap"] = df_part["actual"] - df_part["plan"]
            df_part["achievement"] = (df_part["actual"] / df_part["plan"].replace(0, pd.NA) * 100).fillna(0).round(2)
            df_part["ng_rate"] = (df_part["ng"] / df_part["actual"].replace(0, pd.NA) * 100).fillna(0).round(2)
            df_part["status"] = df_part["gap"].apply(lambda x: "Surplus" if x > 0 else ("Shortage" if x < 0 else "Pas"))
            df_part = df_part.sort_values("gap")
            html += buat_tabel_part_html(df_part)
        else:
            html += '<div style="padding:10px;color:#64748B;">Tidak ada part di line ini.</div>'
        html += '</div></details>'
    html += '</div></details>'
    return html

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;700;800&display=swap');
    html, body, [class*="css"] { font-family: 'Plus Jakarta Sans', sans-serif; }
    .stApp { background: linear-gradient(180deg, #E0F2FE 0%, #F0F9FF 35%, #F8FAFC 100%); }
    .block-container { padding-top: 16px; padding-bottom: 24px; max-width: 1420px; }
    .header-blue-light { background: linear-gradient(135deg, #0284C7 0%, #38BDF8 55%, #7DD3FC 100%); padding: 26px 28px; border-radius: 22px; color: white; box-shadow: 0 12px 28px rgba(2,132,199,0.25); margin-bottom: 14px; display: flex; justify-content: space-between; align-items: center; gap: 20px; border: 1px solid rgba(255,255,255,0.4); }
    .header-blue-light h1 { margin: 0; font-size: 26px; font-weight: 800; line-height: 1.1; letter-spacing: -0.5px; text-shadow: 0 2px 8px rgba(0,0,0,0.10); white-space: nowrap; }
    .header-blue-light p { margin: 10px 0 0 0; opacity: 0.95; font-size: 14px; }
    .badge-light { background: white; color: #0369A1; padding: 7px 14px; border-radius: 100px; font-size: 11px; font-weight: 800; letter-spacing: 1px; display: inline-block; box-shadow: 0 2px 8px rgba(0,0,0,0.10); }
    .header-right { background: rgba(255,255,255,0.92); color: #0C4A6E; border-radius: 16px; padding: 13px 18px; text-align: right; min-width: 180px; box-shadow: 0 4px 14px rgba(0,0,0,0.08); flex-shrink: 0; }
    .header-right b { font-size: 17px; display: block; }
    .header-right span { font-size: 12px; color: #64748B; }
    .live { color: #16A34A; font-weight: 800; }
    .kpi-row { display: flex; gap: 8px; margin-bottom: 8px; }
    .kpi { flex: 1; background: white; border-radius: 10px; padding: 8px 10px; border: 1px solid #BAE6FD; box-shadow: 0 1px 6px rgba(2,132,199,0.06); position: relative; overflow: hidden; }
    .kpi::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 2px; background: linear-gradient(90deg, #0284C7, #38BDF8, #7DD3FC); }
    .kpi label { font-size: 9px; font-weight: 800; letter-spacing: 0.6px; color: #64748B; text-transform: uppercase; }
    .kpi .val { font-size: 18px; font-weight: 800; color: #0C4A6E; margin: 2px 0 1px 0; line-height: 1; }
    .kpi .sub { font-size: 10px; color: #94A3B8; }
    .kpi .icon { position: absolute; right: 8px; top: 7px; font-size: 14px; }
    .ng-row { display: flex; gap: 8px; margin-bottom: 10px; }
    .ng-card2 { flex: 1; background: white; border: 1px solid #FECACA; border-radius: 10px; padding: 8px 10px; display: flex; justify-content: space-between; align-items: center; box-shadow: 0 1px 6px rgba(220,38,38,0.05); border-left: 3px solid #DC2626; }
    .ng-card2 b { color: #991B1B; font-size: 10px; letter-spacing: 0.4px; }
    .ng-card2 .big { font-size: 18px; font-weight: 800; color: #991B1B; line-height: 1; margin-top: 2px; }
    .ng-card2 .small { font-size: 10px; color: #7F1D1D; opacity: 0.7; }
    .section-box { background: white; border-radius: 20px; padding: 22px; border: 1px solid #E0F2FE; box-shadow: 0 4px 16px rgba(2,132,199,0.07); margin-bottom: 16px; }
    .section-box h3 { color: #0369A1 !important; border-left: 6px solid #38BDF8 !important; padding-left: 12px; font-size: 19px !important; }
    button[data-baseweb="tab"] { font-size: 15px; font-weight: 700; color: #64748B; padding: 11px 22px; }
    button[data-baseweb="tab"][aria-selected="true"] { color: white !important; background: #0284C7 !important; border-radius: 12px 12px 0 0 !important; }
    .stDownloadButton button, .stButton button { background: linear-gradient(90deg, #0284C7, #38BDF8) !important; color: white !important; border: none !important; border-radius: 12px !important; font-weight: 700 !important; padding: 11px 18px !important; box-shadow: 0 6px 16px rgba(2,132,199,0.25) !important; }
    section[data-testid="stSidebar"] { background: linear-gradient(180deg, #FFFFFF 0%, #E0F2FE 100%); border-right: 2px solid #BAE6FD; }
    .footer { text-align: center; color: #94A3B8; font-size: 12px; margin-top: 18px; }
    .footer b { color: #0284C7; }
    .tabel-wrap { overflow-x: auto; border: 1px solid #BAE6FD; border-radius: 14px; box-shadow: 0 2px 10px rgba(2,132,199,0.06); }
    .tabel-cantik { border-collapse: separate; border-spacing: 0; width: 100%; font-size: 13px; background: white; table-layout: fixed; }
    .tabel-cantik thead th { background: linear-gradient(180deg, #0284C7, #0369A1); color: white; font-weight: 700; padding: 11px 12px; text-align: left; white-space: nowrap; text-transform: capitalize; overflow: hidden; }
    .tabel-cantik thead th:first-child { border-top-left-radius: 14px; }
    .tabel-cantik thead th:last-child { border-top-right-radius: 14px; }
    .tabel-cantik tbody td { padding: 10px 12px; border-bottom: 1px solid #E0F2FE; color: #334155; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .tabel-cantik tbody tr:nth-child(even) td { background: #F0F9FF; }
    .tabel-cantik tbody tr:hover td { background: #E0F2FE !important; }
    .tabel-cantik td.num { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; }
    .tabel-cantik td.gap-plus { color: #16A34A; font-weight: 800; }
    .tabel-cantik td.gap-minus { color: #DC2626; font-weight: 800; }
    .badge-sukses { background: #DCFCE7; color: #166534; padding: 4px 10px; border-radius: 100px; font-weight: 700; font-size: 12px; white-space: nowrap; display: inline-block; min-width: 92px; text-align: center; }
    .badge-bahaya { background: #FEE2E2; color: #991B1B; padding: 4px 10px; border-radius: 100px; font-weight: 700; font-size: 12px; white-space: nowrap; display: inline-block; min-width: 92px; text-align: center; }
    .badge-netral { background: #F1F5F9; color: #475569; padding: 4px 10px; border-radius: 100px; font-weight: 700; font-size: 12px; white-space: nowrap; display: inline-block; min-width: 92px; text-align: center; }
    .sticky-wrap { overflow-x: auto; max-width: 100%; border: 1px solid #BAE6FD; border-radius: 14px; box-shadow: 0 2px 10px rgba(2,132,199,0.06); }
    .sticky-table { border-collapse: separate; border-spacing: 0; width: max-content; min-width: 100%; font-size: 13px; }
    .sticky-table th, .sticky-table td { padding: 9px 12px; border-bottom: 1px solid #E0F2FE; border-right: 1px solid #E0F2FE; white-space: nowrap; text-align: right; }
    .sticky-table th:nth-child(1), .sticky-table td:nth-child(1), .sticky-table th:nth-child(2), .sticky-table td:nth-child(2), .sticky-table th:nth-child(3), .sticky-table td:nth-child(3), .sticky-table th:nth-child(4), .sticky-table td:nth-child(4) { text-align: left; }
    .sticky-table thead th { background: #0284C7; color: white; font-weight: 700; position: sticky; top: 0; z-index: 3; }
    .sticky-table th:nth-child(1), .sticky-table td:nth-child(1) { position: sticky; left: 0; z-index: 2; background: white; min-width: 170px; }
    .sticky-table th:nth-child(2), .sticky-table td:nth-child(2) { position: sticky; left: 170px; z-index: 2; background: white; min-width: 140px; }
    .sticky-table th:nth-child(3), .sticky-table td:nth-child(3) { position: sticky; left: 310px; z-index: 2; background: white; min-width: 110px; }
    .sticky-table th:nth-child(4), .sticky-table td:nth-child(4) { position: sticky; left: 420px; z-index: 2; background: white; min-width: 90px; box-shadow: 2px 0 6px rgba(0,0,0,0.06); }
    .sticky-table thead th:nth-child(1), .sticky-table thead th:nth-child(2), .sticky-table thead th:nth-child(3), .sticky-table thead th:nth-child(4) { z-index: 4; background: #0284C7; }
    .sticky-table tbody tr:nth-child(even) td { background: #F0F9FF; }
    .sticky-table tbody tr:nth-child(even) td:nth-child(1), .sticky-table tbody tr:nth-child(even) td:nth-child(2), .sticky-table tbody tr:nth-child(even) td:nth-child(3), .sticky-table tbody tr:nth-child(even) td:nth-child(4) { background: #F0F9FF; }
    .stock-date-box { background: #F0F9FF; border: 1px solid #BAE6FD; border-radius: 14px; padding: 14px; margin-bottom: 12px; }
    .baris-total-grup td { background: #E0F2FE !important; font-weight: 800 !important; color: #0C4A6E !important; border-top: 2px solid #0284C7 !important; border-bottom: 2px solid #0284C7 !important; }
    .baris-total-grup td:first-child { border-left: 4px solid #0284C7 !important; }
    .grup-details { border: 1px solid #BAE6FD; border-radius: 12px; margin-bottom: 6px; overflow: hidden; background: white; box-shadow: 0 1px 4px rgba(2,132,199,0.05); }
    .grup-summary { list-style: none; cursor: pointer; display: block; }
    .grup-summary::-webkit-details-marker { display: none; }
    .grup-summary:hover .row-total { background: #D6EDFD !important; }
    .grup-details[open] .grup-summary .row-total { background: #D6EDFD !important; }
    .grup-isi { border-top: 1px solid #E0F2FE; }
    .line-details { border-bottom: 1px solid #E0F2FE; }
    .line-summary { list-style: none; cursor: pointer; display: block; }
    .line-summary::-webkit-details-marker { display: none; }
    .line-summary:hover .row-line { background: #E0F2FE !important; }
    .line-details[open] .line-summary .row-line { background: #E0F2FE !important; font-weight: 800; }
    .line-isi { background: #F8FAFC; padding: 10px 10px 10px 22px; border-top: 1px solid #E0F2FE; }
    .tabel-part-wrap { margin: 0; }
    .tabel-part thead th { font-size: 12px; padding: 9px 8px; }
    .tabel-part tbody td { font-size: 12px; padding: 8px 8px; }
    .row-total, .row-line { display: flex; align-items: center; width: 100%; font-size: 13px; }
    .row-total { background: #E0F2FE; font-weight: 800; color: #0C4A6E; border-left: 4px solid #0284C7; border-top: 2px solid #0284C7; border-bottom: 2px solid #0284C7; padding: 10px 0; }
    .row-line { background: white; color: #334155; padding: 10px 0; }
    .row-line:nth-child(odd) { background: #F0F9FF; }
    .c-line { width: 20%; padding: 0 12px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-align: left; }
    .c-num { width: 11%; padding: 0 12px; text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; white-space: nowrap; }
    .c-num:nth-child(5) { width: 12%; }
    .c-num:nth-child(6) { width: 10%; }
    .c-num:nth-child(7) { width: 11%; }
    .c-status { width: 14%; padding: 0 12px; text-align: left; }
    .gap-plus { color: #16A34A; font-weight: 800; }
    .gap-minus { color: #DC2626; font-weight: 800; }
</style>
""", unsafe_allow_html=True)

today_str = datetime.now().strftime("%d %b %Y")
st.markdown(f"""<div class="header-blue-light"><div><span class="badge-light">PT UNICRAFT NAGURA INDONESIA • MONITORING PRODUKSI</span><h1 style="margin-top:12px;">📊 Dashboard GAP Plan vs Actual</h1><p>GAP = Actual - Plan &nbsp;•&nbsp; 🟢 Surplus &nbsp; 🔴 Shortage &nbsp; ❌ NG</p></div><div class="header-right"><b>{today_str}</b><span>Update Terakhir • Hari Ini</span><br><span class="live">● LIVE DASHBOARD</span></div></div>""", unsafe_allow_html=True)

@st.cache_data(ttl=60)
def load_from_excel_server(path):
    plan_df = pd.read_excel(path, sheet_name="n8n (target)")
    actual_df = pd.read_excel(path, sheet_name="n8n (prod stock)")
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

if os.path.exists(FILE_SERVER):
    plan_raw, actual_raw = load_from_excel_server(FILE_SERVER)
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
    st.warning(f"File {FILE_SERVER} belum ketemu di server. Cek n8n-nya udah nulis file belum min.")
    df = pd.DataFrame([
        {"tanggal": date(2026,12,1), "line":"FIP A","project":"D17N","part_number":"333244-55230","part_name":"Shaft D17N","plan":3600,"actual":3618,"ng":12},
        {"tanggal": date(2026,12,2), "line":"FIP B","project":"D21N","part_number":"33242-BZ060","part_name":"Shaft D21N","plan":3330,"actual":977,"ng":25},
        {"tanggal": date(2026,12,2), "line":"GR C","project":"D21N","part_number":"33242-BZ060","part_name":"Shaft D21N","plan":1000,"actual":900,"ng":5},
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
        <div class="kpi"><span class="icon">🎯</span><label>Total Plan</label><div class="val">{total_plan:,.0f}</div><div class="sub">pcs • Target</div></div>
        <div class="kpi"><span class="icon">✅</span><label>Total Actual</label><div class="val">{total_actual:,.0f}</div><div class="sub">pcs • Realisasi</div></div>
        <div class="kpi"><span class="icon">{gap_emoji}</span><label>Total GAP</label><div class="val" style="color:{gap_color}">{total_gap:+,.0f}</div><div class="sub">pcs • Actual - Plan</div></div>
        <div class="kpi"><span class="icon">🏆</span><label>Achievement</label><div class="val" style="color:#0284C7">{ach:.1f}%</div><div class="sub">Actual / Plan</div></div>
    </div>
    <div class="ng-row">
        <div class="ng-card2"><div><b>❌ TOTAL NG</b><div class="big">{total_ng:,.0f} pcs</div><div class="small">Dari Actual {total_actual:,.0f} pcs</div></div><div style="font-size:16px;">🚨</div></div>
        <div class="ng-card2"><div><b>📉 NG RATE</b><div class="big">{ng_rate_total:.2f}%</div><div class="small">NG / Actual x 100%</div></div><div style="font-size:16px;">📉</div></div>
    </div>
    """, unsafe_allow_html=True)

    per_line = filtered.groupby("line")[["plan","actual","ng"]].sum().reset_index()
    per_line["gap"] = per_line["actual"] - per_line["plan"]
    per_line["achievement"] = (per_line["actual"] / per_line["plan"].replace(0, pd.NA) * 100).fillna(0).round(2)
    per_line["ng_rate"] = (per_line["ng"] / per_line["actual"].replace(0, pd.NA) * 100).fillna(0).round(2)
    per_line["status"] = per_line["gap"].apply(lambda x: "🟢 Surplus" if x > 0 else ("🔴 Shortage" if x < 0 else "⚪ Pas"))
    per_line["grup"] = per_line["line"].apply(ambil_grup_line)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("🏭 GAP + NG Per Line - Klik TOTAL, Terus Klik Line-nya")
    st.caption("Klik FIP - TOTAL, terus klik FIP B, baru muncul Part No + GAP-nya.")
    col_u1, col_u2 = st.columns([1, 1])
    with col_u1:
        urut_line = st.selectbox("Urutkan Berdasar:", ["Nama Line A-Z", "GAP Paling Defisit (Kecil ke Besar)", "GAP Paling Surplus (Besar ke Kecil)", "NG Paling Banyak"], key="urut_line")
    with col_u2:
        cari_line = st.text_input("🔍 Cari Line", placeholder="Contoh: FIP B, PPIC, GR & TB, Tanzou...", key="cari_line")
    if cari_line:
        per_line = per_line[per_line["line"].astype(str).str.contains(cari_line, case=False, na=False) | per_line["grup"].astype(str).str.contains(cari_line, case=False, na=False)]

    st.markdown(f'<div class="tabel-wrap"><table class="tabel-cantik">{COLGROUP}<thead><tr><th>Line</th><th>Plan</th><th>Actual</th><th>GAP</th><th>Achievement</th><th>NG</th><th>NG Rate</th><th>Status</th></tr></thead></table></div>', unsafe_allow_html=True)

    daftar_grup_sorted = sorted(per_line["grup"].unique().tolist())
    if urut_line == "GAP Paling Defisit (Kecil ke Besar)":
        daftar_grup_sorted = sorted(daftar_grup_sorted, key=lambda g: per_line[per_line["grup"]==g]["gap"].sum())
    elif urut_line == "GAP Paling Surplus (Besar ke Kecil)":
        daftar_grup_sorted = sorted(daftar_grup_sorted, key=lambda g: per_line[per_line["grup"]==g]["gap"].sum(), reverse=True)
    elif urut_line == "NG Paling Banyak":
        daftar_grup_sorted = sorted(daftar_grup_sorted, key=lambda g: per_line[per_line["grup"]==g]["ng"].sum(), reverse=True)

    semua_html_grup = ""
    for nama_grup in daftar_grup_sorted:
        isi_grup = per_line[per_line["grup"] == nama_grup].copy()
        tot_plan = isi_grup["plan"].sum(); tot_act = isi_grup["actual"].sum(); tot_ng = isi_grup["ng"].sum()
        tot_gap = tot_act - tot_plan
        tot_ach = (tot_act / tot_plan * 100) if tot_plan else 0
        tot_ngrate = (tot_ng / tot_act * 100) if tot_act else 0
        tot_status = "🟢 Surplus" if tot_gap > 0 else ("🔴 Shortage" if tot_gap < 0 else "⚪ Pas")
        if urut_line == "GAP Paling Defisit (Kecil ke Besar)":
            isi_grup = isi_grup.sort_values("gap")
        elif urut_line == "GAP Paling Surplus (Besar ke Kecil)":
            isi_grup = isi_grup.sort_values("gap", ascending=False)
        elif urut_line == "NG Paling Banyak":
            isi_grup = isi_grup.sort_values("ng", ascending=False)
        else:
            isi_grup = isi_grup.sort_values("line")
        df_rinci = isi_grup.copy()
        df_rinci["line"] = "    ↳ " + df_rinci["line"].astype(str)
        df_rinci_show = df_rinci[["line","plan","actual","gap","achievement","ng","ng_rate","status"]]
        df_filtered_grup = filtered[filtered["line"].isin(isi_grup["line"].tolist())]
        semua_html_grup += buat_grup_html(nama_grup, tot_plan, tot_act, tot_gap, tot_ach, tot_ng, tot_ngrate, tot_status, df_rinci_show, df_filtered_grup)

    st.markdown(semua_html_grup, unsafe_allow_html=True)
    st.download_button("⬇️ Download GAP + NG Per Line (Excel)", data=download_excel(per_line[["line","plan","actual","gap","achievement","ng","ng_rate","status"]], "gap_ng_per_line"), file_name="GAP_NG_Per_Line.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_perline")
    st.markdown('</div>', unsafe_allow_html=True)

    pilihan_grafik = st.selectbox("Pilih Line yang mau diliat grafiknya (di bawah):", ["Semua Line (Total)"] + sorted(filtered["line"].unique().tolist()))
    if pilihan_grafik == "Semua Line (Total)":
        daily = filtered.groupby("tanggal")[["plan","actual","ng"]].sum().reset_index()
        judul_grafik = "Plan vs Actual vs NG Harian - Semua Line (Total)"
    else:
        daily = filtered[filtered["line"] == pilihan_grafik].groupby("tanggal")[["plan","actual","ng"]].sum().reset_index()
        judul_grafik = f"Plan vs Actual vs NG Harian - Line: {pilihan_grafik}"
    daily["gap"] = daily["actual"] - daily["plan"]
    daily["tanggal"] = daily["tanggal"].astype(str)

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("🔴 Detail Paling Defisit (Top 20)")
    detail = filtered.groupby(["line","project","part_name","part_number"])[["plan","actual","ng"]].sum().reset_index()
    detail = detail[["line","project","part_name","part_number","plan","actual","ng"]]
    detail["gap"] = detail["actual"] - detail["plan"]; detail = detail.sort_values("gap").head(20)
    st.markdown(buat_tabel_cantik(detail, kolom_angka=["plan","actual","ng","gap"]), unsafe_allow_html=True)
    st.download_button("⬇️ Download Defisit Top 20 (Excel)", data=download_excel(detail, "defisit"), file_name="GAP_Defisit_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_def")
    st.subheader("🟢 Detail Paling Surplus (Top 20)")
    detail2 = filtered.groupby(["line","project","part_name","part_number"])[["plan","actual","ng"]].sum().reset_index()
    detail2 = detail2[["line","project","part_name","part_number","plan","actual","ng"]]
    detail2["gap"] = detail2["actual"] - detail2["plan"]; detail2 = detail2.sort_values("gap", ascending=False).head(20)
    st.markdown(buat_tabel_cantik(detail2, kolom_angka=["plan","actual","ng","gap"]), unsafe_allow_html=True)
    st.download_button("⬇️ Download Surplus Top 20 (Excel)", data=download_excel(detail2, "surplus"), file_name="GAP_Surplus_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_sur")
    st.subheader("❌ Detail NG Paling Banyak (Top 20)")
    detail_ng = filtered.groupby(["line","project","part_name","part_number"])[["plan","actual","ng"]].sum().reset_index()
    detail_ng = detail_ng[["line","project","part_name","part_number","plan","actual","ng"]]
    detail_ng["gap"] = detail_ng["actual"] - detail_ng["plan"]; detail_ng = detail_ng.sort_values("ng", ascending=False).head(20)
    st.markdown(buat_tabel_cantik(detail_ng, kolom_angka=["plan","actual","ng","gap"]), unsafe_allow_html=True)
    st.download_button("⬇️ Download NG Top 20 (Excel)", data=download_excel(detail_ng, "ng_top"), file_name="NG_Top20.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_ngtop")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("## 📊 Semua Diagram - Di Bawah")
    st.caption("Scroll ke bawah buat liat grafiknya min 👇")

    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("📈 Plan vs Actual + NG Harian Per Line")
    col_a, col_b = st.columns(2)
    with col_a:
        fig1 = px.bar(daily, x="tanggal", y=["plan","actual","ng"], barmode="group", title=judul_grafik, color_discrete_map={"plan":"#0284C7","actual":"#7DD3FC","ng":"#DC2626"}, template="plotly_white", labels={"value":"Jumlah (pcs)", "tanggal":"Tanggal", "variable":""})
        fig1.update_layout(height=400, legend_title=f"Line: {pilihan_grafik}")
        fig1.update_traces(texttemplate='%{y:,.0f}', textposition='outside')
        st.plotly_chart(fig1, use_container_width=True)
    with col_b:
        fig2 = px.bar(daily, x="tanggal", y="gap", title=f"GAP Harian - {pilihan_grafik}", color="gap", color_continuous_scale=["#DC2626","#BAE6FD","#0284C7"], template="plotly_white", labels={"gap":"GAP (pcs)", "tanggal":"Tanggal"})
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
    fig_line = px.bar(daily_line, x="tanggal", y="actual", color="line", barmode="group", title="Actual Per Line Per Hari", template="plotly_white", labels={"actual":"Actual (pcs)", "tanggal":"Tanggal", "line":"Nama Line"}, color_discrete_sequence=["#0284C7","#38BDF8","#7DD3FC","#0EA5E9","#0369A1"])
    fig_line.update_layout(height=420)
    st.plotly_chart(fig_line, use_container_width=True)
    fig3 = px.bar(per_line, x="gap", y="line", orientation="h", title=f"GAP Per Line - Urut: {urut_line}", color="gap", color_continuous_scale=["#DC2626","#BAE6FD","#0284C7"], template="plotly_white", hover_data=["plan","actual","ng","achievement","status"])
    fig3.update_layout(height=max(350, len(per_line)*35))
    st.plotly_chart(fig3, use_container_width=True)
    fig_ng_line2 = px.bar(per_line, x="ng", y="line", orientation="h", title="❌ NG Per Line - Bar Merah", color="ng", color_continuous_scale=["#FECACA","#DC2626","#7F1D1D"], template="plotly_white", hover_data=["plan","actual","ng","ng_rate"])
    fig_ng_line2.update_layout(height=max(350, len(per_line)*35))
    fig_ng_line2.update_traces(texttemplate='%{x:,.0f}', textposition='outside')
    st.plotly_chart(fig_ng_line2, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

with tab_stock:
    st.markdown('<div class="section-box">', unsafe_allow_html=True)
    st.subheader("📦 Cek Stock Part Harian")
    st.caption("Search bisa pake: Part Name / Part Number / Project / Line + Pilih Tanggal")
    if stock_raw is not None:
        monitor_vals = stock_raw["Monitoring"].dropna().unique().tolist()
        stock_candidates = [m for m in monitor_vals if "stock" in str(m).lower() or "ending" in str(m).lower() or "balance" in str(m).lower() or "sisa" in str(m).lower()]
        if not stock_candidates:
            stock_candidates = [m for m in monitor_vals if m != "Production"]
        stock_monitor = stock_candidates[0] if stock_candidates else None
        if stock_monitor:
            st.success(f"Data stock dari Monitoring = `{stock_monitor}`")
            stock_df = transform(stock_raw, "stock", stock_monitor)
            stock_df = stock_df[(stock_df["line"].isin(sel_lines)) & (stock_df["tanggal"] >= date_range[0]) & (stock_df["tanggal"] <= date_range[1])]
            st.markdown('<div class="stock-date-box">', unsafe_allow_html=True)
            st.markdown("**📅 Pilih Tanggal**")
            col_tgl1, col_tgl2, col_tgl3 = st.columns([1, 2, 1])
            with col_tgl1:
                mode_tgl = st.radio("Mode:", ["Semua Tanggal", "Pilih Tanggal"], horizontal=True, key="mode_tgl_stock")
            with col_tgl2:
                cari = st.text_input("🔍 Cari Part Name / Part Number / Project / Line", placeholder="Contoh: Shaft / 333244 / D17N / FIP A", key="cari_stock")
            with col_tgl3:
                sort_stock = st.selectbox("Urutkan", ["Stock Paling Kecil", "Stock Paling Besar", "Nama Part A-Z"], key="sort_stock")
            tgl_pilih = None
            if mode_tgl == "Pilih Tanggal":
                daftar_tgl = sorted(stock_df["tanggal"].unique().tolist())
                tgl_pilih = st.selectbox("📅 Pilih Tanggal:", daftar_tgl, index=len(daftar_tgl)-1, format_func=lambda x: x.strftime("%d %b %Y"))
                st.info(f"Menampilkan stock tanggal **{tgl_pilih.strftime('%d %b %Y')}** aja min.")
            st.markdown('</div>', unsafe_allow_html=True)
            if tgl_pilih is not None:
                stock_view = stock_df[stock_df["tanggal"] == tgl_pilih].copy()
            else:
                stock_view = stock_df.copy()
            if cari:
                mask = (
                    stock_view["part_number"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_view["part_name"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_view["project"].astype(str).str.contains(cari, case=False, na=False) |
                    stock_view["line"].astype(str).str.contains(cari, case=False, na=False)
                )
                stock_view = stock_view[mask].copy()
            if len(stock_view) > 0:
                if tgl_pilih is not None:
                    tampil = stock_view[["part_name","part_number","line","project","stock"]].copy()
                    tampil = tampil.rename(columns={"stock": f"Stock {tgl_pilih.strftime('%d %b %Y')}"})
                    if sort_stock == "Stock Paling Kecil":
                        tampil = tampil.sort_values(f"Stock {tgl_pilih.strftime('%d %b %Y')}")
                    elif sort_stock == "Stock Paling Besar":
                        tampil = tampil.sort_values(f"Stock {tgl_pilih.strftime('%d %b %Y')}", ascending=False)
                    else:
                        tampil = tampil.sort_values("part_name")
                    st.markdown(buat_tabel_cantik(tampil, kolom_angka=[f"Stock {tgl_pilih.strftime('%d %b %Y')}"]), unsafe_allow_html=True)
                    st.download_button("⬇️ Download Stock Tanggal Ini (Excel)", data=download_excel(tampil, "stock_tgl"), file_name=f"Stock_{tgl_pilih}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_stock_tgl")
                else:
                    pivot = stock_view.pivot_table(index=["line","project","part_name","part_number"], columns="tanggal", values="stock", aggfunc="sum").fillna(0)
                    last_col = pivot.columns.max(); pivot["Stock Terakhir"] = pivot[last_col]; pivot = pivot.reset_index()
                    if sort_stock == "Stock Paling Kecil":
                        pivot = pivot.sort_values("Stock Terakhir")
                    elif sort_stock == "Stock Paling Besar":
                        pivot = pivot.sort_values("Stock Terakhir", ascending=False)
                    else:
                        pivot = pivot.sort_values("part_name")
                    kolom_depan = ["part_name", "part_number", "line", "project"]
                    kolom_lain = [c for c in pivot.columns if c not in kolom_depan]
                    pivot_sticky = pivot[kolom_depan + kolom_lain]
                    st.markdown(buat_tabel_sticky(pivot_sticky), unsafe_allow_html=True)
                    st.caption("👈 Geser ke kanan, Part Name, Part Number, Line & Project tetep diem di kiri.")
                    st.download_button("⬇️ Download Stock (Excel Rapi)", data=download_excel(pivot, "stock"), file_name="Stock_Part.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_stock")
                st.markdown("---")
                st.markdown("**📊 Grafik Stock 1 Part - Di Bawah**")
                pilihan_part = st.selectbox("Pilih part buat liat grafik harian", stock_view["part_name"].astype(str) + " - " + stock_view["part_number"].astype(str))
                if pilihan_part:
                    kode = pilihan_part.split(" - ")[-1]
                    satu = stock_view[stock_view["part_number"].astype(str) == kode].sort_values("tanggal")
                    satu["tanggal_str"] = satu["tanggal"].astype(str)
                    fig_stock = px.line(satu, x="tanggal_str", y="stock", markers=True, title=f"Stock Harian: {pilihan_part}", template="plotly_white", color_discrete_sequence=["#0284C7"])
                    fig_stock.update_layout(height=350); st.plotly_chart(fig_stock, use_container_width=True)
            else:
                st.warning("Tidak ketemu. Coba ketik yang lain, misal D17N atau FIP A.")
    else:
        st.info("File di server belum ketemu, cek n8n-nya min.")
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

st.markdown('<div class="footer"><b>PT UNICRAFT NAGURA INDONESIA</b> • Monitoring Produksi • Biru Muda</div>', unsafe_allow_html=True)
