import requests
import pandas as pd
import time
from datetime import datetime

TOKEN = "TOKEN_MIN_YANG_BARU"  # token @gap_unicraft_bot
URL = f"https://api.telegram.org/bot{TOKEN}"

# GANTI INI pake link Excel min di GitHub (Raw)
# Caranya: upload monitoring.xlsx ke GitHub > klik file > Raw > copy linknya
EXCEL_URL = "https://raw.githubusercontent.com/USERNAME_MIN/gap-unicraft/main/monitoring.xlsx"

def load_data():
    try:
        plan_df = pd.read_excel(EXCEL_URL, sheet_name="n8n (target)")
        actual_df = pd.read_excel(EXCEL_URL, sheet_name="n8n (prod stock)")
        return plan_df, actual_df
    except:
        return None, None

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

def kirim(chat_id, teks):
    requests.post(f"{URL}/sendMessage", data={"chat_id": chat_id, "text": teks})

def handle_pesan(chat_id, teks):
    teks = teks.strip()
    low = teks.lower()

    if low in ["/start", "start", "hi", "halo"]:
        kirim(chat_id, "👋 HALO MIN! Bot UNICRAFT siap!\n\nCara pakai:\n\n1️⃣ Cek Stock:\n/stock 14-12-2026 333244\n/stock 14-12-2026\n\n2️⃣ Cek GAP:\n/gap 14-12-2026\n\n3️⃣ Cek Planning:\n/plan 14-12-2026\n\nFormat tanggal: DD-MM-YYYY\nContoh: 14-12-2026")
        return

    # --- 1. STOCK ---
    if low.startswith("/stock"):
        try:
            parts = teks.split()
            tgl_str = parts[1] if len(parts) > 1 else datetime.now().strftime("%d-%m-%Y")
            cari_part = parts[2] if len(parts) > 2 else ""
            tgl = datetime.strptime(tgl_str, "%d-%m-%Y").date()
            _, actual_raw = load_data()
            if actual_raw is None:
                kirim(chat_id, "❌ Excel belum ketemu. Upload dulu monitoring.xlsx ke GitHub min.")
                return
            # Cari monitoring stock
            monitor_vals = actual_raw["Monitoring"].dropna().unique().tolist()
            stock_mon = [m for m in monitor_vals if "stock" in str(m).lower() or "ending" in str(m).lower() or "balance" in str(m).lower()]
            stock_mon = stock_mon[0] if stock_mon else [m for m in monitor_vals if m != "Production"][0]
            stock_df = transform(actual_raw, "stock", stock_mon)
            hasil = stock_df[stock_df["tanggal"] == tgl]
            if cari_part:
                hasil = hasil[hasil["part_number"].astype(str).str.contains(cari_part, case=False, na=False) | hasil["part_name"].astype(str).str.contains(cari_part, case=False, na=False)]
            if len(hasil) == 0:
                kirim(chat_id, f"❌ Gak ada stock tanggal {tgl_str} untuk part '{cari_part}'")
                return
            pesan = f"📦 STOCK - {tgl_str}\nPT UNICRAFT NAGURA\n\n"
            for _, r in hasil.head(20).iterrows():
                pesan += f"• {r['part_number']} - {r['part_name']}\n  Line: {r['line']} | {r['project']}\n  Stock: {r['stock']:,.0f} pcs\n\n"
            kirim(chat_id, pesan)
        except Exception as e:
            kirim(chat_id, "⚠️ Format salah min.\nContoh bener:\n/stock 14-12-2026 333244\n/stock 14-12-2026")
        return

    # --- 2. GAP ---
    if low.startswith("/gap"):
        try:
            parts = teks.split()
            tgl_str = parts[1] if len(parts) > 1 else datetime.now().strftime("%d-%m-%Y")
            tgl = datetime.strptime(tgl_str, "%d-%m-%Y").date()
            plan_raw, actual_raw = load_data()
            plan = transform(plan_raw, "plan", "Plan")
            actual = transform(actual_raw, "actual", "Production")
            df = pd.merge(plan, actual, on=["tanggal","line","project","part_number","part_name"], how="outer").fillna(0)
            df = df[df["tanggal"] == tgl]
            if len(df) == 0:
                kirim(chat_id, f"❌ Gak ada data GAP tanggal {tgl_str}")
                return
            total_plan = df["plan"].sum(); total_actual = df["actual"].sum(); total_gap = total_actual - total_plan
            ach = total_actual/total_plan*100 if total_plan else 0
            per_line = df.groupby("line")[["plan","actual"]].sum().reset_index()
            per_line["gap"] = per_line["actual"] - per_line["plan"]
            pesan = f"📊 GAP PRODUKSI - {tgl_str}\nPT UNICRAFT NAGURA\n\n🎯 Plan: {total_plan:,.0f} pcs\n✅ Actual: {total_actual:,.0f} pcs\n{'🟢' if total_gap>=0 else '🔴'} GAP: {total_gap:+,.0f} pcs\n🏆 Achievement: {ach:.1f}%\n\nPer Line:\n"
            for _, r in per_line.iterrows():
                pesan += f"• {r['line']}: Plan {r['plan']:,.0f} | Actual {r['actual']:,.0f} | GAP {r['gap']:+,.0f}\n"
            kirim(chat_id, pesan)
        except:
            kirim(chat_id, "⚠️ Format salah min.\nContoh: /gap 14-12-2026")
        return

    # --- 3. PLAN ---
    if low.startswith("/plan"):
        try:
            parts = teks.split()
            tgl_str = parts[1] if len(parts) > 1 else datetime.now().strftime("%d-%m-%Y")
            tgl = datetime.strptime(tgl_str, "%d-%m-%Y").date()
            plan_raw, _ = load_data()
            plan = transform(plan_raw, "plan", "Plan")
            df = plan[plan["tanggal"] == tgl]
            if len(df) == 0:
                kirim(chat_id, f"❌ Gak ada planning tanggal {tgl_str}")
                return
            total = df["plan"].sum()
            pesan = f"🎯 PLANNING PRODUKSI - {tgl_str}\nPT UNICRAFT NAGURA\n\nTotal Plan: {total:,.0f} pcs\n\nDetail:\n"
            for _, r in df.head(20).iterrows():
                pesan += f"• {r['part_number']} - {r['part_name']}\n  Line: {r['line']} | Plan: {r['plan']:,.0f} pcs\n"
            kirim(chat_id, pesan)
        except:
            kirim(chat_id, "⚠️ Format salah min.\nContoh: /plan 14-12-2026")
        return

    kirim(chat_id, "Min, ketik /start dulu buat liat menu 🙏")

# LOOPING BOT - JALAN TERUS
print("Bot jalan...")
offset = 0
while True:
    try:
        r = requests.get(f"{URL}/getUpdates", params={"offset": offset, "timeout": 30}).json()
        for u in r.get("result", []):
            offset = u["update_id"] + 1
            if "message" in u and "text" in u["message"]:
                handle_pesan(u["message"]["chat"]["id"], u["message"]["text"])
    except Exception as e:
        print("Error:", e)
        time.sleep(5)
