import os
import re
import json
import time
from datetime import datetime, timedelta, timezone
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from sheets_retry import eksekusi_sheets_aman

try:
    import gspread
    from google.oauth2.service_account import Credentials
    GSPREAD_AVAILABLE = True
except ImportError:
    GSPREAD_AVAILABLE = False

CSV_LOG_PATH = "log_aktivitas.csv"
SHEET_LOG_NAME = "LOG_AKTIVITAS"

KOLOM_LOG = [
    "timestamp",
    "periode_laporan",
    "user_id",
    "nama_user",
    "kategori_fitur",
    "modul_target",
    "kategori_sub",
    "nama_file",
    "status",
    "alasan_error",
    "durasi_detik",
    "status_sla"
]

def _get_gspread_worksheet():
    """Menghubungkan ke tab LOG_AKTIVITAS di Google Sheets jika kredensial tersedia."""
    if not GSPREAD_AVAILABLE:
        return None

    spreadsheet_id = os.getenv("SPREADSHEET_ID", "").strip()
    if not spreadsheet_id or spreadsheet_id == "MASTER_GOOGLE_SHEETS":
        return None

    creds_json_str = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
    creds_file = os.getenv("GOOGLE_APPLICATION_CREDENTIALS", "credentials.json").strip()
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]

    try:
        if creds_json_str:
            info = json.loads(creds_json_str)
            creds = Credentials.from_service_account_info(info, scopes=scopes)
        elif os.path.exists(creds_file):
            creds = Credentials.from_service_account_file(creds_file, scopes=scopes)
        else:
            return None

        client = gspread.authorize(creds)
        sh = client.open_by_key(spreadsheet_id)

        try:
            ws = sh.worksheet(SHEET_LOG_NAME)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=SHEET_LOG_NAME, rows=2000, cols=len(KOLOM_LOG))

        # Pastikan baris header tersedia
        baris_pertama = ws.row_values(1)
        if not baris_pertama:
            eksekusi_sheets_aman(ws.append_row, KOLOM_LOG, value_input_option="USER_ENTERED")

        return ws
    except Exception as e:
        print(f"⚠️ Gagal terhubung ke Google Sheets Log (fallback ke CSV): {e}")
        return None

def _infer_periode_dan_sub(nama_file, modul_target):
    """Mengekstrak periode YYYYMM dan sub-kategori otomatis dari nama file jika tidak diisi manual."""
    nama_upper = str(nama_file).upper()

    # Cari pola tahun-bulan seperti 202611 atau 2026-11
    match_yyyymm = re.search(r'(20\d{2})[-_]?([01]\d)', nama_upper)
    if match_yyyymm:
        periode = f"{match_yyyymm.group(1)}{match_yyyymm.group(2)}"
    else:
        sekarang = datetime.now()
        # Terapkan aturan cut-off tanggal 5/6
        if sekarang.day <= 5:
            bulan_lalu = sekarang.replace(day=1) - timedelta(days=1)
            periode = bulan_lalu.strftime("%Y%m")
        else:
            periode = sekarang.strftime("%Y%m")

    if "UBIS" in nama_upper and "DATEL" in nama_upper:
        sub = "UBIS_DATEL"
    elif "UBIS" in nama_upper:
        sub = "UBIS"
    elif "PRODUK" in nama_upper:
        sub = "PRODUK_DATEL"
    elif "UMUR" in nama_upper:
        sub = "UMUR_CUSTOMER"
    elif "PRANPC" in nama_upper:
        sub = "PRANPC_RBS"
    elif "RBS" in nama_upper:
        sub = "C3MR_RBS"
    elif "DATEL" in nama_upper:
        sub = "DATEL"
    else:
        sub = modul_target

    return periode, sub

def _hitung_status_sla(waktu_dt, kategori_fitur):
    """Mengevaluasi ketepatan waktu pelaporan operasional terhadap batas jam SLA harian."""
    if kategori_fitur != "CORE_OPS":
        return "AD-HOC"

    batas_jam = int(os.getenv("SLA_DEADLINE_HOUR", "10"))
    # Akhir pekan (Sabtu=5, Minggu=6) dianggap lembur/susulan tepat waktu
    if waktu_dt.weekday() >= 5:
        return "TEPAT WAKTU"
    return "TEPAT WAKTU" if waktu_dt.hour < batas_jam else "TERLAMBAT"

def catat_log(
    user_id,
    nama_user,
    kategori_fitur,
    modul_target,
    nama_file,
    status,
    alasan_error="-",
    durasi_detik=0.0,
    periode_laporan=None,
    kategori_sub=None
):
    """Mencatat satu baris transaksi ke Google Sheets (LOG_AKTIVITAS) dan/atau CSV lokal."""
    wib = timezone(timedelta(hours=7))
    waktu_wib = datetime.now(wib)
    waktu_kini = waktu_wib
    timestamp_str = waktu_kini.strftime("%Y-%m-%d %H:%M:%S")

    auto_periode, auto_sub = _infer_periode_dan_sub(nama_file, modul_target)
    periode_final = periode_laporan or auto_periode
    sub_final = kategori_sub or auto_sub
    sla_final = _hitung_status_sla(waktu_kini, kategori_fitur)

    alasan_bersih = str(alasan_error).replace("\n", " ").strip()
    if len(alasan_bersih) > 180:
        alasan_bersih = alasan_bersih[:177] + "..."

    baris = [
        timestamp_str,
        str(periode_final),
        str(user_id),
        str(nama_user),
        str(kategori_fitur),
        str(modul_target),
        str(sub_final),
        str(nama_file),
        str(status),
        alasan_bersih if alasan_bersih else "-",
        round(float(durasi_detik), 2),
        sla_final
    ]
    

# 1. Coba tulis ke Google Sheets
    ws = _get_gspread_worksheet()
    if ws is not None:
        try:
            # Cek apakah file dengan modul sama sudah pernah SUKSES hari ini
            hari_ini = waktu_wib.strftime("%Y-%m-%d")
            semua_log = ws.get_all_records()
            is_revisi = False

            for item in reversed(semua_log):
                waktu_baris = str(item.get("timestamp", "")).strip()
                if waktu_baris and not waktu_baris.startswith(hari_ini):
                    break
                if (
                    waktu_baris.startswith(hari_ini)
                    and str(item.get("status", "")).strip().upper() == "SUKSES"
                    and str(item.get("modul_target", "")).strip().upper() == str(modul_target).strip().upper()
                    and str(item.get("nama_file", "")).strip().lower() == str(nama_file).strip().lower()
                ):
                    is_revisi = True
                    break

            if is_revisi and str(status).strip().upper() == "SUKSES":
                ket_lama = baris[9] if baris[9] != "-" else ""
                baris[9] = f"[REVISI] {ket_lama}".strip()

            eksekusi_sheets_aman(ws.append_row, baris, value_input_option="USER_ENTERED")
            return True
        except Exception as e:
            print(f"⚠️ Gagal menulis ke Google Sheets, menyimpan ke CSV lokal: {e}")

    # 2. Fallback ke CSV lokal
    file_baru = not os.path.exists(CSV_LOG_PATH)
    df_row = pd.DataFrame([baris], columns=KOLOM_LOG)
    df_row.to_csv(CSV_LOG_PATH, mode='a', header=file_baru, index=False, encoding='utf-8')
    return True

def _muat_dataframe_log():
    """Memuat seluruh riwayat log dari Google Sheets atau CSV lokal ke DataFrame."""
    ws = _get_gspread_worksheet()
    if ws is not None:
        try:
            records = ws.get_all_records()
            if records:
                df = pd.DataFrame(records)
                for col in KOLOM_LOG:
                    if col not in df.columns:
                        df[col] = "-"
                return df[KOLOM_LOG]
        except Exception as e:
            print(f"⚠️ Gagal membaca Google Sheets Log: {e}")

    if os.path.exists(CSV_LOG_PATH):
        try:
            df = pd.read_csv(CSV_LOG_PATH, dtype=str)
            for col in KOLOM_LOG:
                if col not in df.columns:
                    df[col] = "-"
            return df[KOLOM_LOG]
        except Exception:
            pass

    return pd.DataFrame(columns=KOLOM_LOG)

def ambil_log_user(user_id, limit=10):
    """Mengambil ringkasan riwayat unggahan pribadi untuk perintah /mylog."""
    df = _muat_dataframe_log()
    if df.empty:
        return "📭 Belum ada catatan aktivitas yang tersimpan di sistem."

    df_user = df[df["user_id"].astype(str).str.strip() == str(user_id).strip()].copy()
    if df_user.empty:
        return "📭 Kamu belum memiliki riwayat unggahan atau proses di bot ini."

    total_all = len(df_user)
    sukses_all = len(df_user[df_user["status"].str.upper() == "SUKSES"])
    df_terbaru = df_user.tail(limit).iloc[::-1]

    teks = f"🧾 **RIWAYAT AKTIVITAS TERAKHIR ({len(df_terbaru)} dari {total_all} total)**\n"
    teks += f"✅ Berhasil: **{sukses_all}** | ❌ Ditolak: **{total_all - sukses_all}**\n\n"

    for _, row in df_terbaru.iterrows():
        ikon = "✅" if str(row["status"]).upper() == "SUKSES" else "❌"
        waktu_singkat = str(row["timestamp"])[5:16]  # MM-DD HH:MM
        nama_aman = str(row["nama_file"]).replace("`", "")
        modul = str(row["modul_target"])
        teks += f"{ikon} `{waktu_singkat}` | `[{modul}]` `{nama_aman}`\n"
        if str(row["status"]).upper() != "SUKSES" and str(row["alasan_error"]) != "-":
            alasan_aman = str(row["alasan_error"]).replace("*", "").replace("`", "")[:80]
            teks += f"   ↳ _{alasan_aman}_\n"

    return teks

def buat_dashboard_png():
    """Merender gambar dashboard PNG 7 hari terakhir dan mengembalikan (path_png, caption_rekap)."""
    df = _muat_dataframe_log()
    sekarang = datetime.now()
    batas_7_hari = sekarang - timedelta(days=6)
    periode_teks = f"{batas_7_hari.strftime('%d %b')} – {sekarang.strftime('%d %b %Y')}"

    if not df.empty:
        df["dt"] = pd.to_datetime(df["timestamp"], errors="coerce")
        df = df.dropna(subset=["dt"])
        df["durasi_num"] = pd.to_numeric(df["durasi_detik"], errors="coerce").fillna(0.0)
        df_7d = df[df["dt"].dt.date >= batas_7_hari.date()].copy()
    else:
        df_7d = pd.DataFrame(columns=KOLOM_LOG + ["dt", "durasi_num"])

    total_file = len(df_7d)
    jml_sukses = len(df_7d[df_7d["status"].str.upper() == "SUKSES"]) if total_file > 0 else 0
    jml_ditolak = total_file - jml_sukses
    success_rate = (jml_sukses / total_file * 100) if total_file > 0 else 0.0
    avg_durasi = df_7d["durasi_num"].mean() if total_file > 0 else 0.0
    # Estimasi kerja manual 4 menit (240 detik) per file sukses
    hemat_jam = round((jml_sukses * 4.0) / 60.0, 1)

    # Setup kanvas Matplotlib
    plt.rcParams['font.sans-serif'] = 'DejaVu Sans'
    plt.rcParams['axes.edgecolor'] = '#CBD5E1'
    plt.rcParams['axes.linewidth'] = 0.8

    fig = plt.figure(figsize=(12, 7.5), dpi=150)
    fig.patch.set_facecolor('#F8FAFC')

    # Header Banner
    header_ax = fig.add_axes([0.03, 0.88, 0.94, 0.09])
    header_ax.set_facecolor('#0F172A')
    header_ax.set_xticks([])
    header_ax.set_yticks([])
    for spine in header_ax.spines.values():
        spine.set_visible(False)

    header_ax.text(0.02, 0.62, "DASHBOARD MONITORING BOT INJEKSI LAPORAN (SURAMADU)",
                   color='white', fontsize=13.5, fontweight='bold', va='center')
    header_ax.text(0.02, 0.25, f"Periode: {periode_teks}  |  Target: MONITORING C3MR & CR/CYC  |  Weekly Governance",
                   color='#94A3B8', fontsize=9.2, va='center')
    header_ax.text(0.98, 0.45, "STATUS: AKTIF", color='#10B981', fontsize=9.5, fontweight='bold', ha='right', va='center',
                   bbox=dict(boxstyle='round,pad=0.4', facecolor='#064E3B', edgecolor='#10B981', linewidth=1))

    # 4 KPI Scorecards
    kpis = [
        ("TOTAL FILE DIPROSES", f"{total_file} File", "7 hari terakhir", "#1E293B", "#3B82F6"),
        ("SUCCESS RATE INJEKSI", f"{success_rate:.1f}%", f"{jml_sukses} Berhasil  |  {jml_ditolak} Ditolak", "#065F46", "#10B981"),
        ("RATA-RATA RESPONS", f"{avg_durasi:.1f} Detik", f"Hemat ~{hemat_jam} jam kerja manual", "#1E293B", "#8B5CF6"),
        ("KENDALA VALIDASI", f"{jml_ditolak} Kasus", "Tercatat di Early Warning", "#991B1B", "#EF4444"),
    ]

    for idx, (title, val, sub, text_col, accent_col) in enumerate(kpis):
        left = 0.03 + idx * 0.24
        ax = fig.add_axes([left, 0.72, 0.22, 0.13])
        ax.set_facecolor('white')
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_color('#E2E8F0')
            spine.set_linewidth(1)
        rect = patches.Rectangle((0, 0.92), 1, 0.08, transform=ax.transAxes, color=accent_col, clip_on=False)
        ax.add_patch(rect)

        ax.text(0.08, 0.72, title, fontsize=8, fontweight='bold', color='#64748B')
        ax.text(0.08, 0.40, val, fontsize=15.5, fontweight='bold', color=text_col)
        ax.text(0.08, 0.14, sub, fontsize=8, color='#475569')

    # Chart 1: Distribusi per Modul
    ax1 = fig.add_axes([0.14, 0.38, 0.35, 0.28])
    ax1.set_facecolor('white')
    daftar_modul = ['C3MR_RBS', 'C3MR', 'CR_CYC']
    label_tampil = ['RBS / PraNPC', 'C3MR All Segmen', 'CR / CYC']

    if total_file > 0:
        sukses_vals = []
        gagal_vals = []
        for m in daftar_modul:
            if m == 'C3MR_RBS':
                sub_df = df_7d[df_7d["kategori_sub"].isin(["C3MR_RBS", "PRANPC_RBS"])]
            elif m == 'C3MR':
                sub_df = df_7d[(df_7d["modul_target"] == "C3MR") & (~df_7d["kategori_sub"].isin(["C3MR_RBS", "PRANPC_RBS"]))]
            else:
                sub_df = df_7d[df_7d["modul_target"] == m]
            s_cnt = len(sub_df[sub_df["status"].str.upper() == "SUKSES"])
            g_cnt = len(sub_df) - s_cnt
            sukses_vals.append(s_cnt)
            gagal_vals.append(g_cnt)
    else:
        sukses_vals = [0, 0, 0]
        gagal_vals = [0, 0, 0]

    y_pos = np.arange(len(label_tampil))
    sukses_arr = np.array(sukses_vals)
    gagal_arr = np.array(gagal_vals)
    max_x = max(5, int((sukses_arr + gagal_arr).max() + 3))

    ax1.barh(y_pos, sukses_arr, color='#2563EB', height=0.5, label='Berhasil Inject')
    ax1.barh(y_pos, gagal_arr, left=sukses_arr, color='#EF4444', height=0.5, label='Ditolak Validasi')
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(label_tampil, fontsize=9, fontweight='bold', color='#1E293B')
    ax1.set_xlabel('Jumlah File', fontsize=8.5, color='#475569')
    ax1.set_title('Distribusi Aktivitas per Modul', fontsize=10.5, fontweight='bold', color='#0F172A', loc='left', pad=10)
    ax1.set_xlim(0, max_x)
    ax1.grid(axis='x', linestyle='--', alpha=0.5, color='#CBD5E1')
    ax1.spines['top'].set_visible(False)
    ax1.spines['right'].set_visible(False)
    ax1.legend(loc='lower right', frameon=True, facecolor='white', edgecolor='#E2E8F0', fontsize=8)

    for i in range(len(label_tampil)):
        if sukses_arr[i] > 0:
            ax1.text(sukses_arr[i] / 2, y_pos[i], str(sukses_arr[i]), va='center', ha='center', color='white', fontsize=8.5, fontweight='bold')
        if gagal_arr[i] > 0:
            ax1.text(sukses_arr[i] + gagal_arr[i] + 0.3, y_pos[i], f"+{gagal_arr[i]} err", va='center', ha='left', color='#DC2626', fontsize=8, fontweight='bold')

    # Chart 2: Tren Harian 7 Hari Terakhir
    ax2 = fig.add_axes([0.56, 0.38, 0.41, 0.28])
    ax2.set_facecolor('white')
    list_tanggal = [(batas_7_hari + timedelta(days=i)).date() for i in range(7)]
    label_hari = [d.strftime("%d/%m") for d in list_tanggal]
    vol_sukses = []
    vol_gagal = []

    for tgl in list_tanggal:
        if total_file > 0:
            df_hari = df_7d[df_7d["dt"].dt.date == tgl]
            s_h = len(df_hari[df_hari["status"].str.upper() == "SUKSES"])
            g_h = len(df_hari) - s_h
        else:
            s_h, g_h = 0, 0
        vol_sukses.append(s_h)
        vol_gagal.append(g_h)

    x_pos = np.arange(len(label_hari))
    max_y = max(5, max(vol_sukses + vol_gagal) + 3)

    ax2.plot(x_pos, vol_sukses, marker='o', linewidth=2.2, color='#10B981', label='Sukses')
    ax2.fill_between(x_pos, vol_sukses, color='#10B981', alpha=0.12)
    ax2.bar(x_pos, vol_gagal, width=0.35, color='#F87171', alpha=0.85, label='Ditolak')
    ax2.set_xticks(x_pos)
    ax2.set_xticklabels(label_hari, fontsize=8.5, color='#334155')
    ax2.set_ylabel('Jumlah File', fontsize=8.5, color='#475569')
    ax2.set_title('Tren Harian Upload & Anomali Error', fontsize=10.5, fontweight='bold', color='#0F172A', loc='left', pad=10)
    ax2.set_ylim(0, max_y)
    ax2.grid(axis='y', linestyle='--', alpha=0.5, color='#CBD5E1')
    ax2.spines['top'].set_visible(False)
    ax2.spines['right'].set_visible(False)
    ax2.legend(loc='upper left', frameon=True, facecolor='white', edgecolor='#E2E8F0', fontsize=8)

    for i, v in enumerate(vol_sukses):
        if v > 0:
            ax2.text(x_pos[i], v + 0.3, str(v), ha='center', fontsize=8, fontweight='bold', color='#065F46')

    # Bottom Left: Log Penolakan Validasi
    ax3 = fig.add_axes([0.03, 0.05, 0.58, 0.25])
    ax3.set_facecolor('white')
    ax3.set_xticks([])
    ax3.set_yticks([])
    for spine in ax3.spines.values():
        spine.set_color('#E2E8F0')

    ax3.text(0.03, 0.85, "LOG PENOLAKAN VALIDASI (EARLY WARNING SYSTEM)", fontsize=9.5, fontweight='bold', color='#991B1B')
    df_err = df_7d[df_7d["status"].str.upper() != "SUKSES"] if total_file > 0 else pd.DataFrame()
    if not df_err.empty:
        top_errors = df_err["alasan_error"].value_counts().head(3)
        for idx, (alasan, cnt) in enumerate(top_errors.items()):
            y = 0.62 - idx * 0.24
            alasan_pendek = str(alasan)[:68] + ("..." if len(str(alasan)) > 68 else "")
            ax3.text(0.03, y, f"{cnt}x", fontsize=8.5, fontweight='bold', color='white',
                     bbox=dict(boxstyle='round,pad=0.25', facecolor='#EF4444', edgecolor='none'))
            ax3.text(0.11, y, alasan_pendek, fontsize=8.3, fontweight='bold', color='#1E293B')
    else:
        ax3.text(0.03, 0.52, "✅ Tidak ada penolakan validasi dalam 7 hari terakhir.", fontsize=9, color='#065F46')

    # Bottom Right: Aktivitas Pengguna (CORE_OPS)
    ax4 = fig.add_axes([0.63, 0.05, 0.34, 0.25])
    ax4.set_facecolor('white')
    ax4.set_xticks([])
    ax4.set_yticks([])
    for spine in ax4.spines.values():
        spine.set_color('#E2E8F0')

    ax4.text(0.05, 0.85, "AKTIVITAS OPERATOR (CORE OPS)", fontsize=9.5, fontweight='bold', color='#0F172A')
    df_ops = df_7d[df_7d["kategori_fitur"] == "CORE_OPS"] if total_file > 0 else pd.DataFrame()
    if not df_ops.empty:
        user_stats = []
        for uname, grp in df_ops.groupby("nama_user"):
            tot_u = len(grp)
            suk_u = len(grp[grp["status"].str.upper() == "SUKSES"])
            rate_u = (suk_u / tot_u * 100) if tot_u > 0 else 0
            user_stats.append((tot_u, uname, rate_u))
        user_stats.sort(reverse=True)

        for idx, (tot_u, uname, rate_u) in enumerate(user_stats[:3]):
            y = 0.62 - idx * 0.23
            nama_pendek = str(uname)[:24]
            ax4.text(0.05, y, f"{idx+1}. {nama_pendek}", fontsize=8.5, fontweight='bold', color='#1E293B')
            ax4.text(0.95, y, f"{tot_u} file ({rate_u:.0f}%)", fontsize=8, color='#475569', ha='right')
    else:
        ax4.text(0.05, 0.52, "Belum ada aktivitas operator tercatat.", fontsize=8.5, color='#64748B')

    if not os.path.exists("downloads"):
        os.makedirs("downloads")

    path_png = f"downloads/dashboard_mingguan_{int(time.time())}.png"
    plt.savefig(path_png, dpi=150)
    plt.close(fig)

    caption_rekap = (
        f"📊 **DASHBOARD MONITORING MINGGUAN**\n"
        f"Periode: `{periode_teks}`\n\n"
        f"• **Total File:** {total_file} file ({jml_sukses} sukses, {jml_ditolak} ditolak)\n"
        f"• **Success Rate:** {success_rate:.1f}%\n"
        f"• **Efisiensi Waktu:** Estimasi hemat **~{hemat_jam} jam** kerja manual\n\n"
        f"Klik tombol di bawah untuk memfilter histori lengkap di **Looker Studio**."
    )

    return path_png, caption_rekap

def reset_log_bulanan():
    """Mengosongkan isi tab LOG_AKTIVITAS di awal bulan dengan tetap menjaga baris header."""
    ws = _get_gspread_worksheet()
    if ws is not None:
        try:
            eksekusi_sheets_aman(ws.clear)
            eksekusi_sheets_aman(ws.append_row, KOLOM_LOG, value_input_option="USER_ENTERED")
            print("🧹 Reset log bulanan Google Sheets selesai (header dipulihkan).")
            return True
        except Exception as e:
            print(f"⚠️ Gagal mereset log bulanan di Google Sheets: {e}")
            return False
    return False

