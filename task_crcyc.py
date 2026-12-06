import os
import json
import pandas as pd
import gspread
import re
from google.oauth2.service_account import Credentials
from datetime import datetime
from sheets_retry import eksekusi_sheets_aman

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

def _buka_spreadsheet_crcyc(spreadsheet_id):
    """Membuka Master Google Sheets via Environment Variable (Render) atau file credentials.json (Lokal)."""
    creds_json_str = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
    creds_file = os.getenv("GOOGLE_APPLICATION_CREDENTIALS", "credentials.json").strip()

    if creds_json_str:
        info = json.loads(creds_json_str)
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    elif os.path.exists(creds_file):
        creds = Credentials.from_service_account_file(creds_file, scopes=SCOPES)
    else:
        raise FileNotFoundError("Kredensial Google tidak ditemukan (credentials.json / GOOGLE_CREDENTIALS_JSON kosong).")

    client = gspread.authorize(creds)
    return client.open_by_key(spreadsheet_id)

def _df_ke_matrix_gspread(df):
    """Mengubah DataFrame menjadi list 2D yang aman dari NaN & tipe numpy untuk gspread."""
    matrix = []
    for row in df.itertuples(index=False):
        baris_bersih = []
        for val in row:
            if pd.isna(val):
                baris_bersih.append("")
            elif hasattr(val, "item"):
                baris_bersih.append(val.item())
            else:
                baris_bersih.append(val)
        matrix.append(baris_bersih)
    return matrix

def _parse_angka_fleksibel(val):
    """
    Mengonversi angka berformat titik (130.15), koma (130,15),
    maupun pemisah ribuan campuran (1.250,15 / 1,250.15) menjadi float murni.
    """
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, (int, float)):
        return float(val)

    teks = str(val).strip().replace(" ", "").replace("%", "")
    if teks in ["", "-", "nan", "None", "NaN"]:
        return None

    # Cek jika mengandung koma dan titik sekaligus
    if "," in teks and "." in teks:
        # Pemisah desimal adalah tanda baca yang muncul paling akhir
        if teks.rfind(",") > teks.rfind("."):
            # Format Indonesia/Eropa: 1.250,15 -> 1250.15
            teks = teks.replace(".", "").replace(",", ".")
        else:
            # Format US/UK: 1,250.15 -> 1250.15
            teks = teks.replace(",", "")
    elif "," in teks:
        # Hanya ada koma: cek apakah pemisah desimal (misal 130,15 atau 130,5)
        # atau pemisah ribuan murni (misal 1,250,000)
        bagian = teks.split(",")
        if len(bagian) == 2 and len(bagian[1]) != 3:
            teks = teks.replace(",", ".")
        elif len(bagian) == 2 and len(bagian[1]) == 3:
            # Jika tepat 3 digit di belakang koma (misal 130,150), tetap anggap desimal
            # kecuali bagian depan '0' atau memang format laporan telkom pakai 2-3 desimal
            teks = teks.replace(",", ".")
        else:
            teks = teks.replace(",", "")
    elif "." in teks:
        # Hanya ada titik: jika muncul lebih dari 1 kali (misal 1.250.000), itu ribuan
        if teks.count(".") > 1:
            teks = teks.replace(".", "")

    try:
        return float(teks)
    except ValueError:
        return None

def proses_cr_cyc_dinamis(path_file):
    try:
        # 1. Baca data mentah (Header di baris index 1)
        df_cr = pd.read_excel(path_file, sheet_name='CR', header=1)
        df_cyc = pd.read_excel(path_file, sheet_name='CYC', header=1)
        
        # 2. Cari di mana letak baris "Total" pada kolom pertama (Kolom A/B tempat nama UBIS/Produk berada)
        kolom_kategori_cr = df_cr.columns[0]
        pencarian_total_cr = df_cr[kolom_kategori_cr].astype(str).str.strip().str.lower()
        idx_total_cr = df_cr[pencarian_total_cr == 'total'].index

        kolom_kategori_cyc = df_cyc.columns[0]
        pencarian_total_cyc = df_cyc[kolom_kategori_cyc].astype(str).str.strip().str.lower()
        idx_total_cyc = df_cyc[pencarian_total_cyc == 'total'].index
        
        if len(idx_total_cr) == 0:
            return False, None, "❌ Kata 'Total' tidak ditemukan di CR."
        
        if len(idx_total_cyc) == 0:
            return False, None, "❌ Kata 'Total' tidak ditemukan di CYC."
            
        # Ambil letak baris 'Total' yang pertama kali muncul
        baris_total_cr = idx_total_cr[0]
        baris_total_cyc = idx_total_cyc[0]
        
        # 3. Potong Dataframe tepat dari baris awal (index 1) sampai ke baris 'Total'
        cr_terpotong = df_cr.iloc[1:baris_total_cr + 1].copy()
        cyc_terpotong = df_cyc.iloc[1:baris_total_cyc + 1].copy()
        
        # 4. Deteksi Pintar: Ini Produk atau UBIS?
        jumlah_baris = len(cr_terpotong)
        if jumlah_baris <= 4:
            jenis_laporan = "📦 Berdasarkan Produk (POTS/Non-POTS)"
        else:
            jenis_laporan = "🏢 Berdasarkan UBIS"

        # 5. Potong Kolom Sesuai Target (Mapping Excel ke Pandas iloc)
        cr_final = cr_terpotong.iloc[:, 1:21]
        cyc_final = cyc_terpotong.iloc[:, 1:14]
        cr_final = cr_final.round(6)
        cyc_final = cyc_final.round(6)

        for col in cr_final.columns:
            cr_final[col] = cr_final[col].apply(_parse_angka_fleksibel)

        for col in cyc_final.columns:
            cyc_final[col] = cyc_final[col].apply(_parse_angka_fleksibel)

        kolom_biasa_cr = [col for i, col in enumerate(cr_final.columns) if i not in [15, 16]]
        cr_final[kolom_biasa_cr] = cr_final[kolom_biasa_cr].round(2)
        kolom_tahun_cr = cr_final.columns[0]
        cr_final[kolom_tahun_cr] = cr_final[kolom_tahun_cr].apply(
            lambda x: int(round(x)) if pd.notnull(x) else x
        )
        kolom_biasa_cyc = [col for i, col in enumerate(cyc_final.columns) if i not in [11, 12]]
        cyc_final[kolom_biasa_cyc] = cyc_final[kolom_biasa_cyc].round(2)
        kolom_tahun_cyc = cyc_final.columns[0]
        cyc_final[kolom_tahun_cyc] = cyc_final[kolom_tahun_cyc].apply(
            lambda x: int(round(x)) if pd.notnull(x) else x
        )
        for idx in [15, 16]: 
            if idx < len(cr_final.columns):
                nama_kolom = cr_final.columns[idx]
                cr_final[nama_kolom] = cr_final[nama_kolom].astype(object).apply(
                    lambda x: f"{x*100:.2f}%" if pd.notnull(x) else x
                )
                
        # Target: AK(11) dan AL(12)
        for idx in [11, 12]:
            if idx < len(cyc_final.columns):
                nama_kolom = cyc_final.columns[idx]
                cyc_final[nama_kolom] = cyc_final[nama_kolom].astype(object).apply(
                    lambda x: f"{x*100:.2f}%" if pd.notnull(x) else x
                )
        
        # 6. Susun Laporan untuk Telegram
        pesan_info = (
            f"✅ **Ekstraksi CR & CYC Dinamis Selesai!**\n\n"
            f"• **Deteksi Layout:** {jenis_laporan}\n"
            f"• **Jumlah Baris Diekstrak:** {jumlah_baris} baris (sampai baris Total)\n"
            f"• **Kolom Diambil:** C s.d. U (CR)\n\n"
            f"Bot telah menyesuaikan area potong secara otomatis. Lanjutkan injeksi ke Master Sheets?"
        )
        
        return True, (cr_final, cyc_final, jenis_laporan), pesan_info

    except Exception as e:
        return False, None, f"⚠️ Gagal memproses file CR/CYC secara dinamis: {e}"

def injeksi_ke_excel(data_cr, data_cyc, jenis_laporan, spreadsheet_id):
    """
    Menginjeksi data CR & CYC langsung ke tab CRCYC di Master Google Sheets menggunakan gspread.
    """
    try:
        sh = _buka_spreadsheet_crcyc(spreadsheet_id)
        sheet = sh.worksheet('CRCYC')
        nama_semua_sheet = [ws.title for ws in sh.worksheets()]

        is_ubis = "UBIS" in jenis_laporan
        master_status_ubis = sheet.acell('C12').value

        if not is_ubis:
            if master_status_ubis is None or str(master_status_ubis).strip() == "":
                return False, "❌ **Injeksi Ditolak (Dependency Error)!** Data UBIS harian belum ter-update di tab CRCYC. Anda wajib mengupdate data UBIS terlebih dahulu sebelum mengupdate data Produk."

        waktu_skrg = datetime.now()
        tgl_sekarang = waktu_skrg.strftime("%d.%m.%Y")
        jam_sekarang = waktu_skrg.strftime("%I:%M:%S %p") 

        if is_ubis:
            tahun_baru = int(round(_parse_angka_fleksibel(data_cr.iloc[0, 0]) or 0))
            new_saldo_awal_c10 = float(data_cr.iloc[-1, 1])
            tahun_master = int(round(_parse_angka_fleksibel(sheet.acell('B6').value) or 0))
            master_saldo_c12 = _parse_angka_fleksibel(sheet.acell('C12').value)

            if tahun_master != 0 and tahun_baru == tahun_master:
                if master_saldo_c12 is not None and abs(master_saldo_c12 - new_saldo_awal_c10) > 0.01:
                    return False, f"❌ **Injeksi UBIS Ditolak!** Saldo awal beda (Master: {master_saldo_c12} vs Kiriman: {new_saldo_awal_c10})."

            eksekusi_sheets_aman(sheet.update, range_name='B6', values=_df_ke_matrix_gspread(data_cr), value_input_option='RAW')
            eksekusi_sheets_aman(sheet.update, range_name='Z6', values=_df_ke_matrix_gspread(data_cyc), value_input_option='RAW')

            # Update tanggal (B2 / Z2) & jam AM/PM (C2 / AA2) di tab CRCYC
            eksekusi_sheets_aman(sheet.update, range_name='B2:C2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')
            eksekusi_sheets_aman(sheet.update, range_name='Z2:AA2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')

            # Jika tab CR dan CYC terpisah juga ada di spreadsheet:
            if 'CR' in nama_semua_sheet:
                ws_cr = sh.worksheet('CR')
                eksekusi_sheets_aman(ws_cr.update, range_name='B2:C2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')
            if 'CYC' in nama_semua_sheet:
                ws_cyc = sh.worksheet('CYC')
                eksekusi_sheets_aman(ws_cyc.update, range_name='Z2:AA2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')

            return True, "✅ **INJEKSI UBIS BERHASIL!**\nData Utama & Tanggal Update di tab `CRCYC` telah diperbarui."

        else:
            total_produk = float(data_cr.iloc[-1, 1])
            peta_baris = {
                'DGS': 18,
                'DPS': 25,
                'DSS': 32,
                'RBS': 39,
                'TOTAL': 46,
            }
            ubis_terdeteksi = None
            baris_target = None

            # Baca blok A6:C12 sekaligus dalam 1 panggilan API
            blok_ubis = sheet.get('A6:C12')
            for row in blok_ubis:
                if len(row) >= 3:
                    nama_ubis = str(row[0]).strip().upper()
                    total_master = _parse_angka_fleksibel(row[2])
                    if total_master is not None and abs(total_master - total_produk) < 0.01:
                        ubis_terdeteksi = nama_ubis
                        break

            if not ubis_terdeteksi or ubis_terdeteksi not in peta_baris:
                return False, f"❌ **Injeksi Produk Ditolak!** Total produk ({total_produk}) tidak cocok dengan nilai UBIS manapun (DGS/DPS/DSS/RBS) di tabel atas tab CRCYC."

            baris_target = peta_baris[ubis_terdeteksi]

            eksekusi_sheets_aman(sheet.update, range_name=f'B{baris_target}', values=_df_ke_matrix_gspread(data_cr), value_input_option='RAW')
            eksekusi_sheets_aman(sheet.update, range_name=f'Z{baris_target}', values=_df_ke_matrix_gspread(data_cyc), value_input_option='RAW')

            # Update tanggal (B2 / Z2) & jam AM/PM (C2 / AA2) di tab CRCYC
            eksekusi_sheets_aman(sheet.update, range_name='B2:C2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')
            eksekusi_sheets_aman(sheet.update, range_name='Z2:AA2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')

            # Jika tab CR dan CYC terpisah juga ada di spreadsheet:
            if 'CR' in nama_semua_sheet:
                ws_cr = sh.worksheet('CR')
                eksekusi_sheets_aman(ws_cr.update, range_name='B2:C2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')
            if 'CYC' in nama_semua_sheet:
                ws_cyc = sh.worksheet('CYC')
                eksekusi_sheets_aman(ws_cyc.update, range_name='Z2:AA2', values=[[tgl_sekarang, jam_sekarang]], value_input_option='USER_ENTERED')

            pesan_sukses = (
                f"✅ **INJEKSI PRODUK BERHASIL!**\n\n"
                f"🔍 **Deteksi AI:** Laporan ini milik **{ubis_terdeteksi}**\n"
                f"📍 **Lokasi Injeksi:** Tab `CRCYC` mulai baris ke-{baris_target}\n\n"
                f"Data diletakkan di 'kamar' {ubis_terdeteksi} dengan aman! 🎯"
            )
            return True, pesan_sukses

    except Exception as e:
        return False, f"⚠️ Gagal injeksi ke Google Sheets (CRCYC): {e}"