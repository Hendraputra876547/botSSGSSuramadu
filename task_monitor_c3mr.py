import os
import json
import re
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from gspread.utils import rowcol_to_a1
from datetime import datetime
from sheets_retry import eksekusi_sheets_aman

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

def _buka_spreadsheet_c3mr(spreadsheet_id):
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

def _parse_angka_sheet(val):
    """Mengonversi string angka dari sel Google Sheets menjadi float secara aman."""
    if val is None:
        return None
    teks = str(val).strip().replace(",", "")
    if teks == "" or teks == "-":
        return None
    try:
        return float(teks)
    except ValueError:
        return None

def _get_cell_from_row(row_vals, col_1based):
    """Mengambil nilai sel berdasarkan indeks kolom 1-based (A=1) dari list baris gspread."""
    idx = col_1based - 1
    if 0 <= idx < len(row_vals):
        val = row_vals[idx]
        return val if str(val).strip() != "" else None
    return None

def injeksi_c3mr_ke_excel(path_file, spreadsheet_id):
    try:
        # 1. BACA FILE (Tanpa Header agar bisa mendeteksi baris filter di atas)
        df = pd.read_excel(path_file, header=None)

        # 2. CARI PERIODE DI FILE (Untuk pengaman anti-geser ganda)
        periode_file = ""
        for i in range(min(10, len(df))):
            val = str(df.iloc[i, 0])
            if "PERIODE" in val.upper():
                periode_file = val.strip().upper()
                break

        sekarang = datetime.now()
        if sekarang.day <= 5:
            bulan_n = sekarang.month - 1 if sekarang.month > 1 else 12
            tahun_n = sekarang.year if sekarang.month > 1 else sekarang.year - 1
        else:
            bulan_n = sekarang.month
            tahun_n = sekarang.year

        periode_n_yyyymm = f"{tahun_n}{bulan_n:02d}"

        # Hitung Periode N-1 (Bulan Lalu)
        bulan_n_min_1 = bulan_n - 1 if bulan_n > 1 else 12
        tahun_n_min_1 = tahun_n if bulan_n > 1 else tahun_n - 1
        periode_n1_yyyymm = f"{tahun_n_min_1}{bulan_n_min_1:02d}"

        # Ekstrak 6 digit YYYYMM dari file
        match_file = re.search(r'\d{6}', periode_file)
        if not match_file:
            return False, f"❌ Format periode tidak valid pada: {periode_file}"

        yyyymm_file = match_file.group(0)

        kamus_bulan = {
            '01': 'JANUARI', '02': 'FEBRUARI', '03': 'MARET', '04': 'APRIL',
            '05': 'MEI', '06': 'JUNI', '07': 'JULI', '08': 'AGUSTUS',
            '09': 'SEPTEMBER', '10': 'OKTOBER', '11': 'NOPEMBER', '12': 'DESEMBER'
        }
        bulan_dua_digit_file = yyyymm_file[-2:]
        nama_bulan_indonesia = kamus_bulan.get(bulan_dua_digit_file, "")

        area_filter = " ".join(df.iloc[3:6, 0:2].fillna("").astype(str).values.flatten()).upper()
        kategori_sementara = "UNKNOWN"
        if "PRODUK DATEL" in area_filter or ("PRODUK" in area_filter and "DATEL" in area_filter):
            kategori_sementara = "RBS_PRODUK_DATEL"
        elif "UMUR" in area_filter:
            kategori_sementara = "RBS_UMUR_CUSTOMER"
        elif "UBIS" in area_filter and "DATEL" in area_filter:
            kategori_sementara = "UBIS_DATEL"
        elif "DATEL" in area_filter:
            kategori_sementara = "DATEL_OR_RBS"
        elif "WITEL" in area_filter:
            kategori_sementara = "WITEL_OR_RBS"

        if kategori_sementara == "UNKNOWN":
            return False, "❌ Format C3MR ditolak. Pastikan ada filter yang valid di baris 5-6."

        # 3. BUKA MASTER GOOGLE SHEETS & CEK HEADER ALL SEGMEN
        sh = _buka_spreadsheet_c3mr(spreadsheet_id)
        try:
            sheet_all = sh.worksheet('C3MR ALL SEGMEN SOURCE')
        except gspread.WorksheetNotFound:
            return False, "⚠️ Sheet `C3MR ALL SEGMEN SOURCE` tidak ditemukan di Master Google Sheets!"

        header_all = sheet_all.batch_get(['2:2', '4:4'])
        row2_all = header_all[0][0] if header_all and header_all[0] else []
        row4_all = header_all[1][0] if len(header_all) > 1 and header_all[1] else []

        kolom_awal_all = 1
        while _get_cell_from_row(row4_all, kolom_awal_all + 17) is not None:
            kolom_awal_all += 17

        teks_baris_2_all = str(_get_cell_from_row(row2_all, kolom_awal_all) or "").upper()
        is_bulan_baru_all = nama_bulan_indonesia not in teks_baris_2_all
        kolom_target_all = kolom_awal_all + 17 if is_bulan_baru_all else kolom_awal_all

        is_rbs = False
        kategori = kategori_sementara

        if kategori_sementara in ["RBS_PRODUK_DATEL", "RBS_UMUR_CUSTOMER"]:
            is_rbs = True
        elif kategori_sementara in ["DATEL_OR_RBS", "WITEL_OR_RBS"]:
            gt_file_val = _parse_angka_sheet(df.iloc[-1, 2]) or 0.0

            # Baca blok baris 6 s.d. 45 dalam 1 panggilan API
            range_cek_rbs = f"{rowcol_to_a1(6, kolom_target_all)}:{rowcol_to_a1(45, kolom_target_all + 2)}"
            blok_rbs = sheet_all.get(range_cek_rbs)

            gt_rbs_master = None
            for row in blok_rbs:
                val1 = str(row[0]).upper() if len(row) > 0 else ""
                val2 = str(row[1]).upper() if len(row) > 1 else ""
                if "RBS" in val1 or "RBS" in val2:
                    gt_rbs_master = _parse_angka_sheet(row[2]) if len(row) > 2 else None
                    break

            if gt_rbs_master is not None and abs(gt_rbs_master - gt_file_val) < 0.01:
                is_rbs = True
                kategori = "RBS_DATEL" if kategori_sementara == "DATEL_OR_RBS" else "RBS_WITEL"
            else:
                kategori = "DATEL_ONLY" if kategori_sementara == "DATEL_OR_RBS" else "WITEL_ONLY"

        if is_rbs:
            nama_sheet_tujuan = 'C3MR RBS SOURCE (4 TELDA)'
        else:
            if yyyymm_file == periode_n_yyyymm:
                nama_sheet_tujuan = 'C3MR ALL SEGMEN SOURCE'
            elif yyyymm_file == periode_n1_yyyymm:
                nama_sheet_tujuan = 'SOURCE GROWTH N-1'
            else:
                return False, f"❌ Injeksi Ditolak! File bukan bulan ini ({periode_n_yyyymm}) / N-1."

        try:
            sheet = sh.worksheet(nama_sheet_tujuan)
        except gspread.WorksheetNotFound:
            return False, f"⚠️ Sheet `{nama_sheet_tujuan}` tidak ditemukan!"

        if not is_rbs:
            # --- ALUR ALL SEGMEN / GROWTH N-1 (Dinamis Geser Kolom) ---
            header_tujuan = sheet.batch_get(['2:2', '4:4'])
            row2_tujuan = header_tujuan[0][0] if header_tujuan and header_tujuan[0] else []
            row4_tujuan = header_tujuan[1][0] if len(header_tujuan) > 1 and header_tujuan[1] else []

            kolom_awal = 1
            while _get_cell_from_row(row4_tujuan, kolom_awal + 17) is not None:
                kolom_awal += 17

            teks_baris_2 = str(_get_cell_from_row(row2_tujuan, kolom_awal) or "").upper()
            is_bulan_baru = nama_bulan_indonesia not in teks_baris_2
            kolom_target = kolom_awal + 17 if is_bulan_baru else kolom_awal

            if is_bulan_baru:
                # Replikasi range_asal.copy(range_tujuan) via Google Sheets copyPaste API
                sh.batch_update({
                    "requests": [{
                        "copyPaste": {
                            "source": {
                                "sheetId": sheet.id,
                                "startRowIndex": 3,
                                "endRowIndex": 70,
                                "startColumnIndex": kolom_awal - 1,
                                "endColumnIndex": kolom_awal + 13
                            },
                            "destination": {
                                "sheetId": sheet.id,
                                "startRowIndex": 3,
                                "endRowIndex": 70,
                                "startColumnIndex": kolom_target - 1,
                                "endColumnIndex": kolom_target + 13
                            },
                            "pasteType": "PASTE_NORMAL"
                        }
                    }]
                })
                range_bersih = f"{rowcol_to_a1(46, kolom_target + 2)}:{rowcol_to_a1(70, kolom_target + 13)}"
                sheet.batch_clear([range_bersih])
                eksekusi_sheets_aman(sheet.update_acell, rowcol_to_a1(2, kolom_target), nama_bulan_indonesia)
                
            if kategori == "UBIS_DATEL":
                if not is_bulan_baru:
                    gt_master = _parse_angka_sheet(sheet.acell(rowcol_to_a1(43, kolom_target + 2)).value)
                    gt_file = _parse_angka_sheet(df.iloc[42, 2])
                    if gt_master is not None and gt_file is not None and abs(gt_master - gt_file) > 0.01:
                        return False, f"❌ Ditolak! GRAND TOTAL (C43) beda.\nMaster: {gt_master} | File: {gt_file}"

                    df_update = df.iloc[6:43, 2:14]
                    eksekusi_sheets_aman(sheet.update, range_name=rowcol_to_a1(7, kolom_target + 2), values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                    pesan = f"✅ Update `{nama_sheet_tujuan}` (UBIS) berhasil di kolom ke-{kolom_target}!"
                else:
                    df_update = df.iloc[4:43, 0:14]
                    eksekusi_sheets_aman(sheet.update, range_name=rowcol_to_a1(5, kolom_target), values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                    pesan = f"✅ Bulan Baru `{nama_sheet_tujuan}` dibuat di kolom ke-{kolom_target}!"

            elif kategori == "DATEL_ONLY":
                df_update = df.iloc[6:15, 1:13]
                eksekusi_sheets_aman(sheet.update, range_name=rowcol_to_a1(46, kolom_target + 2), values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                pesan = f"✅ Update DATEL berhasil di baris 46 `{nama_sheet_tujuan}`!"

            elif kategori == "WITEL_ONLY":
                baris_target = 57 if is_bulan_baru else 59
                df_update = df.iloc[6:15, 1:13]
                eksekusi_sheets_aman(sheet.update, range_name=rowcol_to_a1(baris_target, kolom_target + 2), values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                pesan = f"✅ Update WITEL berhasil di baris {baris_target} `{nama_sheet_tujuan}`!"

        else:
            # --- ALUR RBS SOURCE (Statis Tidak Geser) ---
            if kategori == "RBS_WITEL":
                df_update = df.iloc[6:16, 1:13]
                eksekusi_sheets_aman(sheet.update, range_name='D4', values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                pesan = "✅ Update RBS WITEL berhasil menimpa D4:O13!"

            elif kategori == "RBS_DATEL":
                df_update = df.iloc[6:15, 1:13]
                eksekusi_sheets_aman(sheet.update, range_name='D19', values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                pesan = "✅ Update RBS DATEL berhasil menimpa D19:O27!"

            elif kategori in ["RBS_PRODUK_DATEL", "RBS_UMUR_CUSTOMER"]:
                blok_induk = sheet.get('D27:E27')
                gt_billing_induk = _parse_angka_sheet(blok_induk[0][0]) if blok_induk and len(blok_induk[0]) > 0 else None
                gt_amount_induk = _parse_angka_sheet(blok_induk[0][1]) if blok_induk and len(blok_induk[0]) > 1 else None

                gt_billing_anak = _parse_angka_sheet(df.iloc[-1, 2]) or 0.0
                gt_amount_anak = _parse_angka_sheet(df.iloc[-1, 3]) or 0.0

                if gt_billing_induk is not None and gt_amount_induk is not None:
                    if abs(gt_billing_induk - gt_billing_anak) > 0.01 or abs(gt_amount_induk - gt_amount_anak) > 0.01:
                        return False, f"❌ Ditolak! Grand Total {kategori} beda dengan tabel Induk DATEL (D27/E27)."

                if kategori == "RBS_PRODUK_DATEL":
                    df_update = df.iloc[6:54, 1:13]
                    eksekusi_sheets_aman(sheet.update, range_name='E32', values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                    pesan = "✅ Update RBS PRODUK DATEL berhasil memvalidasi Induk dan mendarat di E32!"
                else:
                    df_update = df.iloc[6:79, 1:13]
                    eksekusi_sheets_aman(sheet.update, range_name='X5', values=_df_ke_matrix_gspread(df_update), value_input_option='USER_ENTERED')
                    pesan = "✅ Update RBS UMUR CUSTOMER berhasil memvalidasi Induk dan mendarat di X5!"

        return True, pesan

    except Exception as e:
        pesan_error = str(e).replace('`', '').replace('*', '').replace('_', '').replace('[', '').replace(']', '')
        return False, f"⚠️ Gagal injeksi C3MR: {pesan_error}"