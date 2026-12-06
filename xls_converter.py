import pandas as pd
import os

def sterilkan_xls_ke_xlsx(path_file_lama):
    """
    Fungsi untuk menyulap file .xls yang aslinya XLSX atau HTML 
    menjadi .xlsx murni yang aman diproses oleh openpyxl.
    """
    path_file_baru = path_file_lama.replace('.xls', '.xlsx')
    
    try:
        # SKENARIO 1: Coba baca sebagai Excel modern (.xlsx disguised as .xls)
        # sheet_name=None membaca semua sheet sekaligus (CR, CYC, dll)
        semua_sheet = pd.read_excel(path_file_lama, sheet_name=None, engine='openpyxl')
        
        with pd.ExcelWriter(path_file_baru, engine='openpyxl') as writer:
            for nama_sheet, df in semua_sheet.items():
                df = df.dropna(how='all').reset_index(drop=True)
                df.to_excel(writer, index=False, sheet_name=nama_sheet)
                
        return True, path_file_baru, "Konversi file (XLSX berkedok XLS) berhasil."

    except Exception as e_xlsx:
        try:
            # SKENARIO 2: Coba baca sebagai HTML (XLS Siluman ala C3MR)
            daftar_tabel = pd.read_html(path_file_lama)
            
            with pd.ExcelWriter(path_file_baru, engine='openpyxl') as writer:
                for i, df in enumerate(daftar_tabel):
                    df = df.dropna(how='all').reset_index(drop=True)
                    df.to_excel(writer, index=False, sheet_name=f"Sheet_Data_{i+1}")
                    
            return True, path_file_baru, "Konversi XLS (HTML) ke XLSX berhasil."

        except Exception as e_html:
            try:
                # SKENARIO 3: Terakhir, coba format XLS jadul beneran (.xls 97-2003) pakai xlrd
                semua_sheet_jadul = pd.read_excel(path_file_lama, sheet_name=None, engine='xlrd')
                
                with pd.ExcelWriter(path_file_baru, engine='openpyxl') as writer:
                    for nama_sheet, df in semua_sheet_jadul.items():
                        df = df.dropna(how='all').reset_index(drop=True)
                        df.to_excel(writer, index=False, sheet_name=nama_sheet)
                
                return True, path_file_baru, "Konversi XLS Jadul ke XLSX berhasil."
                
            except Exception as e_all:
                return False, None, f"File rusak atau format tidak dikenali. Error: {e_all}"