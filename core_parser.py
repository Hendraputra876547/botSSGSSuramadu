import pandas as pd

def read_raw_excel(path_location):
    try:
        try:
            dict_df = pd.read_excel(path_location, sheet_name=None, engine='openpyxl')
            daftar_tabel = list(dict_df.values())

        except Exception:
            daftar_tabel = pd.read_html(path_location)

        return True, daftar_tabel, None
    
    except ValueError as ve:
        return False, None, f"Format data tidak dikenali atau tabel kosong: {ve}"
    
    except Exception as e:
        return False, None, f"Gagal mengekstrak dokumen: {e}"