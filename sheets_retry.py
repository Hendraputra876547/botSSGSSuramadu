import time
import random
from gspread.exceptions import APIError

def eksekusi_sheets_aman(fungsi_api, *args, max_percobaan=4, **kwargs):
    """
    Menjalankan operasi gspread dengan retry otomatis (exponential backoff)
    jika terkena limit kuota API (429) atau gangguan server Google (500/503).
    """
    for percobaan in range(max_percobaan):
        try:
            return fungsi_api(*args, **kwargs)
        except APIError as e:
            kode_status = getattr(e.response, "status_code", None)
            pesan_err = str(e)
            is_rate_limit = (
                kode_status in {429, 500, 502, 503}
                or "429" in pesan_err
                or "Quota exceeded" in pesan_err
            )
            if is_rate_limit and percobaan < max_percobaan - 1:
                jeda = (2 ** percobaan) + random.uniform(0.5, 1.5)
                print(f"⚠️ Limit API Google Sheets ({kode_status}). Mencoba ulang dalam {jeda:.1f} detik...")
                time.sleep(jeda)
                continue
            raise