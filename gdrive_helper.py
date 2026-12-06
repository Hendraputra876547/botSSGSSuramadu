import os
import json
from datetime import datetime, timedelta, timezone
from dotenv import load_dotenv
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

load_dotenv()

SCOPES = ["https://www.googleapis.com/auth/drive"]

def _get_drive_service():
    cred_json_env = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
    cred_file = os.getenv("GOOGLE_APPLICATION_CREDENTIALS", "credentials.json").strip()

    if cred_json_env:
        info = json.loads(cred_json_env)
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    elif os.path.exists(cred_file):
        creds = Credentials.from_service_account_file(cred_file, scopes=SCOPES)
    else:
        raise FileNotFoundError("Kredensial Google Service Account tidak ditemukan.")

    return build("drive", "v3", credentials=creds, cache_discovery=False)

def arsipkan_ke_drive(path_lokal, nama_file_asli, modul="UMUM"):
    """
    Mengunggah salinan file laporan mentah ke folder Google Drive sebelum file lokal dihapus.
    Mengembalikan link file di Drive atau None jika GDRIVE_FOLDER_ID belum diatur.
    """
    folder_id = os.getenv("GDRIVE_FOLDER_ID", "").strip()
    if not folder_id or not os.path.exists(path_lokal):
        return None

    try:
        service = _get_drive_service()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nama_arsip = f"[{modul}]_{timestamp}_{nama_file_asli}"

        metadata = {
            "name": nama_arsip,
            "parents": [folder_id]
        }
        media = MediaFileUpload(
            path_lokal,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            resumable=False
        )
        file_terunggah = service.files().create(
            body=metadata,
            media_body=media,
            fields="id, webViewLink",
            supportsAllDrives=True
        ).execute()

        return file_terunggah.get("webViewLink")
    except Exception as e:
        print(f"⚠️ Gagal mengarsipkan {nama_file_asli} ke Google Drive: {e}")
        return None

def bersihkan_arsip_drive_lama(hari_retensi=7):
    """
    Menghapus file arsip di dalam folder Google Drive yang berumur lebih dari N hari
    agar kuota penyimpanan Drive tetap hemat.
    """
    folder_id = os.getenv("GDRIVE_FOLDER_ID", "").strip()
    if not folder_id:
        return 0

    try:
        service = _get_drive_service()
        batas_waktu = (datetime.now(timezone.utc) - timedelta(days=hari_retensi)).isoformat()
        query = (
            f"'{folder_id}' in parents and "
            f"createdTime < '{batas_waktu}' and "
            f"trashed = false"
        )

        hasil = service.files().list(
            q=query,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True
        ).execute()

        daftar_lama = hasil.get("files", [])
        jumlah_dihapus = 0
        for item in daftar_lama:
            service.files().delete(fileId=item["id"], supportsAllDrives=True).execute()
            jumlah_dihapus += 1

        if jumlah_dihapus > 0:
            print(f"🧹 Auto-cleanup Drive: {jumlah_dihapus} file arsip (> {hari_retensi} hari) dihapus.")
        return jumlah_dihapus
    except Exception as e:
        print(f"⚠️ Gagal membersihkan arsip lama di Drive: {e}")
        return 0