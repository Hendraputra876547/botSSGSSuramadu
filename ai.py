import os
import time
import pandas as pd
from dotenv import load_dotenv
from google import genai
from google.genai import types

try:
    import docx
except ImportError:
    docx = None

load_dotenv()

# Default ke Gemini 4 gratis (bisa diganti lewat variabel GEMINI_MODEL di .env)
MODEL_DEFAULT = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite").strip()

def _get_client():
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise ValueError("GEMINI_API_KEY belum diisi di file .env")
    return genai.Client(api_key=api_key)

def cek_daftar_model():
    """Mengambil daftar seluruh model yang aktif pada API key ini."""
    client = _get_client()
    return [m.name for m in client.models.list()]

def analisis_lampiran_visual(path_gambar, kategori_cv="", pertanyaan_user=""):
    """
    Membaca gambar hasil olahan CV menggunakan Gemini Multimodal dengan
    auto-fallback ke model cadangan jika server utama mengalami 503/429.
    """
    try:
        with open(path_gambar, "rb") as f:
            img_bytes = f.read()

        mime = "image/png" if path_gambar.lower().endswith(".png") else "image/jpeg"
        media_part = types.Part.from_bytes(data=img_bytes, mime_type=mime)

        if pertanyaan_user.strip():
            prompt = (
                "Kamu adalah asisten operasional & teknis Telkom Suramadu. "
                "Perhatikan gambar lampiran berikut. "
                f"Jawab pertanyaan user ini secara singkat, jelas, dan langsung ke inti:\n\"{pertanyaan_user}\""
            )
        elif "Tangkapan Layar" in kategori_cv:
            prompt = (
                "Kamu adalah asisten teknis IT & operasional Telkom Suramadu. "
                "Perhatikan screenshot kendala/dashboard berikut (area sensitif sudah disensor demi keamanan). "
                "Berikan:\n"
                "1. **Indikasi Kendala:** (1 kalimat singkat apa yang terjadi di layar)\n"
                "2. **Saran Tindakan:** (maksimal 3 langkah praktis yang harus dilakukan user sekarang)."
            )
        elif "Dokumen" in kategori_cv:
            prompt = (
                "Kamu adalah asisten administrasi & operasional Telkom Suramadu. "
                "Perhatikan foto dokumen/catatan yang sudah dirapikan berikut. "
                "Berikan:\n"
                "1. **Ringkasan Isi:** (2–3 poin singkat tentang isi utama, nama/pihak, tanggal, atau angka penting yang terlihat)\n"
                "2. **Saran Tindak Lanjut:** (1–2 langkah operasional yang perlu dilakukan terkait dokumen ini)."
            )
        else:
            prompt = (
                "Kamu adalah asisten operasional Telkom Suramadu. "
                "Perhatikan foto lampiran lapangan berikut dan berikan:\n"
                "1. **Identifikasi Kondisi Visual:** (1–2 kalimat singkat tentang objek/kondisi yang terlihat)\n"
                "2. **Catatan Operasional:** (1 saran tindak lanjut singkat)."
            )

        model_utama = os.getenv("GEMINI_MODEL_MULTIMODAL", "gemini-3.8-flash").strip()
        daftar_model = list(dict.fromkeys([
            "gemini-3.6-flash",
            "gemini-3.5-flash-lite",
            model_utama
        ]))

        client = _get_client()
        error_terakhir = None

        for nama_model in daftar_model:
            try:
                response = client.models.generate_content(
                    model=nama_model,
                    contents=[prompt, media_part],
                    config=types.GenerateContentConfig(temperature=0.2)
                )
                hasil = (response.text or "").strip()
                if hasil:
                    return hasil
            except Exception as err_model:
                error_terakhir = err_model
                err_str = str(err_model)
                # Jika server penuh (503) atau limit kuota (429), jeda sebentar lalu pindah ke model berikutnya
                if any(kode in err_str for kode in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                    time.sleep(1.5)
                    continue
                break

        return f"⚠️ Ringkasan AI sementara tidak tersedia: {error_terakhir}"
    except Exception as e:
        return f"⚠️ Gagal membaca file gambar untuk AI: {e}"

def deteksi_jenis_laporan_via_ai(df_pertama):
    """
    Mengirim 5 baris pertama dari dataframe ke Gemini untuk diklasifikasikan.
    """
    sampel_data = df_pertama.head(5).to_string()

    prompt = f"""
    Kamu adalah sistem routing data otomatis di Telkom Suramadu.
    Tugasmu HANYA membaca sampel tabel di bawah ini dan mengklasifikasikan jenis laporannya.

    ATURAN KLASIFIKASI:
    1. Jika tabel memiliki indikator kolom seperti 'WITEL', 'BILLING', 'L11', atau metrik tagihan C3MR, jawab: C3MR
    2. Jika tabel memiliki indikator Collection Rate, Siklus, CR/CYC, atau tagihan harian, jawab: CR_CYC
    3. Jika tidak dikenali atau sama sekali di luar konteks Telkom, jawab: UNKNOWN

    HANYA keluarkan SATU KATA (C3MR, CR_CYC, atau UNKNOWN). Dilarang memberikan penjelasan apa pun.

    SAMPEL TABEL:
    {sampel_data}
    """

    try:
        client = _get_client()
        response = client.models.generate_content(
            model=MODEL_DEFAULT,
            contents=prompt,
            config=types.GenerateContentConfig(
                temperature=0.0
            )
        )
        hasil = (response.text or "").strip().upper()
        return hasil if hasil in {"C3MR", "CR_CYC", "UNKNOWN"} else "UNKNOWN"
    except Exception as e:
        print(f"Error AI Router: {e}")
        return "ERROR"
    
def _generate_teks_dengan_fallback(contents, urutan_model, temperature=0.2):
    """Helper terpusat untuk menjalankan generate_content dengan perpindahan model otomatis saat 503/429."""
    client = _get_client()
    error_terakhir = None

    for nama_model in dict.fromkeys(urutan_model):
        try:
            response = client.models.generate_content(
                model=nama_model,
                contents=contents,
                config=types.GenerateContentConfig(temperature=temperature)
            )
            hasil = (response.text or "").strip()
            if hasil:
                return hasil
        except Exception as err_model:
            error_terakhir = err_model
            if any(k in str(err_model) for k in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                time.sleep(1.5)
                continue
            break

    raise RuntimeError(error_terakhir)

def rangkum_laporan_c3mr(path_excel):
    """Membaca tabel C3MR dan menyusun rangkuman eksekutif menggunakan Gemini 4 Hydrogen."""
    try:
        df = pd.read_excel(path_excel, header=None).dropna(how="all")
        # Ambil 45 baris awal + 5 baris terakhir agar Grand Total selalu ikut terbaca
        if len(df) > 50:
            df_ringkas = pd.concat([df.head(45), df.tail(5)])
        else:
            df_ringkas = df

        teks_tabel = df_ringkas.fillna("").to_string(index=False)
        prompt = (
            "Kamu adalah analis bisnis B2B Telkom Suramadu.\n"
            "Susun rangkuman eksekutif singkat dari data laporan C3MR berikut dalam bahasa Indonesia.\n"
            "Cakupan wajib:\n"
            "1. Periode & Jenis Tabel yang terdeteksi.\n"
            "2. Capaian Utama / Grand Total (Billing / Amount / Rasio).\n"
            "3. Segmen, Telda, atau Produk dengan kontribusi tertinggi dan terendah.\n"
            "4. Catatan perhatian atau saran tindak lanjut singkat (maksimal 2 poin).\n\n"
            "ATURAN FORMAT: Dilarang keras menggunakan tanda pagar (#) untuk judul atau garis pemisah (---). "
            "Gunakan teks tebal (*contoh*) dan poin bullet (•) saja agar rapi di Telegram.\n\n"
            f"DATA C3MR:\n{teks_tabel[:14000]}"
        )
        return _generate_teks_dengan_fallback(
            prompt,
            urutan_model=["gemini-4-hydrogen", "gemini-3.6-flash", "gemini-3.5-flash-lite"],
            temperature=0.2
        )
    except Exception as e:
        return f"⚠️ Gagal menyusun rangkuman C3MR: {e}"

def rangkum_laporan_crcyc(df_cr, df_cyc, jenis_tabel=""):
    """Menganalisis DataFrame CR dan CYC yang sudah diparsing oleh task_crcyc."""
    try:
        teks_cr = df_cr.to_string(index=False) if df_cr is not None else "Tidak ada data CR"
        teks_cyc = df_cyc.to_string(index=False) if df_cyc is not None else "Tidak ada data CYC"

        prompt = (
            f"Kamu adalah analis collection & billing Telkom Suramadu (Kategori Tabel: {jenis_tabel}).\n"
            "Analisis perbandingan performa Collection Rate (CR) dan Cycle (CYC) dari dua tabel berikut.\n"
            "Soroti:\n"
            "1. Tingkat capaian keseluruhan & segmen/produk paling unggul.\n"
            "2. Segmen/produk dengan performa paling tertinggal atau tunggakan tertinggi.\n"
            "3. Rekomendasi prioritas penagihan (maksimal 2 langkah konkret).\n\n"
            "ATURAN FORMAT: Dilarang keras menggunakan tanda pagar (#) atau garis pemisah (---). "
            "Gunakan teks tebal (*contoh*) dan poin bullet (•) saja.\n\n"
            f"TABEL COLLECTION RATE (CR):\n{teks_cr[:7000]}\n\n"
            f"TABEL SIKLUS TAGIHAN (CYC):\n{teks_cyc[:7000]}"
        )
        return _generate_teks_dengan_fallback(
            prompt,
            urutan_model=["gemini-4-hydrogen", "gemini-3.6-flash", "gemini-3.5-flash-lite"],
            temperature=0.2
        )
    except Exception as e:
        return f"⚠️ Gagal menganalisis data CR/CYC: {e}"

def proses_dokumen_office(path_file, mode="sum"):
    """
    Memproses file .pdf (via Gemini Multimodal) atau .docx (via python-docx + Gemini).
    mode: 'sum' (Rangkuman Eksekutif) atau 'ocr' (Ekstrak Teks Utuh).
    """
    ext = os.path.splitext(path_file)[1].lower()

    if ext == ".doc":
        return "⚠️ Format `.doc` lama tidak didukung. Silakan simpan ulang file sebagai `.docx` atau `.pdf` terlebih dahulu."

    if ext == ".docx":
        if docx is None:
            return "⚠️ Library `python-docx` belum terpasang di server. Jalankan `pip install python-docx`."
        try:
            doc_obj = docx.Document(path_file)
            bagian_teks = [p.text.strip() for p in doc_obj.paragraphs if p.text.strip()]
            for tabel in doc_obj.tables:
                for row in tabel.rows:
                    baris_sel = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                    bagian_teks.append(" | ".join(baris_sel))

            isi_dokumen = "\n".join(bagian_teks)
            if not isi_dokumen.strip():
                return "⚠️ Dokumen Word kosong atau hanya berisi gambar tanpa teks."

            prompt = (
                "Kamu adalah asisten operasional Telkom Suramadu.\n"
                "Buat rangkuman eksekutif yang padat dan terstruktur dari dokumen Word berikut "
                "(mencakup tujuan/konteks dokumen, poin-poin utama, angka/tanggal penting, dan tindak lanjut).\n"
                "ATURAN FORMAT: Dilarang menggunakan tanda pagar (#) atau garis pemisah (---). "
                "Gunakan teks tebal (*contoh*) dan poin bullet (•) saja.\n\n"
                f"ISI DOKUMEN:\n{isi_dokumen[:15000]}"
            )
            return _generate_teks_dengan_fallback(
                prompt,
                urutan_model=["gemini-4-hydrogen", "gemini-3.6-flash", "gemini-3.5-flash-lite"],
                temperature=0.2
            )
        except Exception as e:
            return f"⚠️ Gagal membaca dokumen Word: {e}"

    if ext == ".pdf":
        try:
            with open(path_file, "rb") as f:
                pdf_bytes = f.read()

            media_part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
            if mode == "ocr":
                prompt = (
                    "Ekstrak seluruh teks dan struktur tabel dari dokumen PDF ini secara akurat dan rapi "
                    "dari halaman awal hingga akhir tanpa menambahkan komentar pembuka atau penutup."
                )
            else:
                prompt = (
                    "Kamu adalah asisten operasional Telkom Suramadu.\n"
                    "Baca dokumen PDF ini dan susun rangkuman eksekutif (maksimal 5 poin utama: "
                    "intinya tentang apa, pihak/angka/tanggal penting, dan tindak lanjut yang diperlukan).\n"
                    "ATURAN FORMAT: Dilarang menggunakan tanda pagar (#) atau garis pemisah (---). "
                    "Gunakan teks tebal (*contoh*) dan poin bullet (•) saja."
                )

            return _generate_teks_dengan_fallback(
                [prompt, media_part],
                urutan_model=["gemini-3.6-flash", "gemini-3.5-flash-lite", "gemini-3.8-flash"],
                temperature=0.1 if mode == "ocr" else 0.2
            )
        except Exception as e:
            return f"⚠️ Gagal memproses file PDF: {e}"

    return "⚠️ Format dokumen tidak dikenali."

if __name__ == "__main__":
    print(f"Model aktif: {MODEL_DEFAULT}\n")
    print("Daftar model yang tersedia di API key kamu:")
    for nama_model in cek_daftar_model():
        print("-", nama_model)