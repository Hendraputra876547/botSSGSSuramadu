import telebot
import os
import core_parser
import gc
import pandas as pd
import task_monitor_c3mr
import task_crcyc
import task_comvis
import threading
import time
from dotenv import load_dotenv
from datetime import datetime, timedelta, timezone
from http.server import HTTPServer, BaseHTTPRequestHandler
from telebot import types, apihelper
from threading import Timer, Lock

from xls_converter import sterilkan_xls_ke_xlsx
import ai
from ai import deteksi_jenis_laporan_via_ai

batch_lock = Lock()
wadah_user = {}
timer_user = {}
apihelper.READ_TIMEOUT = 60
apihelper.CONNECT_TIMEOUT = 60

load_dotenv()

TOKEN_API = os.getenv("TOKEN_API")
if not TOKEN_API:
    raise ValueError("❌ TOKEN_API tidak ditemukan! Pastikan file .env atau Environment Variable sudah diatur.")

try:
    import activity_logger
except ImportError:
    activity_logger = None

ADMIN_IDS = [
    int(x.strip()) for x in os.getenv("ADMIN_IDS", "").split(",") if x.strip().isdigit()
]
LOOKER_STUDIO_URL = os.getenv("LOOKER_STUDIO_URL", "https://lookerstudio.google.com")
SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "MASTER_GOOGLE_SHEETS")

bot = telebot.TeleBot(TOKEN_API)

def is_admin(user_id):
    return user_id in ADMIN_IDS

def format_identitas_user(user):
    nama = f"{user.first_name or ''} {user.last_name or ''}".strip()
    username = f" (@{user.username})" if getattr(user, "username", None) else ""
    return f"{nama}{username}" if nama else str(user.id)

def kirim_alert_admin(pesan_alert):
    for admin_id in ADMIN_IDS:
        try:
            bot.send_message(admin_id, pesan_alert, parse_mode='Markdown')
        except Exception:
            bot.send_message(admin_id, pesan_alert.replace('*', '').replace('`', ''))

def hapus_file_lokal(path_file):
    try:
        if path_file and os.path.exists(path_file):
            os.remove(path_file)
    except Exception:
        pass

if not os.path.exists('downloads'):
    os.makedirs('downloads')

excel_lock = threading.Lock()
processed_msg_ids = []
memori_sementara = {}
memori_c3mr = {}
memori_dokumen = {}

@bot.message_handler(commands=['start', 'help'])
def sambutan_awal(message):
    id_user = message.from_user.id
    nama_user = message.from_user.first_name or "Rekan"

    teks = (
        f"Halo, **{nama_user}**! 👋\n"
        "Bot ini membantu otomatisasi pelaporan operasional & analisis dokumen:\n\n"
        "1. 📊 **Laporan Excel (`.xls` / `.xlsx`):** Kirim satu file atau blok banyak file sekaligus (*Group Items*) untuk validasi & injeksi otomatis (`CR/CYC`, `C3MR`, `RBS`, `PraNPC`).\n"
        "2. 📑 **Dokumen (`.pdf` / `.docx`):** Rangkuman eksekutif AI atau ekstraksi teks OCR.\n"
        "3. 🖼️ **Foto / Gambar:** Inspeksi visual menggunakan modul *Computer Vision*.\n\n"
        "💡 *Nggak perlu pilih menu dulu—langsung kirim atau drag-and-drop file ke chat ini, bot otomatis menyesuaikan.*"
    )

    markup = types.InlineKeyboardMarkup()
    markup.row(types.InlineKeyboardButton("📖 Panduan & Aturan Cut-Off", callback_data="menu_panduan"))
    markup.row(types.InlineKeyboardButton("🧾 Riwayat Aktivitas Saya (/mylog)", callback_data="menu_mylog"))

    if is_admin(id_user):
        markup.row(types.InlineKeyboardButton("📊 Dashboard Monitoring (Admin)", callback_data="menu_dashboard"))

    bot.send_message(message.chat.id, teks, reply_markup=markup, parse_mode='Markdown')

@bot.message_handler(commands=['panduan'])
def kirim_panduan(message):
    teks_panduan = (
        "📖 **ATURAN SINGKAT UPLOAD LAPORAN**\n\n"
        "• **Batch Upload (*Group Items*):** Blok beberapa file Excel sekaligus saat mengirim; bot otomatis mengurutkan tabel induk (`UBIS` / `DATEL`) lebih dulu.\n"
        "• **Aturan Cut-Off Tanggal 5/6:** Tanggal 1–5 masih masuk siklus bulan sebelumnya; mulai tanggal 6 otomatis bergeser ke siklus bulan berjalan.\n"
        "• **Validasi Silang:** File rincian (`Produk Datel` / `Umur Customer`) wajib memiliki *Grand Total* yang sama dengan tabel induknya, jika beda akan ditolak otomatis.\n"
        "• **Cek Pekerjaan:** Ketik `/mylog` kapan saja untuk melihat status unggahanmu."
    )
    bot.send_message(message.chat.id, teks_panduan, parse_mode='Markdown')

@bot.message_handler(commands=['mylog'])
def cek_log_pribadi(message):
    id_user = message.from_user.id
    if not activity_logger:
        bot.reply_to(message, "ℹ️ Modul pencatat log (`activity_logger.py`) belum terhubung.")
        return

    ringkasan = activity_logger.ambil_log_user(id_user, limit=10)
    bot.send_message(message.chat.id, ringkasan, parse_mode='Markdown')

@bot.message_handler(commands=['dashboard'])
def kirim_dashboard_admin(message):
    id_user = message.from_user.id
    if not is_admin(id_user):
        bot.reply_to(message, "⛔ Akses ditolak. Perintah `/dashboard` hanya tersedia untuk Admin.")
        return

    if not activity_logger:
        bot.reply_to(message, "ℹ️ Modul `activity_logger.py` belum terhubung untuk merender grafik.")
        return

    pesan_tunggu = bot.reply_to(message, "⏳ Sedang merender grafik dashboard mingguan...")
    path_png, caption_rekap = activity_logger.buat_dashboard_png()

    markup = types.InlineKeyboardMarkup()
    markup.row(types.InlineKeyboardButton("🔗 Buka Dashboard Interaktif (Looker Studio)", url=LOOKER_STUDIO_URL))

    with open(path_png, 'rb') as img:
        bot.send_photo(message.chat.id, img, caption=caption_rekap, reply_markup=markup, parse_mode='Markdown')

    bot.delete_message(message.chat.id, pesan_tunggu.message_id)
    hapus_file_lokal(path_png)

@bot.message_handler(content_types=['document'])
def ambil_file(message):
    id_user = message.chat.id
    if message.message_id in processed_msg_ids:
        return
    processed_msg_ids.append(message.message_id)
    if len(processed_msg_ids) > 100:
        processed_msg_ids.pop(0)
    try:
        if not message.document:
            return
            
        file_name = message.document.file_name
        file_id = message.document.file_id
        typeoffile = os.path.splitext(file_name)[1].lower()

        # Cek apakah file ini bagian dari Group Items (Batch)
        is_batch = message.media_group_id is not None

        if typeoffile not in ['.xls', '.xlsx', '.csv', '.pdf', '.doc', '.docx']:
            if not is_batch:
                bot.reply_to(message, f"⚠️ Format `{typeoffile}` saat ini belum didukung.")
            return

        if is_batch:
            # -----------------------------------------------------
            # ALUR BATCH (GROUP ITEMS) - Mode Silent
            # -----------------------------------------------------
            # Mode ini hanya memproses file Excel CR/CYC
            if typeoffile not in ['.xls', '.xlsx']:
                return 

            with batch_lock:
                group_id = message.media_group_id
                
                # Buat wadah baru jika group_id ini belum ada
                if group_id not in wadah_user:
                    msg = bot.send_message(id_user, "📥 Menerima *Group Items*... (Menunggu transfer selesai)")
                    wadah_user[group_id] = {
                        'id_user': id_user,
                        'msg_id': msg.message_id, 
                        'data': []
                    }
                
                # Masukkan file ke wadah
                wadah_user[group_id]['data'].append((file_id, file_name))

                # Refresh timer 10 detik
                if group_id in timer_user:
                    timer_user[group_id].cancel()
                    
                timer_user[group_id] = Timer(10.0, proses_keranjang_batch, args=[group_id])
                timer_user[group_id].start()
            return
            
        else:
            # -----------------------------------------------------
            # ALUR SINGLE FILE (Satu Pesan Status Dinamis)
            # -----------------------------------------------------
            status_msg = bot.reply_to(message, f"📥 Menerima `{file_name}`. Sedang mengunduh...")
            msg_id = status_msg.message_id
            
            file_info = bot.get_file(file_id)
            download_file = bot.download_file(file_info.file_path)
            
            unique_file_name = f"{id_user}_{file_name}"
            path_location = f"downloads/{unique_file_name}"
            
            with open(path_location, 'wb') as new_file:
                new_file.write(download_file)

            if typeoffile == '.xls':
                bot.edit_message_text("🛠️ Mendeteksi format XLS. Sedang mengonversikan ke XLSX...", chat_id=id_user, message_id=msg_id)
                sukses, path_xlsx_baru, pesan = sterilkan_xls_ke_xlsx(path_location)
                if sukses:
                    path_location = path_xlsx_baru
                else:
                    bot.edit_message_text(f"❌ Gagal mensterilkan file: {pesan}", chat_id=id_user, message_id=msg_id)
                    hapus_file_lokal(path_location)
                    return

            markup = types.InlineKeyboardMarkup()

            if typeoffile in ['.xls', '.xlsx', '.csv']:
                bot.edit_message_text("🧠 AI sedang menginspeksi struktur data dalam file...", chat_id=id_user, message_id=msg_id)
                sukses_baca, daftar_tabel, error_msg = core_parser.read_raw_excel(path_location)
                
                if not sukses_baca:
                    bot.edit_message_text(error_msg, chat_id=id_user, message_id=msg_id)
                    hapus_file_lokal(path_location)
                    return
                    
                df_tes = daftar_tabel[0]
                is_c3mr = False
                for i in range(min(10, len(df_tes))):
                    teks_sel = str(df_tes.iloc[i, 0]).upper()
                    if "LAPORAN BULANAN C3MR PERIODE" in teks_sel or "C3MR PERIODE" in teks_sel:
                        is_c3mr = True
                        break
                
                tipe_laporan = 'C3MR' if is_c3mr else deteksi_jenis_laporan_via_ai(df_tes)

                if tipe_laporan == 'C3MR':
                    memori_c3mr[id_user] = {
                        'nama_file': file_name,
                        'path': path_location,
                        'waktu_upload': time.time()
                    }
                    btn_inject = types.InlineKeyboardButton("💉 Inject ke Master Sheets", callback_data="inj_c3mr")
                    btn_rangkum = types.InlineKeyboardButton("📝 Rangkuman Eksekutif AI", callback_data="sum_c3mr") 
                    btn_batal = types.InlineKeyboardButton("❌ Batal", callback_data="btl_c3mr")
                    markup.row(btn_inject)
                    markup.row(btn_rangkum, btn_batal)

                    pesan = f"📊 **Data C3MR Terdeteksi:** `{file_name}`\nSilakan pilih aksi selanjutnya:"
                    bot.edit_message_text(pesan, chat_id=id_user, message_id=msg_id, reply_markup=markup, parse_mode='Markdown')

                elif tipe_laporan == 'CR_CYC':
                    sukses, data_parsed, pesan_info = task_crcyc.proses_cr_cyc_dinamis(path_location)
                    if not sukses:
                        bot.edit_message_text(pesan_info, chat_id=id_user, message_id=msg_id)
                        hapus_file_lokal(path_location)
                        return
                        
                    memori_sementara[id_user] = [{
                        'nama': file_name,
                        'path': path_location,
                        'cr': data_parsed[0],
                        'cyc': data_parsed[1],
                        'jenis': data_parsed[2],
                        'tipe': 'CR_CYC',
                        'waktu_upload': time.time()
                    }]
                    
                    btn_inject = types.InlineKeyboardButton("💉 Inject ke Master", callback_data="inj_crcyc")
                    btn_validasi = types.InlineKeyboardButton("🔍 Analisis & Rangkum", callback_data="val_crcyc")
                    btn_batal = types.InlineKeyboardButton("❌ Batal", callback_data="btl_crcyc")
                    markup.row(btn_inject, btn_validasi, btn_batal)
                    
                    pesan = f"📈 **Data CR/CYC Terdeteksi:** `{file_name}`\nAI mendeteksi laporan siklus tunggal. Pilih aksi:"
                    bot.edit_message_text(pesan, chat_id=id_user, message_id=msg_id, reply_markup=markup, parse_mode='Markdown')
                    
                else:
                    bot.edit_message_text("❓ AI tidak mengenali struktur tabel ini. Pastikan format file sesuai dengan standar Telkom.", chat_id=id_user, message_id=msg_id)

            elif typeoffile == '.pdf':
                memori_dokumen[id_user] = {
                    'nama': file_name,
                    'path': path_location,
                    'ext': typeoffile,
                    'waktu_upload': time.time()
                }
                btn_rangkum = types.InlineKeyboardButton("📝 Rangkum Eksekutif", callback_data="doc_sum")
                btn_ekstrak = types.InlineKeyboardButton("📑 Ekstrak Teks OCR", callback_data="doc_ocr")
                btn_batal = types.InlineKeyboardButton("❌ Batal", callback_data="doc_btl")
                markup.row(btn_rangkum, btn_ekstrak)
                markup.row(btn_batal)
                bot.edit_message_text(f"📕 **Dokumen PDF Terdeteksi:** `{file_name}`\nPilih aksi:", chat_id=id_user, message_id=msg_id, reply_markup=markup, parse_mode='Markdown')

            elif typeoffile in ['.doc', '.docx']:
                memori_dokumen[id_user] = {
                    'nama': file_name,
                    'path': path_location,
                    'ext': typeoffile,
                    'waktu_upload': time.time()
                }
                btn_rangkum = types.InlineKeyboardButton("📝 Baca & Rangkum", callback_data="doc_sum")
                btn_batal = types.InlineKeyboardButton("❌ Batal", callback_data="doc_btl")
                markup.row(btn_rangkum, btn_batal)
                bot.edit_message_text(f"📘 **Dokumen Word Terdeteksi:** `{file_name}`\nPilih aksi:", chat_id=id_user, message_id=msg_id, reply_markup=markup, parse_mode='Markdown')

    except Exception as e:
        bot.send_message(id_user, f"Terjadi kesalahan sistem: \n {e}")

def proses_keranjang_batch(group_id):
    with batch_lock:
        data_keranjang = wadah_user.pop(group_id, None)
        if group_id in timer_user:
            del timer_user[group_id]
            
    if not data_keranjang or not data_keranjang['data']:
        return
        
    id_user = data_keranjang['id_user']
    msg_id = data_keranjang['msg_id']
    daftar_file = data_keranjang['data']
    
    try:
        bot.edit_message_text(f"⏳ Menganalisis **{len(daftar_file)} file** *Group Items*...", chat_id=id_user, message_id=msg_id, parse_mode='Markdown')
    except:
        pass
    
    hasil_batch = []
    
    for file_id, nama_file in daftar_file:
        try:
            file_info = bot.get_file(file_id)
            download_file = bot.download_file(file_info.file_path)
            path_location = f"downloads/{id_user}_{nama_file}"
            
            with open(path_location, 'wb') as new_file:
                new_file.write(download_file)

            typeoffile = os.path.splitext(nama_file)[1].lower()
            if typeoffile == '.xls':
                sukses, path_xlsx, _ = sterilkan_xls_ke_xlsx(path_location)
                if sukses:
                    path_location = path_xlsx

            df_cek = pd.read_excel(path_location, header=None)
            is_c3mr = False
            for i in range(min(10, len(df_cek))):
                if "C3MR PERIODE" in str(df_cek.iloc[i, 0]).upper():
                    is_c3mr = True
                    break
                    
            if is_c3mr:
                kategori_c3mr = "LAINNYA"
                area_filter = " ".join(df_cek.iloc[3:6, 0:2].fillna("").astype(str).values.flatten()).upper()
                if "UBIS" in area_filter and "DATEL" in area_filter:
                    kategori_c3mr = "UBIS_DATEL"
                elif "PRODUK" in area_filter or "UMUR" in area_filter:
                    kategori_c3mr = "DETAIL_ANAK"
                elif "DATEL" in area_filter:
                    kategori_c3mr = "DATEL_ONLY"
                elif "WITEL" in area_filter:
                    kategori_c3mr = "WITEL_ONLY"
                
                hasil_batch.append({
                    'nama': nama_file,
                    'path': path_location,
                    'tipe': 'C3MR',
                    'kategori': kategori_c3mr,
                    'waktu_upload': time.time()
                })
            else:
                sukses_proses, data_parsed, _ = task_crcyc.proses_cr_cyc_dinamis(path_location)
                if sukses_proses:
                    hasil_batch.append({
                        'nama': nama_file,
                        'path': path_location,
                        'cr': data_parsed[0],
                        'cyc': data_parsed[1],
                        'jenis': data_parsed[2],
                        'tipe': 'CR_CYC',
                        'waktu_upload': time.time()
                    })
        except Exception:
            pass

    if not hasil_batch:
        try:
            bot.edit_message_text("⚠️ Tidak ada data C3MR maupun CR/CYC yang valid dalam kumpulan file tersebut.", chat_id=id_user, message_id=msg_id)
        except:
            pass
        return

    # Auto-sorter: Dahulukan tabel induk (UBIS -> DATEL -> detail/WITEL)
    def prioritas_sort(item):
        if item.get('tipe') == 'CR_CYC' and "UBIS" in item.get('jenis', ''):
            return 0
        elif item.get('tipe') == 'C3MR' and item.get('kategori') == 'UBIS_DATEL':
            return 1
        elif item.get('tipe') == 'C3MR' and item.get('kategori') == 'DATEL_ONLY':
            return 2
        return 3

    hasil_batch.sort(key=prioritas_sort)
    with excel_lock:
        # Bersihkan file lama jika user masih punya sesi menggantung sebelumnya
        if id_user in memori_sementara:
            for item_lama in memori_sementara[id_user]:
                hapus_file_lokal(item_lama.get('path'))
        memori_sementara[id_user] = hasil_batch

    teks_pesan = f"✅ **{len(hasil_batch)} File Laporan Terdeteksi (Batch Mode)!**\n\n"
    teks_pesan += "📊 **Antrean Injeksi (Sudah Diurutkan):**\n"
    for i, item in enumerate(hasil_batch):
        if item.get('tipe') == 'C3MR':
            ikon = "🏢" if item.get('kategori') == 'UBIS_DATEL' else "📊"
            label_modul = "C3MR"
        else:
            ikon = "🏢" if "UBIS" in item.get('jenis', '') else "📦"
            label_modul = "CR/CYC"
        teks_pesan += f"{i+1}. {ikon} `[{label_modul}]` `{item['nama']}`\n"
        
    teks_pesan += "\n*Sistem otomatis mendahulukan file induk (UBIS/DATEL).*"

    markup = types.InlineKeyboardMarkup()
    btn_inject = types.InlineKeyboardButton(f"💉 Inject {len(hasil_batch)} File Sekaligus", callback_data="inj_batch")
    btn_batal = types.InlineKeyboardButton("❌ Batal", callback_data="btl_batch")
    markup.row(btn_inject)
    markup.row(btn_batal)

    try:
        bot.edit_message_text(teks_pesan, chat_id=id_user, message_id=msg_id, reply_markup=markup, parse_mode='Markdown')
    except Exception as e:
        pass

memori_cv = {}

@bot.message_handler(content_types=['photo'])
def take_photo(message):
    id_user = message.chat.id
    if message.message_id in processed_msg_ids:
        return
    processed_msg_ids.append(message.message_id)
    if len(processed_msg_ids) > 100:
        processed_msg_ids.pop(0)
    try:
        status_msg = bot.reply_to(message, "🖼️ Memproses lampiran visual & menyusun ringkasan AI...")

        file_id = message.photo[-1].file_id
        file_info = bot.get_file(file_id)
        download_file = bot.download_file(file_info.file_path)

        nama_file = f"img_{id_user}_{message.message_id}.jpg"
        path_photo = f"downloads/{nama_file}"

        with open(path_photo, 'wb') as new_file:
            new_file.write(download_file)

        (
            path_gray,
            path_enhanced,
            path_edges,
            path_cropped,
            path_features,
            path_censored,
            path_classification,
            label_ai,
            ringkasan_cluster
        ) = task_comvis.image_preprocessing(path_photo, nama_file)

        is_screenshot = "Tangkapan Layar" in label_ai
        path_output_karyawan = path_censored if is_screenshot else path_cropped
        judul_output = "🔒 **Screenshot Aman (Auto-Censored)**" if is_screenshot else "📄 **Dokumen Rapi (Auto-Cropped)**"

        markup = types.InlineKeyboardMarkup()
        markup.row(types.InlineKeyboardButton("🔬 Detail Pipeline CV (7 Tahap)", callback_data="cv_detail"))

        caption_karyawan = (
            f"{judul_output}\n"
            f"• **Kategori:** {label_ai}\n"
            f"• **Pola Visual:** {ringkasan_cluster.splitlines()[0]}\n\n"
            f"_File tahapan disimpan sementara 15 menit._"
        )

        with open(path_output_karyawan, 'rb') as foto_final:
            msg_foto = bot.send_photo(id_user, foto_final, caption=caption_karyawan, reply_markup=markup, parse_mode='Markdown')

        try:
            bot.edit_message_text("🧠 Foto selesai dirapikan. Gemini sedang menyusun ringkasan...", chat_id=id_user, message_id=status_msg.message_id)
        except Exception:
            pass

        msg_ids_sesi = [msg_foto.message_id]

        # Gemini otomatis merangkum isi dokumen/catatan atau menganalisis screenshot
        ringkasan_ai = ai.analisis_lampiran_visual(path_output_karyawan, kategori_cv=label_ai)
        teks_saran = (
            f"🤖 **RINGKASAN & ANALISIS AI (GEMINI)**\n\n"
            f"{ringkasan_ai}\n\n"
            f"💡 _Ingin tanya detail dari foto ini? **Reply** pesan ini dengan pertanyaanmu._"
        )
        try:
            msg_saran = bot.reply_to(msg_foto, teks_saran, parse_mode='Markdown')
        except Exception:
            msg_saran = bot.reply_to(msg_foto, teks_saran.replace('*', '').replace('`', '').replace('_', ''))
        msg_ids_sesi.append(msg_saran.message_id)

        memori_cv[id_user] = {
            'files': [path_photo, path_gray, path_enhanced, path_edges, path_cropped, path_features, path_censored, path_classification],
            'path_aman': path_output_karyawan,
            'label': label_ai,
            'msg_ids': msg_ids_sesi,
            'waktu': time.time()
        }

        bot.delete_message(id_user, status_msg.message_id)

        if activity_logger:
            activity_logger.catat_log(
                user_id=id_user,
                nama_user=format_identitas_user(message.from_user),
                kategori_fitur="AI_UTILITY",
                modul_target="COMVIS",
                nama_file=nama_file,
                status="SUKSES",
                durasi_detik=1.5
            )

    except Exception as e:
        bot.reply_to(message, f"⚠️ Gagal memproses citra: {e}")

@bot.message_handler(func=lambda m: m.reply_to_message is not None and m.content_type == 'text')
def tanya_lanjutan_gambar(message):
    id_user = message.chat.id
    sesi = memori_cv.get(id_user)
    if not sesi or message.reply_to_message.message_id not in sesi.get('msg_ids', []):
        return

    path_aman = sesi.get('path_aman')
    if not path_aman or not os.path.exists(path_aman):
        bot.reply_to(message, "⚠️ Sesi gambar sudah kedaluwarsa (lebih dari 15 menit). Silakan kirim ulang gambarnya.")
        return

    pesan_tunggu = bot.reply_to(message, "🧠 Gemini sedang menganalisis pertanyaanmu...")
    try:
        jawaban = ai.analisis_lampiran_visual(path_aman, kategori_cv=sesi.get('label', ''), pertanyaan_user=message.text)
        try:
            bot.edit_message_text(jawaban, chat_id=id_user, message_id=pesan_tunggu.message_id, parse_mode='Markdown')
        except Exception:
            bot.edit_message_text(jawaban.replace('*', '').replace('`', '').replace('_', ''), chat_id=id_user, message_id=pesan_tunggu.message_id)
    except Exception as e:
        bot.edit_message_text(f"⚠️ Gagal memproses pertanyaan: {e}", chat_id=id_user, message_id=pesan_tunggu.message_id)

# ==========================================
# LISTENER UNTUK MENANGKAP KLIK TOMBOL
# ==========================================
@bot.callback_query_handler(func=lambda call: True)
def respon_tombol(call):
    id_user = call.message.chat.id
    try:
        # Memecah callback_data (misal: "inj_c3mr|Laporan.xlsx" menjadi ["inj_c3mr", "Laporan.xlsx"])
        data_tombol = call.data.split('|')
        perintah = data_tombol[0]
        nama_file = data_tombol[1] if len(data_tombol) > 1 else ""

        if call.data == 'menu_panduan':
            bot.answer_callback_query(call.id)
            kirim_panduan(call.message)
            return
        
        elif call.data == 'menu_mylog':
            bot.answer_callback_query(call.id)
            call.message.from_user = call.from_user
            cek_log_pribadi(call.message)
            return
        
        elif call.data == 'menu_dashboard':
            bot.answer_callback_query(call.id)
            call.message.from_user = call.from_user
            kirim_dashboard_admin(call.message)
            return
        
        elif call.data in ['inj_crcyc', 'inj_batch']:
            if id_user not in memori_sementara:
                bot.send_message(id_user, "⚠️ Data kadaluarsa atau sesi terputus. Silakan upload ulang.")
                return
            
            bot.edit_message_text("⏳ Sedang menginjeksi antrean ke Master Google Sheets...", chat_id=id_user, message_id=call.message.message_id)
            
            with excel_lock:
                list_antrean = memori_sementara[id_user] 
                laporan_akhir = "🎯 **LAPORAN INJEKSI (GOOGLE SHEETS)**\n\n"
                identitas = format_identitas_user(call.from_user)

                for item in list_antrean:
                    waktu_mulai = item.get('waktu_upload', time.time())
                    durasi = round(time.time() - waktu_mulai, 2)
                    modul = "C3MR" if item.get('tipe') == 'C3MR' else "CR_CYC"

                    if item.get('tipe') == 'C3MR':
                        sukses, hasil = task_monitor_c3mr.injeksi_c3mr_ke_excel(item['path'], SPREADSHEET_ID)
                    else:
                        sukses, hasil = task_crcyc.injeksi_ke_excel(item['cr'], item['cyc'], item['jenis'], SPREADSHEET_ID)

                    if activity_logger:
                        activity_logger.catat_log(
                            user_id=id_user,
                            nama_user=identitas,
                            kategori_fitur="CORE_OPS",
                            modul_target=modul,
                            nama_file=item['nama'],
                            status="SUKSES" if sukses else "DITOLAK",
                            alasan_error="-" if sukses else hasil,
                            durasi_detik=durasi
                        )

                    if not sukses:
                        kirim_alert_admin(
                            f"🚨 **VALIDASI DITOLAK ({modul})**\n"
                            f"• **User:** {identitas}\n"
                            f"• **File:** `{item['nama']}`\n"
                            f"• **Alasan:** {hasil}"
                        )

                    hapus_file_lokal(item.get('path'))

                    nama_aman = str(item['nama']).replace('_', '-').replace('*', '').replace('`', '').replace('[', '').replace(']', '')
                    if sukses:
                        laporan_akhir += f"✅ File: `{nama_aman}`\n{hasil}\n\n"
                    else:
                        laporan_akhir += f"❌ File: `{nama_aman}`\n{hasil}\n\n"
                    time.sleep(1.0)

                try:
                    bot.send_message(id_user, laporan_akhir, parse_mode='Markdown')
                except Exception:
                    laporan_polos = laporan_akhir.replace('*', '').replace('`', '').replace('_', '')
                    bot.send_message(id_user, f"📄 (Laporan Teks Polos - Mode Aman)\n\n{laporan_polos}")
                
                del memori_sementara[id_user]
            return

        elif call.data in ['btl_crcyc', 'btl_batch']:
            if id_user in memori_sementara:
                for item in memori_sementara[id_user]:
                    hapus_file_lokal(item.get('path'))
                del memori_sementara[id_user]
            bot.edit_message_text("❌ **Proses injeksi dibatalkan.**", chat_id=id_user, message_id=call.message.message_id, parse_mode='Markdown')
            return
        
        elif call.data == 'cv_detail':
            bot.answer_callback_query(call.id, text="Mengirim 7 tahapan pemrosesan citra...")
            sesi = memori_cv.get(id_user)
            if not sesi:
                bot.send_message(id_user, "⚠️ File tahapan sudah dibersihkan otomatis. Silakan kirim ulang foto untuk demo.")
                return

            _, p_gray, p_enh, p_edge, p_crop, p_feat, p_cens, p_cls = sesi['files']
            tahapan = [
                (p_gray, "1. Color Space Conversion (BGR ke Grayscale)"),
                (p_enh, "2. Image Enhancement (Gaussian Blur + CLAHE)"),
                (p_edge, "3A. Edge Detection (Canny) & Kontur Batas"),
                (p_crop, "3B. Auto-Crop Latar Belakang Dokumen"),
                (p_feat, "4. Feature Extraction (ORB Keypoints & Vektor 22D)"),
                (p_cens, "5. Segmentation & Auto-Censoring Area Sensitif"),
                (p_cls, f"6 & 7. Classification ({sesi['label']}) & K-Means Clustering"),
            ]
            for path_img, ket in tahapan:
                if os.path.exists(path_img):
                    with open(path_img, 'rb') as f:
                        bot.send_photo(id_user, f, caption=ket)

            for path_img in sesi['files']:
                hapus_file_lokal(path_img)
            del memori_cv[id_user]
            return

        # AKSI: INJECT MASTER C3MR (Langsung ke Google Sheets)
        if perintah == 'inj_c3mr':
            sesi_c3mr = memori_c3mr.get(id_user, {})
            nama_file_c3mr = sesi_c3mr.get('nama_file', nama_file)
            path_location = sesi_c3mr.get('path', f"downloads/{id_user}_{nama_file_c3mr}")
            durasi = round(time.time() - sesi_c3mr.get('waktu_upload', time.time()), 2)
            identitas = format_identitas_user(call.from_user)

            if not os.path.exists(path_location):
                bot.send_message(id_user, "⚠️ File sesi sudah kedaluwarsa. Silakan upload ulang file C3MR.")
                return
            
            bot.edit_message_text(f"⏳ Sedang menginjeksi `{nama_file_c3mr}` ke Master Google Sheets...", chat_id=id_user, message_id=call.message.message_id)
            
            with excel_lock:
                sukses, hasil = task_monitor_c3mr.injeksi_c3mr_ke_excel(path_location, SPREADSHEET_ID)
                
                nama_aman = str(nama_file_c3mr).replace('_', '-').replace('*', '').replace('`', '').replace('[', '').replace(']', '')
                laporan_akhir = "🎯 **LAPORAN INJEKSI C3MR (GOOGLE SHEETS)**\n\n"
                if sukses:
                    laporan_akhir += f"✅ File: `{nama_aman}`\n{hasil}"
                else:
                    laporan_akhir += f"❌ File: `{nama_aman}`\n{hasil}"
                    
                try:
                    bot.send_message(id_user, laporan_akhir, parse_mode='Markdown')
                except Exception:
                    laporan_polos = laporan_akhir.replace('*', '').replace('`', '').replace('_', '')
                    bot.send_message(id_user, f"📄 (Laporan Teks Polos)\n\n{laporan_polos}")
                
                if activity_logger:
                    activity_logger.catat_log(
                        user_id=id_user,
                        nama_user=identitas,
                        kategori_fitur="CORE_OPS",
                        modul_target="C3MR",
                        nama_file=nama_file_c3mr,
                        status="SUKSES" if sukses else "DITOLAK",
                        alasan_error="-" if sukses else hasil,
                        durasi_detik=durasi
                    )
                if not sukses:
                    kirim_alert_admin(
                        f"🚨 **VALIDASI DITOLAK (C3MR)**\n"
                        f"• **User:** {identitas}\n"
                        f"• **File:** `{nama_file_c3mr}`\n"
                        f"• **Alasan:** {hasil}"
                    )

                hapus_file_lokal(path_location)
                if id_user in memori_c3mr:
                    del memori_c3mr[id_user]
            return
            
        elif call.data == 'btl_c3mr':
            if id_user in memori_c3mr:
                hapus_file_lokal(memori_c3mr[id_user].get('path'))
                del memori_c3mr[id_user]
            bot.edit_message_text("❌ **Proses injeksi C3MR dibatalkan.**", chat_id=id_user, message_id=call.message.message_id, parse_mode='Markdown')
            return

# AKSI: RANGKUMAN AI C3MR
        elif perintah == 'sum_c3mr':
            bot.answer_callback_query(call.id, text="AI sedang menganalisis C3MR...")
            sesi_c3mr = memori_c3mr.get(id_user)
            if not sesi_c3mr or not os.path.exists(sesi_c3mr.get('path', '')):
                bot.send_message(id_user, "⚠️ Sesi file C3MR sudah kedaluwarsa. Silakan upload ulang.")
                return

            nama_c3mr = sesi_c3mr['nama_file']
            pesan_proses = bot.send_message(id_user, f"🧠 Gemini sedang menyusun rangkuman eksekutif untuk `{nama_c3mr}`...", parse_mode='Markdown')
            waktu_mulai = time.time()

            hasil_rangkuman = ai.rangkum_laporan_c3mr(sesi_c3mr['path'])
            durasi = round(time.time() - waktu_mulai, 2)

            teks_balasan = f"📝 **RANGKUMAN EKSEKUTIF C3MR**\nFile: `{nama_c3mr}`\n\n{hasil_rangkuman}"
            markup_lanjut = types.InlineKeyboardMarkup()
            markup_lanjut.row(
                types.InlineKeyboardButton("💉 Lanjut Inject ke Master", callback_data="inj_c3mr"),
                types.InlineKeyboardButton("✅ Selesai (Hapus File)", callback_data="btl_c3mr")
            )
            try:
                bot.edit_message_text(teks_balasan, chat_id=id_user, message_id=pesan_proses.message_id, reply_markup=markup_lanjut, parse_mode='Markdown')
            except Exception:
                bot.edit_message_text(teks_balasan.replace('*', '').replace('`', '').replace('_', ''), chat_id=id_user, message_id=pesan_proses.message_id, reply_markup=markup_lanjut)

            if activity_logger:
                activity_logger.catat_log(
                    user_id=id_user,
                    nama_user=format_identitas_user(call.from_user),
                    kategori_fitur="AI_UTILITY",
                    modul_target="C3MR",
                    nama_file=nama_c3mr,
                    status="SUKSES" if not hasil_rangkuman.startswith("⚠️") else "GAGAL",
                    durasi_detik=durasi
                )
            return

        # AKSI: ANALISIS & RANGKUM CR/CYC
        elif perintah == 'val_crcyc':
            bot.answer_callback_query(call.id, text="AI sedang menganalisis CR/CYC...")
            antrean = memori_sementara.get(id_user)
            if not antrean:
                bot.send_message(id_user, "⚠️ Sesi file CR/CYC sudah kedaluwarsa. Silakan upload ulang.")
                return

            item_crcyc = antrean[0]
            nama_crcyc = item_crcyc['nama']
            pesan_proses = bot.send_message(id_user, f"🧠 Gemini sedang menganalisis performa CR & CYC untuk `{nama_crcyc}`...", parse_mode='Markdown')
            waktu_mulai = time.time()

            hasil_analisis = ai.rangkum_laporan_crcyc(item_crcyc['cr'], item_crcyc['cyc'], item_crcyc.get('jenis', ''))
            durasi = round(time.time() - waktu_mulai, 2)

            teks_balasan = f"🔍 **ANALISIS & RANGKUMAN CR/CYC**\nFile: `{nama_crcyc}`\n\n{hasil_analisis}"
            markup_lanjut = types.InlineKeyboardMarkup()
            markup_lanjut.row(
                types.InlineKeyboardButton("💉 Lanjut Inject ke Master", callback_data="inj_crcyc"),
                types.InlineKeyboardButton("✅ Selesai (Hapus File)", callback_data="btl_crcyc")
            )
            try:
                bot.edit_message_text(teks_balasan, chat_id=id_user, message_id=pesan_proses.message_id, reply_markup=markup_lanjut, parse_mode='Markdown')
            except Exception:
                bot.edit_message_text(teks_balasan.replace('*', '').replace('`', '').replace('_', ''), chat_id=id_user, message_id=pesan_proses.message_id, reply_markup=markup_lanjut)

            if activity_logger:
                activity_logger.catat_log(
                    user_id=id_user,
                    nama_user=format_identitas_user(call.from_user),
                    kategori_fitur="AI_UTILITY",
                    modul_target="CR_CYC",
                    nama_file=nama_crcyc,
                    status="SUKSES" if not hasil_analisis.startswith("⚠️") else "GAGAL",
                    durasi_detik=durasi
                )
            return

        # AKSI: RANGKUM & OCR DOKUMEN (.PDF / .DOCX)
        elif perintah in ['doc_sum', 'doc_ocr']:
            mode_aksi = 'ocr' if perintah == 'doc_ocr' else 'sum'
            label_aksi = "ekstraksi teks OCR" if mode_aksi == 'ocr' else "rangkuman eksekutif"
            bot.answer_callback_query(call.id, text=f"Memulai {label_aksi}...")

            sesi_doc = memori_dokumen.get(id_user)
            if not sesi_doc or not os.path.exists(sesi_doc.get('path', '')):
                bot.send_message(id_user, "⚠️ Sesi dokumen sudah kedaluwarsa (lebih dari 15 menit). Silakan upload ulang.")
                return

            nama_doc = sesi_doc['nama']
            pesan_proses = bot.send_message(id_user, f"🧠 Gemini sedang menjalankan {label_aksi} pada `{nama_doc}`...", parse_mode='Markdown')
            waktu_mulai = time.time()

            hasil_doc = ai.proses_dokumen_office(sesi_doc['path'], mode=mode_aksi)
            durasi = round(time.time() - waktu_mulai, 2)
            judul_header = "📑 **HASIL EKSTRAK TEKS OCR**" if mode_aksi == 'ocr' else "📝 **RANGKUMAN EKSEKUTIF DOKUMEN**"

            if len(hasil_doc) > 3500:
                nama_txt = f"downloads/hasil_{mode_aksi}_{id_user}.txt"
                with open(nama_txt, "w", encoding="utf-8") as f_txt:
                    f_txt.write(hasil_doc)

                bot.edit_message_text(
                    f"{judul_header}\nFile: `{nama_doc}`\n\nTeks hasil terlalu panjang untuk satu pesan chat ({len(hasil_doc)} karakter), berikut file `.txt` lengkapnya:",
                    chat_id=id_user,
                    message_id=pesan_proses.message_id,
                    parse_mode='Markdown'
                )
                with open(nama_txt, "rb") as f_kirim:
                    bot.send_document(id_user, f_kirim, caption=f"Cuplikan awal:\n{hasil_doc[:400]}...")
                    hapus_file_lokal(nama_txt)

            else:
                teks_balasan = f"{judul_header}\nFile: `{nama_doc}`\n\n{hasil_doc}"
                try:
                    bot.edit_message_text(teks_balasan, chat_id=id_user, message_id=pesan_proses.message_id, parse_mode='Markdown')
                except Exception:
                    bot.edit_message_text(teks_balasan.replace('*', '').replace('`', '').replace('_', ''), chat_id=id_user, message_id=pesan_proses.message_id)

            if activity_logger:
                activity_logger.catat_log(
                    user_id=id_user,
                    nama_user=format_identitas_user(call.from_user),
                    kategori_fitur="AI_UTILITY",
                    modul_target="PDF_DOCX",
                    nama_file=nama_doc,
                    status="SUKSES" if not hasil_doc.startswith("⚠️") else "GAGAL",
                    durasi_detik=durasi
                )

            hapus_file_lokal(sesi_doc.get('path'))
            memori_dokumen.pop(id_user, None)
            return

        elif perintah == 'doc_btl':
            if id_user in memori_dokumen:
                hapus_file_lokal(memori_dokumen[id_user].get('path'))
                del memori_dokumen[id_user]
            bot.edit_message_text("❌ **Pemrosesan dokumen dibatalkan.**", chat_id=id_user, message_id=call.message.message_id, parse_mode='Markdown')
            return

        # 3. AKSI: BATAL
        elif perintah == 'btl':
            bot.answer_callback_query(call.id, text="Dibatalkan")
            bot.edit_message_text(
                "❌ **Proses dibatalkan oleh pengguna.**", 
                chat_id=call.message.chat.id, 
                message_id=call.message.message_id,
                parse_mode='Markdown'
            )

    except Exception as e:
        bot.send_message(call.message.chat.id, f"⚠️ Terjadi kesalahan saat memproses tombol: {e}")

def worker_latar_belakang():
    tanggal_terakhir_kirim = None
    bulan_terakhir_reset = None
    wib = timezone(timedelta(hours=7))

    while True:
        try:
            sekarang = time.time()

            # 1. Bersihkan sesi menggantung lebih dari 15 menit (900 detik)
            with excel_lock:
                for uid in list(memori_sementara.keys()):
                    antrean = memori_sementara[uid]
                    if antrean and (sekarang - antrean[0].get('waktu_upload', sekarang) > 900):
                        for item in antrean:
                            hapus_file_lokal(item.get('path'))
                        del memori_sementara[uid]

                for uid in list(memori_c3mr.keys()):
                    sesi = memori_c3mr[uid]
                    if sekarang - sesi.get('waktu_upload', sekarang) > 900:
                        hapus_file_lokal(sesi.get('path'))
                        del memori_c3mr[uid]

                for uid in list(memori_cv.keys()):
                    sesi = memori_cv[uid]
                    if sekarang - sesi.get('waktu', sekarang) > 900:
                        for path_img in sesi.get('files', []):
                            hapus_file_lokal(path_img)
                        del memori_cv[uid]

                for uid in list(memori_dokumen.keys()):
                    sesi = memori_dokumen[uid]
                    if sekarang - sesi.get('waktu_upload', sekarang) > 900:
                        hapus_file_lokal(sesi.get('path'))
                        del memori_dokumen[uid]

            gc.collect()

            waktu_wib = datetime.now(wib)
            hari_ini_str = waktu_wib.strftime("%Y-%m-%d")
            bulan_ini_str = waktu_wib.strftime("%Y-%m")

            # 2A. Reset Log Bulanan setiap tanggal 1 pukul 00:05 - 00:10 WIB
            if (
                waktu_wib.day == 1
                and waktu_wib.hour == 0
                and 5 <= waktu_wib.minute < 10
                and bulan_terakhir_reset != bulan_ini_str
                and activity_logger
            ):
                if activity_logger.reset_log_bulanan():
                    bulan_terakhir_reset = bulan_ini_str
                    kirim_alert_admin(f"🧹 **AUTO-RESET LOG BULANAN**\nTab `LOG_AKTIVITAS` telah dibersihkan untuk siklus `{bulan_ini_str}`.")

            # 2B. Kirim dashboard otomatis setiap Senin pukul 08:00 - 08:05 WIB
            if (
                waktu_wib.weekday() == 0
                and waktu_wib.hour == 8
                and waktu_wib.minute < 5
                and tanggal_terakhir_kirim != hari_ini_str
                and activity_logger
            ):
                path_png, caption_rekap = activity_logger.buat_dashboard_png()
                markup = types.InlineKeyboardMarkup()
                markup.row(types.InlineKeyboardButton("🔗 Buka Looker Studio", url=LOOKER_STUDIO_URL))

                for admin_id in ADMIN_IDS:
                    try:
                        with open(path_png, 'rb') as img:
                            bot.send_photo(admin_id, img, caption=caption_rekap, reply_markup=markup, parse_mode='Markdown')
                    except Exception:
                        pass

                hapus_file_lokal(path_png)
                tanggal_terakhir_kirim = hari_ini_str

        except Exception as e:
            print(f"⚠️ Error pada background worker: {e}")

        time.sleep(20)

class HealthCheckHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.send_header("Content-type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(b"Bot SSG Suramadu Aktif!")

    def do_HEAD(self):
        # Wajib ada karena UptimeRobot versi gratis mengirim request HEAD secara default
        self.send_response(200)
        self.end_headers()

    def log_message(self, format, *args):
        # Bungkam log akses HTTP agar terminal tidak penuh spam ping
        return

def jalankan_http_server():
    port = int(os.getenv("PORT", 10000))
    server = HTTPServer(("0.0.0.0", port), HealthCheckHandler)
    print(f"🌐 Health-check HTTP berjalan di port {port}")
    server.serve_forever()

if __name__ == "__main__":
    print("🚀 Memulai Bot Telegram...")
    threading.Thread(target=worker_latar_belakang, daemon=True).start()
    threading.Thread(target=jalankan_http_server, daemon=True).start()

    while True:
        try:
            bot.infinity_polling(timeout=60, long_polling_timeout=60)
        except KeyboardInterrupt:
            print("\n🛑 Bot dihentikan secara manual oleh pengguna.")
            break
        except Exception as e:
            print(f"⚠️ Koneksi polling terputus ({e}), mencoba menyambung ulang dalam 5 detik...")
            time.sleep(5)
