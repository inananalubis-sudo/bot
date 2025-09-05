# bot.py
# ==========================================================
# BOT TELEGRAM BK SEKOLAH — FITUR LENGKAP
# ==========================================================
# Library: python-telegram-bot >= 20.x, pandas, openpyxl
# ==========================================================

import os
import json
import logging
from functools import wraps
from datetime import datetime, timedelta, time as dtime
import pytz
import pandas as pd

from telegram import (
    Update, ReplyKeyboardMarkup, KeyboardButton,
    InlineKeyboardMarkup, InlineKeyboardButton, InputFile
)
from telegram.ext import (
    ApplicationBuilder, CommandHandler, MessageHandler, CallbackQueryHandler,
    ConversationHandler, ContextTypes, filters
)

# ===============================
# KONFIGURASI & KONSTANTA
# ===============================
BOT_TOKEN = os.getenv("BOT_TOKEN", "8469161916:AAHQF2XJUikreGVPdKVUTYgivrfUmVPdhso")

# ADMIN_IDS bisa dari ENV "ADMIN_IDS" (dipisah koma) atau hardcode set
ENV_ADMINS = os.getenv("ADMIN_IDS", "").strip()
if ENV_ADMINS:
    ADMIN_IDS = {int(x) for x in ENV_ADMINS.split(",") if x.strip().isdigit()}
else:
    ADMIN_IDS = {7201355731}  # ganti sesuai chat_id admin kamu

WIB = pytz.timezone("Asia/Jakarta")
DAILY_BROADCAST_TIME = dtime(hour=14, minute=30, tzinfo=WIB)

BASE_DIR = os.path.join(os.getcwd(), "bot_data")
os.makedirs(BASE_DIR, exist_ok=True)

PATH_USERS     = os.path.join(BASE_DIR, "data_user.xlsx")
PATH_TANTANGAN = os.path.join(BASE_DIR, "tantangan.xlsx")
PATH_CHATLOG   = os.path.join(BASE_DIR, "riwayat_chat.xlsx")
PATH_DARURAT   = os.path.join(BASE_DIR, "darurat.xlsx")
PATH_JOURNALS  = os.path.join(BASE_DIR, "journals.xlsx")

# Status admin online/offline untuk konseling
ADMIN_ONLINE = False  # bisa di-toggle dengan /admin_on dan /admin_off (admin only)

# Kata kunci darurat (huruf kecil semua; periksa pakai 'in' di text.lower())
DARURAT_KW = ["bunuh diri", "pelecehan", "seks", "bullying"]

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)
logger = logging.getLogger("BKBot")

# ===============================
# UTIL: FILE & WAKTU
# ===============================
def now_wib() -> datetime:
    return datetime.now(WIB)

def ensure_excel(path: str, columns: list[str]) -> None:
    if not os.path.exists(path):
        pd.DataFrame(columns=columns).to_excel(path, index=False)

def load_df(path: str, columns: list[str]) -> pd.DataFrame:
    ensure_excel(path, columns)
    return pd.read_excel(path)

def save_df(df: pd.DataFrame, path: str) -> None:
    df.to_excel(path, index=False)

# Pastikan semua file ada
ensure_excel(PATH_USERS,     ["Chat_ID", "Nama_Lengkap", "Kelas", "Gender", "Tanggal_Registrasi"])
ensure_excel(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                              "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
ensure_excel(PATH_CHATLOG,   ["Waktu", "Nama", "Chat_ID", "ID_Admin", "Pesan"])
ensure_excel(PATH_DARURAT,   ["Waktu", "Chat_ID", "Nama", "Kata_Kunci", "Pesan"])
ensure_excel(PATH_JOURNALS,  ["Waktu", "Chat_ID", "Caption", "FilePath"])

# ===============================
# DECORATOR: ADMIN ONLY
# ===============================
def admin_only(func):
    @wraps(func)
    async def wrapper(update: Update, context: ContextTypes.DEFAULT_TYPE):
        uid = (update.effective_user.id if update.effective_user else None)
        if uid in ADMIN_IDS:
            return await func(update, context)
        await (update.effective_chat.send_message("❌ Maaf, perintah ini hanya untuk Admin."))
    return wrapper

# ===============================
# MENU UTAMA
# ===============================
MAIN_MENU = ReplyKeyboardMarkup(
    [
        [KeyboardButton("📝 Registrasi"), KeyboardButton("🏁 Tantangan Hari Ini")],
        [KeyboardButton("📓 Jurnal Harian"), KeyboardButton("🧑‍⚕️ Konseling Individu")],
        [KeyboardButton("ℹ️ Bantuan")]
    ],
    resize_keyboard=True
)

# ===============================
# /start
# ===============================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Halo! Selamat datang di Bot BK Sekolah.\n"
        "Silakan gunakan menu di bawah ini.",
        reply_markup=MAIN_MENU
    )

# ===============================
# REGISTRASI (Conversation)
# ===============================
ASK_NAME, ASK_GENDER, ASK_CLASS = range(3)

async def reg_entry(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Tulis *nama/inisial* kamu:", parse_mode="Markdown")
    return ASK_NAME

async def reg_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    name = (update.message.text or "").strip()
    if not name:
        await update.message.reply_text("Nama/inisial tidak boleh kosong. Coba lagi ya.")
        return ASK_NAME
    context.user_data["reg_name"] = name
    await update.message.reply_text(
        "Pilih/ketik *jenis kelamin* (L / P):",
        parse_mode="Markdown"
    )
    return ASK_GENDER

async def reg_gender(update: Update, context: ContextTypes.DEFAULT_TYPE):
    g = (update.message.text or "").strip().lower()
    if g in ["l", "laki-laki", "laki", "pria", "cowok"]:
        gender = "L"
    elif g in ["p", "perempuan", "wanita", "cewek"]:
        gender = "P"
    else:
        await update.message.reply_text("Input gender tidak valid. Ketik L atau P.")
        return ASK_GENDER
    context.user_data["reg_gender"] = gender
    await update.message.reply_text("Tulis *kelas* kamu (mis. X-1, XI-2, XII-IPA):", parse_mode="Markdown")
    return ASK_CLASS

async def reg_class(update: Update, context: ContextTypes.DEFAULT_TYPE):
    kelas = (update.message.text or "").strip()
    name  = context.user_data.get("reg_name")
    gender= context.user_data.get("reg_gender")
    if not (name and gender and kelas):
        await update.message.reply_text("❌ Gagal: semua data (nama, gender, kelas) wajib diisi.")
        return ConversationHandler.END

    uid = update.effective_user.id
    df = load_df(PATH_USERS, ["Chat_ID", "Nama_Lengkap", "Kelas", "Gender", "Tanggal_Registrasi"])
    # simpan atau update
    newrow = {
        "Chat_ID": uid,
        "Nama_Lengkap": name,
        "Kelas": kelas,
        "Gender": gender,
        "Tanggal_Registrasi": now_wib().strftime("%Y-%m-%d %H:%M:%S")
    }
    # Hapus baris lama jika ada (biar update)
    df = df[df["Chat_ID"] != uid]
    df = pd.concat([df, pd.DataFrame([newrow])], ignore_index=True)
    save_df(df, PATH_USERS)

    await update.message.reply_text("✅ Terima kasih telah melakukan registrasi!", reply_markup=MAIN_MENU)
    return ConversationHandler.END

async def reg_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Registrasi dibatalkan.", reply_markup=MAIN_MENU)
    return ConversationHandler.END

# ===============================
# TANTANGAN: TOOLS
# ===============================
def get_user_last_day(user_df: pd.DataFrame) -> int:
    if user_df.empty:
        return 0
    return int(user_df["HariKe"].max())

def base_daily_challenge_text(day_number: int) -> str:
    # Kamu bisa kustomisasi tantangan berdasarkan hari
    templates = [
        "Tersenyum dan ucapkan terima kasih kepada 3 orang hari ini.",
        "Tolong 1 teman yang membutuhkan bantuan kecil.",
        "Tulis 3 hal yang kamu syukuri hari ini.",
        "Luangkan 10 menit untuk membaca buku.",
        "Rapikan meja belajarmu selama 5 menit."
    ]
    return templates[(day_number - 1) % len(templates)]

async def create_challenge_for_user(context: ContextTypes.DEFAULT_TYPE, chat_id: int, custom_text: str | None):
    """
    Membuat record tantangan untuk user:
    - HariKe = last + 1
    - Jika kemarin 'belum', maka tantangan didouble (salin tantangan kemarin + tandai), tanpa menambah penalti di sini
      (penalti terjadi saat user menekan ❌).
    """
    tdf = load_df(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                                   "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
    user_rows = tdf[tdf["Chat_ID"] == chat_id].sort_values(["HariKe", "Tanggal"])

    today = now_wib().date()
    batas = (now_wib() + timedelta(hours=24)).strftime("%Y-%m-%d %H:%M:%S")
    last_day = get_user_last_day(user_rows)
    next_day = last_day + 1

    # Tentukan teks tantangan
    if custom_text:
        tantangan_text = custom_text
        double_flag = False
    else:
        tantangan_text = base_daily_challenge_text(next_day)
        double_flag = False

    # Jika terakhir status 'belum' dan bukan hari yang sama → double
    if not user_rows.empty:
        last = user_rows.iloc[-1]
        last_date = pd.to_datetime(last["Tanggal"]).date()
        if last["Status"] != "selesai" and last_date < today:
            tantangan_text = f"DOUBLE dari hari sebelumnya: {last['Tantangan']}"
            double_flag = True

    new = pd.DataFrame([{
        "Tanggal": today.strftime("%Y-%m-%d"),
        "HariKe": next_day,
        "Chat_ID": chat_id,
        "Tantangan": tantangan_text,
        "Status": "baru",
        "Poin": 0,
        "Feedback": "",
        "Batas_Waktu": batas,
        "Bukti_File": "",
        "Double_From_Previous": "ya" if double_flag else "tidak"
    }])
    tdf = pd.concat([tdf, new], ignore_index=True)
    save_df(tdf, PATH_TANTANGAN)

    # Kirim ke user + tombol
    keyboard = InlineKeyboardMarkup([
        [InlineKeyboardButton("✅ Sudah Menyelesaikan", callback_data="tantangan_sudah")],
        [InlineKeyboardButton("❌ Belum Menyelesaikan",  callback_data="tantangan_belum")]
    ])
    try:
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"🏁 Tantangan Hari ke-{next_day}\n\n{tantangan_text}\n\nBatas waktu: {batas}",
            reply_markup=keyboard
        )
    except Exception as e:
        logger.error(f"Gagal kirim tantangan ke {chat_id}: {e}")

# ===============================
# TANTANGAN: BROADCAST (Auto & Manual)
# ===============================
async def daily_broadcast_job(context: ContextTypes.DEFAULT_TYPE):
    """Dijalankan otomatis tiap hari 14:30 WIB oleh JobQueue PTB."""
    users = load_df(PATH_USERS, ["Chat_ID", "Nama_Lengkap", "Kelas", "Gender", "Tanggal_Registrasi"])
    if users.empty:
        return
    for _, row in users.iterrows():
        await create_challenge_for_user(context, int(row["Chat_ID"]), custom_text=None)

@admin_only
async def tantangan_broadcast_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Admin broadcast tantangan manual: /tantangan_broadcast <isi tantangan>"""
    if not context.args:
        await update.message.reply_text("Gunakan: /tantangan_broadcast <isi tantangan>")
        return
    tantangan_text = " ".join(context.args)
    users = load_df(PATH_USERS, ["Chat_ID", "Nama_Lengkap", "Kelas", "Gender", "Tanggal_Registrasi"])
    if users.empty:
        await update.message.reply_text("Belum ada user terdaftar.")
        return
    for _, row in users.iterrows():
        await create_challenge_for_user(context, int(row["Chat_ID"]), custom_text=tantangan_text)
    await update.message.reply_text("✅ Tantangan manual berhasil dikirim ke semua user.")

# ===============================
# TANTANGAN: MENU & FLOW
# ===============================
async def tantangan_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    tdf = load_df(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                                   "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
    user_rows = tdf[tdf["Chat_ID"] == uid]
    if user_rows.empty:
        await update.message.reply_text("Belum ada tantangan untuk kamu. Tunggu broadcast harian ya.")
        return

    last = user_rows.sort_values(["HariKe", "Tanggal"]).iloc[-1]
    text = (
        f"🏁 Tantangan Hari ke-{int(last['HariKe'])} ({last['Tanggal']})\n\n"
        f"{last['Tantangan']}\n\n"
        f"Status: {last['Status']} | Batas: {last['Batas_Waktu']}"
    )
    keyboard = InlineKeyboardMarkup([
        [InlineKeyboardButton("✅ Sudah Menyelesaikan", callback_data="tantangan_sudah")],
        [InlineKeyboardButton("❌ Belum Menyelesaikan",  callback_data="tantangan_belum")]
    ])
    await update.message.reply_text(text, reply_markup=keyboard)

async def tantangan_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    uid = query.from_user.id

    tdf = load_df(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                                   "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
    mask = tdf["Chat_ID"] == uid
    if not mask.any():
        await query.edit_message_text("Tidak ditemukan tantangan aktif.")
        return

    idx = tdf[mask].index.max()  # record terakhir user
    if query.data == "tantangan_sudah":
        context.user_data["awaiting_proof"] = True
        await query.edit_message_text("📷 Silakan kirim *foto bukti* penyelesaian tantangan hari ini.", parse_mode="Markdown")

    elif query.data == "tantangan_belum":
        tdf.loc[idx, "Status"] = "belum"
        tdf.loc[idx, "Poin"] = max(0, int(tdf.loc[idx, "Poin"]) - 10)
        save_df(tdf, PATH_TANTANGAN)
        await query.edit_message_text(
            "❌ Kamu memilih belum menyelesaikan.\n"
            "ℹ️ Tantangan akan *didouble* ke hari berikutnya dan poin -10."
        )
        await query.message.reply_text("Sekarang, berikan *feedback* singkat tentang tantangan hari ini:", parse_mode="Markdown")
        context.user_data["awaiting_feedback"] = True

async def bukti_photo_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get("awaiting_proof"):
        return
    uid = update.effective_user.id
    photo = update.message.photo[-1]
    file = await photo.get_file()

    user_dir = os.path.join(BASE_DIR, "proofs", str(uid))
    os.makedirs(user_dir, exist_ok=True)
    fname = f"proof_{now_wib().strftime('%Y%m%d_%H%M%S')}.jpg"
    fpath = os.path.join(user_dir, fname)
    await file.download_to_drive(fpath)

    tdf = load_df(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                                   "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
    mask = tdf["Chat_ID"] == uid
    if mask.any():
        idx = tdf[mask].index.max()
        tdf.loc[idx, "Bukti_File"] = fpath
        tdf.loc[idx, "Status"] = "selesai"
        tdf.loc[idx, "Poin"] = int(tdf.loc[idx, "Poin"]) + 10
        save_df(tdf, PATH_TANTANGAN)

    await update.message.reply_text(
        "🎉 Selamat, kamu berhasil menyelesaikan tantangan hari ini!\n"
        "Ibu bangga pada kamu. Semangat untuk tantangan selanjutnya. (+10 poin)"
    )
    await update.message.reply_text("Sekarang, berikan *feedback* singkat tentang tantangan hari ini:", parse_mode="Markdown")
    context.user_data["awaiting_proof"] = False
    context.user_data["awaiting_feedback"] = True

async def feedback_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get("awaiting_feedback"):
        return
    uid = update.effective_user.id
    feedback = (update.message.text or "").strip()

    tdf = load_df(PATH_TANTANGAN, ["Tanggal", "HariKe", "Chat_ID", "Tantangan", "Status", "Poin",
                                   "Feedback", "Batas_Waktu", "Bukti_File", "Double_From_Previous"])
    mask = tdf["Chat_ID"] == uid
    if mask.any():
        idx = tdf[mask].index.max()
        tdf.loc[idx, "Feedback"] = feedback
        save_df(tdf, PATH_TANTANGAN)

    await update.message.reply_text("🙏 Terima kasih atas feedback kamu.", reply_markup=MAIN_MENU)
    context.user_data["awaiting_feedback"] = False

# ===============================
# BROADCAST UMUM & KIRIM KE USER
# ===============================
@admin_only
async def broadcast_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """ /broadcast <pesan> """
    if not context.args:
        await update.message.reply_text("Gunakan: /broadcast <pesan>")
        return
    pesan = " ".join(context.args)
    users = load_df(PATH_USERS, ["Chat_ID", "Nama_Lengkap", "Kelas", "Gender", "Tanggal_Registrasi"])
    if users.empty:
        await update.message.reply_text("Belum ada user terdaftar.")
        return
    fail = 0
    for _, row in users.iterrows():
        try:
            await context.bot.send_message(chat_id=int(row["Chat_ID"]), text=pesan)
        except Exception as e:
            fail += 1
            logger.error(f"Gagal kirim ke {row['Chat_ID']}: {e}")
    await update.message.reply_text(f"✅ Broadcast selesai. Gagal: {fail}")

@admin_only
async def kirim_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """ /kirim <chat_id> <pesan> """
    if len(context.args) < 2:
        await update.message.reply_text("Gunakan: /kirim <chat_id> <pesan>")
        return
    try:
        target = int(context.args[0])
    except ValueError:
        await update.message.reply_text("chat_id harus angka.")
        return
    pesan = " ".join(context.args[1:])
    try:
        await context.bot.send_message(chat_id=target, text=pesan)
        await update.message.reply_text("✅ Pesan terkirim.")
    except Exception as e:
        await update.message.reply_text(f"❌ Gagal: {e}")

# ===============================
# DARURAT: DETEKSI & RESPON
# ===============================
async def darurat_watch(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Pantau teks user untuk kata kunci darurat."""
    if not update.message or not update.message.text:
        return
    text_low = update.message.text.lower()

    if any(kw in text_low for kw in DARURAT_KW):
        uid = update.effective_user.id
        name = update.effective_user.full_name

        # Log ke darurat.xlsx
        ddf = load_df(PATH_DARURAT, ["Waktu", "Chat_ID", "Nama", "Kata_Kunci", "Pesan"])
        hit_kw = ",".join([kw for kw in DARURAT_KW if kw in text_low])
        new = pd.DataFrame([{
            "Waktu": now_wib().strftime("%Y-%m-%d %H:%M:%S"),
            "Chat_ID": uid,
            "Nama": name,
            "Kata_Kunci": hit_kw,
            "Pesan": update.message.text
        }])
        ddf = pd.concat([ddf, new], ignore_index=True)
        save_df(ddf, PATH_DARURAT)

        # Balas ke user (panduan singkat)
        await update.message.reply_text(
            "🚨 Sepertinya kamu sedang menghadapi situasi darurat. "
            "Kamu *tidak sendirian*. Segera hubungi orang dewasa tepercaya.\n\n"
            "Jika butuh bantuan cepat:\n"
            "- Hubungi layanan darurat setempat (mis. 112/119)\n"
            "- Hubungi Guru BK / Wali Kelas\n"
            "- Jika aman, ceritakan lebih lanjut agar kami dapat membantu.\n\n"
            "Admin telah menerima notifikasi dan akan segera menghubungi kamu."
        )

        # Notifikasi admin
        for adm in ADMIN_IDS:
            try:
                await context.bot.send_message(
                    chat_id=adm,
                    text=(f"🚨 DARURAT dari {name} (ID: {uid})\n"
                          f"Kata kunci: {hit_kw}\n"
                          f"Pesan: {update.message.text}")
                )
            except Exception as e:
                logger.error(f"Gagal kirim notifikasi darurat ke {adm}: {e}")

# ===============================
# JURNAL HARIAN
# ===============================
async def jurnal_entry(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Kirim *foto + caption* untuk jurnal harian kamu.", parse_mode="Markdown")

async def jurnal_photo_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message or not update.message.photo:
        return
    uid = update.effective_user.id
    caption = (update.message.caption or "").strip()

    photo = update.message.photo[-1]
    file = await photo.get_file()
    user_dir = os.path.join(BASE_DIR, "journals", str(uid))
    os.makedirs(user_dir, exist_ok=True)
    fname = f"journal_{now_wib().strftime('%Y%m%d_%H%M%S')}.jpg"
    fpath = os.path.join(user_dir, fname)
    await file.download_to_drive(fpath)

    jdf = load_df(PATH_JOURNALS, ["Waktu", "Chat_ID", "Caption", "FilePath"])
    new = pd.DataFrame([{
        "Waktu": now_wib().strftime("%Y-%m-%d %H:%M:%S"),
        "Chat_ID": uid,
        "Caption": caption,
        "FilePath": fpath
    }])
    jdf = pd.concat([jdf, new], ignore_index=True)
    save_df(jdf, PATH_JOURNALS)

    await update.message.reply_text("📝 Jurnal harianmu tersimpan. Terima kasih!")

# ===============================
# KONSELING INDIVIDU
# ===============================
async def konseling_entry(update: Update, context: ContextTypes.DEFAULT_TYPE):
    global ADMIN_ONLINE
    header = (
        "🔒 *Sesi Konseling Bersifat Sangat Rahasia*\n\n"
        "Jam layanan: *Senin–Sabtu, 14.30–22.00 WIB*.\n"
    )
    if ADMIN_ONLINE:
        status = "🟢 Admin saat ini *online*. Silakan sampaikan keluhan/pertanyaan kamu."
    else:
        status = ("🟡 Admin saat ini *tidak online*. "
                  "Pesan kamu akan dibalas segera setelah admin online. Mohon bersabar ya.")
    await update.message.reply_text(header + status, parse_mode="Markdown")

async def konseling_logger(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Log semua chat teks user ke riwayat_chat.xlsx (sebagai percakapan konseling ringan)."""
    if not update.message or not update.message.text:
        return
    uid = update.effective_user.id
    name = update.effective_user.full_name
    cdf = load_df(PATH_CHATLOG, ["Waktu", "Nama", "Chat_ID", "ID_Admin", "Pesan"])
    new = pd.DataFrame([{
        "Waktu": now_wib().strftime("%Y-%m-%d %H:%M:%S"),
        "Nama": name,
        "Chat_ID": uid,
        "ID_Admin": "",
        "Pesan": update.message.text
    }])
    cdf = pd.concat([cdf, new], ignore_index=True)
    save_df(cdf, PATH_CHATLOG)

# Admin toggle online/offline
@admin_only
async def admin_on(update: Update, context: ContextTypes.DEFAULT_TYPE):
    global ADMIN_ONLINE
    ADMIN_ONLINE = True
    await update.message.reply_text("✅ Status admin: ONLINE")

@admin_only
async def admin_off(update: Update, context: ContextTypes.DEFAULT_TYPE):
    global ADMIN_ONLINE
    ADMIN_ONLINE = False
    await update.message.reply_text("✅ Status admin: OFFLINE")

# ===============================
# BANTUAN
# ===============================
async def bantuan(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Menu:\n"
        "• 📝 Registrasi — daftar/ubah data\n"
        "• 🏁 Tantangan Hari Ini — cek tantangan aktif dan kirim bukti/feedback\n"
        "• 📓 Jurnal Harian — kirim foto + caption\n"
        "• 🧑‍⚕️ Konseling Individu — chat rahasia dengan BK\n\n"
        "Perintah Admin:\n"
        "/broadcast <pesan>\n"
        "/tantangan_broadcast <isi tantangan>\n"
        "/kirim <chat_id> <pesan>\n"
        "/admin_on, /admin_off"
    )

# ===============================
# MAIN (PTB v20 JobQueue untuk scheduler harian)
# ===============================
def main():
    app = ApplicationBuilder().token(BOT_TOKEN).build()

    # /start
    app.add_handler(CommandHandler("start", start))

    # Registrasi (Conversation)
    reg_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^📝 Registrasi$"), reg_entry)],
        states={
            ASK_NAME:   [MessageHandler(filters.TEXT & ~filters.COMMAND, reg_name)],
            ASK_GENDER: [MessageHandler(filters.TEXT & ~filters.COMMAND, reg_gender)],
            ASK_CLASS:  [MessageHandler(filters.TEXT & ~filters.COMMAND, reg_class)],
        },
        fallbacks=[CommandHandler("batal", reg_cancel)],
        name="registrasi_conv",
        persistent=False
    )
    app.add_handler(reg_conv)

    # Tantangan menu + flow
    app.add_handler(MessageHandler(filters.Regex("^🏁 Tantangan Hari Ini$"), tantangan_menu))
    app.add_handler(CallbackQueryHandler(tantangan_callback, pattern="^tantangan_"))
    app.add_handler(MessageHandler(filters.PHOTO, bukti_photo_handler))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, feedback_handler))

    # Jurnal
    app.add_handler(MessageHandler(filters.Regex("^📓 Jurnal Harian$"), jurnal_entry))
    app.add_handler(MessageHandler(filters.PHOTO, jurnal_photo_handler))

    # Konseling
    app.add_handler(MessageHandler(filters.Regex("^🧑‍⚕️ Konseling Individu$"), konseling_entry))
    # Logger ringan untuk semua teks (setelah darurat & command diproses)
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, konseling_logger))

    # Darurat watcher — taruh lebih awal agar selalu kepanggil untuk teks
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, darurat_watch))

    # Bantuan
    app.add_handler(MessageHandler(filters.Regex("^ℹ️ Bantuan$"), bantuan))

    # Admin commands
    app.add_handler(CommandHandler("broadcast", broadcast_cmd))
    app.add_handler(CommandHandler("tantangan_broadcast", tantangan_broadcast_cmd))
    app.add_handler(CommandHandler("kirim", kirim_cmd))
    app.add_handler(CommandHandler("admin_on", admin_on))
    app.add_handler(CommandHandler("admin_off", admin_off))

    # Scheduler harian (14:30 WIB)
    app.job_queue.run_daily(daily_broadcast_job, time=DAILY_BROADCAST_TIME)

    logger.info("BK Bot berjalan. Menunggu update…")
    app.run_polling()

if __name__ == "__main__":
    main()
