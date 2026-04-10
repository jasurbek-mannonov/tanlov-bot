import logging
import sqlite3
import os
from datetime import datetime, date
from telegram import (
    Update, ReplyKeyboardMarkup, KeyboardButton,
    InlineKeyboardMarkup, InlineKeyboardButton, ReplyKeyboardRemove
)
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, ConversationHandler, filters
)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==================== SOZLAMALAR ====================
BOT_TOKEN = "8728072108:AAFHqG0rSq-Sl5auPqGmiE3HerasqJqEfeo"          # @BotFather dan olingan token
CHANNEL_ID = "@ar_roziy_markazi"               # Kanal username (@bilan)
ADMIN_IDS = [8331276452]                    # Admin Telegram ID raqamlari
DB_FILE = "registrations.db"
# ====================================================

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Holatlar
ISM, YOSH, TELEFON = range(3)


# ==================== DATABASE ====================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            telegram_id INTEGER UNIQUE,
            username TEXT,
            full_name TEXT,
            age INTEGER,
            phone TEXT,
            registered_at TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    # Default sozlamalar
    c.execute("INSERT OR IGNORE INTO settings VALUES ('start_date', ?)", (str(date.today()),))
    c.execute("INSERT OR IGNORE INTO settings VALUES ('end_date', '2099-12-31')")
    conn.commit()
    conn.close()


def get_setting(key):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT value FROM settings WHERE key=?", (key,))
    row = c.fetchone()
    conn.close()
    return row[0] if row else None


def set_setting(key, value):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO settings VALUES (?,?)", (key, value))
    conn.commit()
    conn.close()


def save_user(telegram_id, username, full_name, age, phone):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    try:
        c.execute("""
            INSERT INTO users (telegram_id, username, full_name, age, phone, registered_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (telegram_id, username or "", full_name, age, phone, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False
    finally:
        conn.close()


def is_registered(telegram_id):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT id FROM users WHERE telegram_id=?", (telegram_id,))
    row = c.fetchone()
    conn.close()
    return row is not None


def get_all_users():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT * FROM users ORDER BY registered_at")
    rows = c.fetchall()
    conn.close()
    return rows


def get_stats():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM users")
    total = c.fetchone()[0]
    c.execute("SELECT COUNT(*) FROM users WHERE DATE(registered_at) = DATE('now')")
    today = c.fetchone()[0]
    conn.close()
    return total, today


def registration_is_open():
    try:
        start = datetime.strptime(get_setting("start_date"), "%Y-%m-%d").date()
        end = datetime.strptime(get_setting("end_date"), "%Y-%m-%d").date()
        today = date.today()
        return start <= today <= end
    except Exception:
        return True


# ==================== EXCEL YARATISH ====================
def create_excel(users):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ro'yxat"

    # Sarlavha
    ws.merge_cells("A1:G1")
    title_cell = ws["A1"]
    title_cell.value = "📚 Kitobxonlik Tanlov Ishtirokchilari"
    title_cell.font = Font(bold=True, size=14, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="1F4E79")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35

    # Sana diapazoni
    ws.merge_cells("A2:G2")
    date_cell = ws["A2"]
    date_cell.value = f"Muddat: {get_setting('start_date')} dan {get_setting('end_date')} gacha  |  Chiqarilgan: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    date_cell.font = Font(italic=True, size=10, color="595959")
    date_cell.alignment = Alignment(horizontal="center")
    date_cell.fill = PatternFill("solid", fgColor="D6E4F0")

    # Ustun sarlavhalari
    headers = ["№", "Telegram ID", "Username", "Ism-Familiya", "Yosh", "Telefon", "Ro'yxatdan O'tgan Sana"]
    header_colors = ["2E75B6", "2E75B6", "2E75B6", "2E75B6", "2E75B6", "2E75B6", "2E75B6"]

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, (h, color) in enumerate(zip(headers, header_colors), 1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = PatternFill("solid", fgColor=color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[3].height = 25

    # Ma'lumotlar
    for i, user in enumerate(users, 1):
        row = i + 3
        fill_color = "EBF3FB" if i % 2 == 0 else "FFFFFF"
        values = [i, user[1], f"@{user[2]}" if user[2] else "—", user[3], user[4], user[5], user[6]]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.fill = PatternFill("solid", fgColor=fill_color)
            cell.alignment = Alignment(horizontal="center" if col != 4 else "left", vertical="center")
            cell.border = border
        ws.row_dimensions[row].height = 20

    # Ustun kengliklari
    col_widths = [5, 14, 18, 28, 7, 16, 22]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # Jami qator
    total_row = len(users) + 4
    ws.merge_cells(f"A{total_row}:C{total_row}")
    total_cell = ws[f"A{total_row}"]
    total_cell.value = f"✅ Jami ishtirokchilar: {len(users)} nafar"
    total_cell.font = Font(bold=True, size=11, color="FFFFFF")
    total_cell.fill = PatternFill("solid", fgColor="1F4E79")
    total_cell.alignment = Alignment(horizontal="center")

    path = "/tmp/ishtirokchilar.xlsx"
    wb.save(path)
    return path


# ==================== YORDAMCHI FUNKSIYALAR ====================
async def check_channel_member(bot, user_id):
    try:
        member = await bot.get_chat_member(CHANNEL_ID, user_id)
        return member.status in ("member", "administrator", "creator")
    except Exception:
        return False


def is_admin(user_id):
    return user_id in ADMIN_IDS


def main_keyboard():
    return InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ A'zo bo'ldim", callback_data="check_member")
    ]])


def channel_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📢 Kanalga o'tish", url=f"https://t.me/{CHANNEL_ID.lstrip('@')}")],
        [InlineKeyboardButton("✅ A'zo bo'ldim", callback_data="check_member")]
    ])


# ==================== HANDLERLAR ====================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    context.user_data.clear()

    if is_registered(user.id):
        await update.message.reply_text(
            "✅ Siz allaqachon ro'yxatdan o'tgansiz!\n"
            "Tanlovda omad tilaymiz! 📚"
        )
        return ConversationHandler.END

    if not registration_is_open():
        end_date = get_setting("end_date")
        start_date = get_setting("start_date")
        today = date.today().strftime("%Y-%m-%d")
        if today < start_date:
            await update.message.reply_text(
                f"⏳ Ro'yxatdan o'tish hali boshlanmagan.\n"
                f"📅 Boshlanish sanasi: <b>{start_date}</b>",
                parse_mode="HTML"
            )
        else:
            await update.message.reply_text(
                f"🔒 Ro'yxatdan o'tish muddati tugadi.\n"
                f"📅 Tugash sanasi: <b>{end_date}</b>",
                parse_mode="HTML"
            )
        return ConversationHandler.END

    await update.message.reply_text(
        f"👋 Assalomu alaykum, <b>{user.first_name}</b>!\n\n"
        "📚 <b>Kitobxonlik tanloviga xush kelibsiz! Ushbu tanlov 'Ey qizim' va 'Sohilsiz dengiz' kitoblari bo'yicha o'tkazilmoqda!</b>\n\n"
        "Ro'yxatdan o'tish uchun bir necha savolga javob bering.\n\n"
        "📝 Ism-familiyangizni kiriting:\n"
        "<i>(Masalan: Aliyeva Guli)</i>",
        parse_mode="HTML"
    )
    return ISM


async def get_ism(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    if len(text) < 7 or len(text) > 60:
        await update.message.reply_text("❌ Iltimos, to'g'ri ism-familiya kiriting (7-60 belgi).")
        return ISM
    context.user_data["full_name"] = text
    await update.message.reply_text(
        f"✅ Qabul qilindi!\n\n"
        f"🎂 <b>{text}</b>, yoshingizni kiriting:\n"
        "<i>(Masalan: 15)</i>",
        parse_mode="HTML"
    )
    return YOSH


async def get_yosh(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        yosh = int(update.message.text.strip())
        if yosh < 5 or yosh > 100:
            raise ValueError
    except ValueError:
        await update.message.reply_text("❌ Iltimos, to'g'ri yosh kiriting (5-100 orasida).")
        return YOSH

    context.user_data["age"] = yosh
    phone_btn = ReplyKeyboardMarkup(
        [[KeyboardButton("📱 Raqamni yuborish", request_contact=True)]],
        resize_keyboard=True, one_time_keyboard=True
    )
    await update.message.reply_text(
        "✅ Qabul qilindi!\n\n"
        "📱 Telefon raqamingizni yuboring:\n"
        "<i>Quyidagi tugmani bosing yoki qo'lda kiriting (+998XXXXXXXXX)</i>",
        reply_markup=phone_btn,
        parse_mode="HTML"
    )
    return TELEFON


async def get_telefon(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.contact:
        phone = update.message.contact.phone_number
        if not phone.startswith("+"):
            phone = "+" + phone
    else:
        phone = update.message.text.strip()
        if not (phone.startswith("+") and len(phone) >= 9):
            await update.message.reply_text(
                "❌ Noto'g'ri format! Iltimos, raqamni +998XXXXXXXXX formatida kiriting.",
                reply_markup=ReplyKeyboardRemove()
            )
            return TELEFON

    context.user_data["phone"] = phone
    user = update.effective_user

    await update.message.reply_text(
        "✅ Barcha ma'lumotlar qabul qilindi!\n\n"
        f"👤 <b>Ism-Familiya:</b> {context.user_data['full_name']}\n"
        f"🎂 <b>Yosh:</b> {context.user_data['age']}\n"
        f"📱 <b>Telefon:</b> {phone}\n\n"
        "━━━━━━━━━━━━━━━━━━━━\n"
        "📢 Ro'yxatdan o'tishni yakunlash uchun\n"
        f"<b>kanalimizga a'zo bo'ling:</b>\n\n"
        f"👉 {CHANNEL_ID}\n\n"
        "A'zo bo'lgandan so'ng quyidagi tugmani bosing 👇",
        reply_markup=channel_keyboard(),
        parse_mode="HTML"
    )
    return ConversationHandler.END


async def check_member_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    user = query.from_user

    if is_registered(user.id):
        await query.edit_message_text("✅ Siz allaqachon ro'yxatdan o'tgansiz! Omad tilaymiz! 📚")
        return

    if not context.user_data.get("full_name"):
        await query.edit_message_text("⚠️ Iltimos, /start ni bosib ro'yxatdan o'tishni boshlang.")
        return

    is_member = await check_channel_member(context.bot, user.id)

    if is_member:
        saved = save_user(
            user.id,
            user.username,
            context.user_data["full_name"],
            context.user_data["age"],
            context.user_data["phone"]
        )
        if saved:
            await query.edit_message_text(
                "🎉 <b>Ro'yxatdan o'tish muvaffaqiyatli yakunlandi!</b>\n\n"
                f"👤 <b>{context.user_data['full_name']}</b>, sizni tanlovda ko'rishdan xursandmiz!\n\n"
                "📚 Kitoblarni mehr bilan o'qing va g'alaba qozoning!\n"
                f"🔔 Yangiliklar uchun {CHANNEL_ID} kanalini kuzatishda davom eting!",
                parse_mode="HTML"
            )
            # Adminga xabar
            for admin_id in ADMIN_IDS:
                try:
                    await context.bot.send_message(
                        admin_id,
                        f"🆕 <b>Yangi ishtirokchi!</b>\n\n"
                        f"👤 {context.user_data['full_name']}\n"
                        f"🎂 {context.user_data['age']} yosh\n"
                        f"📱 {context.user_data['phone']}\n"
                        f"🔗 @{user.username or 'username yo`q'}\n"
                        f"📊 Jami: {get_stats()[0]} nafar",
                        parse_mode="HTML"
                    )
                except Exception:
                    pass
        else:
            await query.edit_message_text("✅ Siz allaqachon ro'yxatdan o'tgansiz! Omad tilaymiz! 📚")
    else:
        await query.edit_message_text(
            "❌ <b>Siz kanalga a'zo bo'lmaganligingiz uchun tanlovda ishtirok etolmaysiz!</b>\n\n"
            f"Iltimos, avval {CHANNEL_ID} kanalga a'zo bo'ling va qayta urinib ko'ring.\n\n"
            "👇 Qayta urinish uchun /start ni bosing.",
            reply_markup=channel_keyboard(),
            parse_mode="HTML"
        )


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "❌ Ro'yxatdan o'tish bekor qilindi.\nQayta boshlash uchun /start ni bosing.",
        reply_markup=ReplyKeyboardRemove()
    )
    return ConversationHandler.END


# ==================== ADMIN BUYRUQLARI ====================
async def yukla(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("⛔ Bu buyruq faqat adminlar uchun!")
        return

    users = get_all_users()
    if not users:
        await update.message.reply_text("📭 Hali hech kim ro'yxatdan o'tmagan.")
        return

    msg = await update.message.reply_text("⏳ Excel fayl tayyorlanmoqda...")
    path = create_excel(users)

    total, today_count = get_stats()
    await context.bot.send_document(
        update.effective_chat.id,
        document=open(path, "rb"),
        filename=f"ishtirokchilar_{date.today()}.xlsx",
        caption=(
            f"📊 <b>Kitobxonlik Tanlov Ro'yxati</b>\n\n"
            f"👥 Jami: <b>{total}</b> nafar\n"
            f"📅 Bugun: <b>{today_count}</b> nafar\n"
            f"🗓 Muddat: {get_setting('start_date')} → {get_setting('end_date')}"
        ),
        parse_mode="HTML"
    )
    await msg.delete()
    os.remove(path)


async def stat(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("⛔ Bu buyruq faqat adminlar uchun!")
        return

    total, today_count = get_stats()
    start_date = get_setting("start_date")
    end_date = get_setting("end_date")
    status = "🟢 Ochiq" if registration_is_open() else "🔴 Yopiq"

    await update.message.reply_text(
        f"📊 <b>Tanlov Statistikasi</b>\n\n"
        f"👥 Jami ishtirokchilar: <b>{total}</b> nafar\n"
        f"📅 Bugun ro'yxatdan o'tdi: <b>{today_count}</b> nafar\n\n"
        f"📆 Boshlanish: <b>{start_date}</b>\n"
        f"📆 Tugash: <b>{end_date}</b>\n"
        f"📌 Holati: {status}\n\n"
        f"💡 Buyruqlar:\n"
        f"/yukla — Excel ro'yxat\n"
        f"/muddat — Muddatni o'zgartirish",
        parse_mode="HTML"
    )


async def muddat(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("⛔ Bu buyruq faqat adminlar uchun!")
        return

    args = context.args
    if len(args) != 2:
        await update.message.reply_text(
            "📅 <b>Muddatni o'zgartirish:</b>\n\n"
            "Format: /muddat YYYY-MM-DD YYYY-MM-DD\n\n"
            "Misol:\n"
            "<code>/muddat 2025-01-01 2025-02-28</code>",
            parse_mode="HTML"
        )
        return

    try:
        start = datetime.strptime(args[0], "%Y-%m-%d").date()
        end = datetime.strptime(args[1], "%Y-%m-%d").date()
        if start > end:
            await update.message.reply_text("❌ Boshlanish sanasi tugash sanasidan katta bo'lmasligi kerak!")
            return
        set_setting("start_date", str(start))
        set_setting("end_date", str(end))
        await update.message.reply_text(
            f"✅ <b>Muddat yangilandi!</b>\n\n"
            f"📆 Boshlanish: <b>{start}</b>\n"
            f"📆 Tugash: <b>{end}</b>",
            parse_mode="HTML"
        )
    except ValueError:
        await update.message.reply_text(
            "❌ Noto'g'ri format! YYYY-MM-DD shaklida kiriting.\n"
            "Misol: <code>/muddat 2025-01-01 2025-02-28</code>",
            parse_mode="HTML"
        )


# ==================== MAIN ====================
def main():
    init_db()
    app = Application.builder().token(BOT_TOKEN).build()

    conv = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            ISM: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_ism)],
            YOSH: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_yosh)],
            TELEFON: [
                MessageHandler(filters.CONTACT | (filters.TEXT & ~filters.COMMAND), get_telefon)
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
        allow_reentry=True
    )

    app.add_handler(conv)
    app.add_handler(CallbackQueryHandler(check_member_callback, pattern="^check_member$"))
    app.add_handler(CommandHandler("yukla", yukla))
    app.add_handler(CommandHandler("stat", stat))
    app.add_handler(CommandHandler("muddat", muddat))

    logger.info("Bot ishga tushdi! ✅")
    app.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
    main()
