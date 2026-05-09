# bot.py

import sqlite3
import os
from aiogram import Bot, Dispatcher, F
from aiogram.enums import ParseMode
from aiogram.types import (
    Message,
    ReplyKeyboardMarkup,
    KeyboardButton,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    CallbackQuery,
    FSInputFile,
)
from aiogram.client.default import DefaultBotProperties
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.filters import CommandStart, Command
import asyncio

# =========================
# توكن البوت
# =========================
TOKEN = "8763228731:AAFGwW_1gY_3e_CxsAjGq1YGXUhfvlCgcdY"

# =========================
# الأدمن الرئيسي
# =========================
MAIN_ADMIN = 8196333762

# =========================
# قاعدة البيانات
# =========================
db = sqlite3.connect("students.db", check_same_thread=False)
cursor = db.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS registrations (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    course TEXT,
    full_name TEXT,
    phone TEXT
)
""")

cursor.execute("""
CREATE TABLE IF NOT EXISTS admins (
    user_id INTEGER PRIMARY KEY
)
""")

cursor.execute("""
CREATE TABLE IF NOT EXISTS users (
    user_id INTEGER PRIMARY KEY,
    username TEXT,
    first_name TEXT
)
""")

db.commit()

# إضافة الأدمن الرئيسي
cursor.execute("INSERT OR IGNORE INTO admins (user_id) VALUES (?)", (MAIN_ADMIN,))
db.commit()

def is_admin(user_id):
    cursor.execute("SELECT user_id FROM admins WHERE user_id=?", (user_id,))
    return cursor.fetchone() is not None

def save_user(user):
    cursor.execute(
        "INSERT OR IGNORE INTO users (user_id, username, first_name) VALUES (?, ?, ?)",
        (user.id, user.username or "", user.first_name or "")
    )
    db.commit()

# =========================
# إعداد البوت
# =========================
bot = Bot(
    token=TOKEN,
    default=DefaultBotProperties(parse_mode=ParseMode.HTML)
)

dp = Dispatcher(storage=MemoryStorage())

# =========================
# الحالات
# =========================
class RegisterState(StatesGroup):
    waiting_for_name = State()
    waiting_for_phone = State()

class BroadcastState(StatesGroup):
    waiting_for_message = State()

# =========================
# زر مشاركة الرقم
# =========================
phone_keyboard = ReplyKeyboardMarkup(
    keyboard=[
        [
            KeyboardButton(
                text="📱 مشاركة الرقم",
                request_contact=True
            )
        ]
    ],
    resize_keyboard=True,
    one_time_keyboard=True
)

# =========================
# /start
# =========================
@dp.message(CommandStart())
async def start(message: Message):
    # حفظ المستخدم
    save_user(message.from_user)

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📚 عرض الدورات",
                    callback_data="show_courses"
                )
            ]
        ]
    )

    text = """
🎓 أهلاً بك في <b>الملتقى الطلابي</b>

نوفر دورات مجانية للطلاب داخل الحرم الجامعي بهدف تطوير المهارات التعليمية.

اضغط على الزر بالأسفل للتسجيل في إحدى الدورات المتاحة.
"""

    await message.answer(text, reply_markup=keyboard)

# =========================
# /students - عرض المسجلين (للأدمن فقط)
# =========================
@dp.message(Command("students"))
async def show_students(message: Message):
    if not is_admin(message.from_user.id):
        await message.answer("⛔ هذا الأمر للمسؤولين فقط")
        return

    cursor.execute("SELECT id, course, full_name, phone FROM registrations ORDER BY course, id")
    rows = cursor.fetchall()

    if not rows:
        await message.answer("📋 لا يوجد طلاب مسجلين حتى الآن")
        return

    msg = f"📋 <b>قائمة الطلاب المسجلين ({len(rows)} طالب)</b>\n\n"

    current_course = ""
    for row in rows:
        _id, course, name, phone = row
        if course != current_course:
            current_course = course
            msg += f"\n📚 <b>{course}</b>\n"
            msg += "─" * 20 + "\n"
        msg += f"  {_id}. {name} | {phone}\n"

    if len(msg) > 4000:
        parts = [msg[i:i+4000] for i in range(0, len(msg), 4000)]
        for part in parts:
            await message.answer(part)
    else:
        await message.answer(msg)

# =========================
# /excel - تصدير ملف إكسل (للأدمن فقط)
# =========================
@dp.message(Command("excel"))
async def export_excel(message: Message):
    if not is_admin(message.from_user.id):
        await message.answer("⛔ هذا الأمر للمسؤولين فقط")
        return

    cursor.execute("SELECT id, course, full_name, phone FROM registrations ORDER BY course, id")
    rows = cursor.fetchall()

    if not rows:
        await message.answer("📋 لا يوجد طلاب مسجلين حتى الآن")
        return

    try:
        import openpyxl
        from openpyxl.styles import Font, Alignment, PatternFill

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "المسجلين"

        headers = ["#", "الدورة", "الاسم الكامل", "رقم الهاتف"]
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font_white = Font(bold=True, size=12, color="FFFFFF")

        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

        for row_idx, row in enumerate(rows, 2):
            for col_idx, value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.alignment = Alignment(horizontal="center")

        ws.column_dimensions['A'].width = 5
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 30
        ws.column_dimensions['D'].width = 20

        filepath = "/tmp/students_report.xlsx"
        wb.save(filepath)

        file = FSInputFile(filepath, filename="تقرير_المسجلين.xlsx")
        await message.answer_document(
            file,
            caption=f"📊 تقرير المسجلين - {len(rows)} طالب"
        )
        os.remove(filepath)

    except ImportError:
        import csv
        filepath = "/tmp/students_report.csv"
        with open(filepath, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(["#", "الدورة", "الاسم الكامل", "رقم الهاتف"])
            writer.writerows(rows)

        file = FSInputFile(filepath, filename="تقرير_المسجلين.csv")
        await message.answer_document(
            file,
            caption=f"📊 تقرير المسجلين - {len(rows)} طالب"
        )
        os.remove(filepath)

# =========================
# /broadcast - إرسال رسالة لجميع المشتركين (للأدمن فقط)
# =========================
@dp.message(Command("broadcast"))
async def broadcast_start(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("⛔ هذا الأمر للمسؤولين فقط")
        return

    # لو الرسالة مكتوبة مع الأمر مباشرة
    text = message.text.replace("/broadcast", "").strip()
    if text:
        await do_broadcast(message, text)
    else:
        await message.answer("📝 اكتب الرسالة التي تريد إرسالها لجميع المشتركين:\n\n(أو اكتب /cancel للإلغاء)")
        await state.set_state(BroadcastState.waiting_for_message)

@dp.message(BroadcastState.waiting_for_message)
async def broadcast_message(message: Message, state: FSMContext):
    if message.text == "/cancel":
        await message.answer("❌ تم إلغاء الإرسال")
        await state.clear()
        return

    await do_broadcast(message, message.text)
    await state.clear()

async def do_broadcast(message: Message, text: str):
    cursor.execute("SELECT user_id FROM users")
    users = cursor.fetchall()

    if not users:
        await message.answer("📋 لا يوجد مشتركين حتى الآن")
        return

    sent = 0
    failed = 0

    await message.answer(f"📤 جاري الإرسال لـ {len(users)} مشترك...")

    for (user_id,) in users:
        try:
            await bot.send_message(chat_id=user_id, text=text)
            sent += 1
        except Exception:
            failed += 1
        await asyncio.sleep(0.05)  # تجنب حد التلقرام

    await message.answer(
        f"✅ تم الإرسال!\n\n"
        f"📨 وصلت: {sent}\n"
        f"❌ فشلت: {failed}\n"
        f"👥 المجموع: {len(users)}"
    )

# =========================
# /addadmin - إضافة أدمن جديد (للأدمن الرئيسي فقط)
# =========================
@dp.message(Command("addadmin"))
async def add_admin(message: Message):
    if message.from_user.id != MAIN_ADMIN:
        await message.answer("⛔ هذا الأمر للمدير الرئيسي فقط")
        return

    args = message.text.split()
    if len(args) > 1:
        try:
            new_admin_id = int(args[1])
            cursor.execute("INSERT OR IGNORE INTO admins (user_id) VALUES (?)", (new_admin_id,))
            db.commit()
            await message.answer(f"✅ تم إضافة المسؤول الجديد (ID: {new_admin_id})")
        except ValueError:
            await message.answer("❌ يرجى إدخال رقم صحيح\nمثال: /addadmin 123456789")
    else:
        await message.answer("❌ استخدم الأمر هكذا:\n/addadmin 123456789")

# =========================
# /removeadmin - حذف أدمن (للأدمن الرئيسي فقط)
# =========================
@dp.message(Command("removeadmin"))
async def remove_admin(message: Message):
    if message.from_user.id != MAIN_ADMIN:
        await message.answer("⛔ هذا الأمر للمدير الرئيسي فقط")
        return

    args = message.text.split()
    if len(args) > 1:
        try:
            admin_id = int(args[1])
            if admin_id == MAIN_ADMIN:
                await message.answer("❌ لا يمكن حذف المدير الرئيسي")
                return
            cursor.execute("DELETE FROM admins WHERE user_id=?", (admin_id,))
            db.commit()
            await message.answer(f"✅ تم حذف المسؤول (ID: {admin_id})")
        except ValueError:
            await message.answer("❌ يرجى إدخال رقم صحيح")
    else:
        await message.answer("❌ استخدم الأمر هكذا:\n/removeadmin 123456789")

# =========================
# /count - عدد المشتركين (للأدمن فقط)
# =========================
@dp.message(Command("count"))
async def count_users(message: Message):
    if not is_admin(message.from_user.id):
        await message.answer("⛔ هذا الأمر للمسؤولين فقط")
        return

    cursor.execute("SELECT COUNT(*) FROM users")
    total_users = cursor.fetchone()[0]

    cursor.execute("SELECT COUNT(*) FROM registrations")
    total_regs = cursor.fetchone()[0]

    await message.answer(
        f"📊 <b>الإحصائيات:</b>\n\n"
        f"👥 عدد المشتركين في البوت: {total_users}\n"
        f"📝 عدد التسجيلات في الدورات: {total_regs}"
    )

# =========================
# /help - المساعدة
# =========================
@dp.message(Command("help"))
async def help_cmd(message: Message):
    if is_admin(message.from_user.id):
        text = """
📖 <b>أوامر المسؤول:</b>

/students - عرض قائمة الطلاب المسجلين
/excel - تصدير ملف إكسل بالمسجلين
/broadcast - إرسال رسالة لجميع المشتركين
/count - عدد المشتركين والتسجيلات
/addadmin [ID] - إضافة مسؤول جديد
/removeadmin [ID] - حذف مسؤول
/help - عرض المساعدة
"""
    else:
        text = """
📖 <b>الأوامر المتاحة:</b>

/start - بدء التسجيل
/help - عرض المساعدة
"""
    await message.answer(text)

# =========================
# عرض الدورات
# =========================
@dp.callback_query(F.data == "show_courses")
async def show_courses(callback: CallbackQuery):

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🇬🇧 دورة اللغة الإنجليزية",
                    callback_data="course_english"
                )
            ],
            [
                InlineKeyboardButton(
                    text="💻 أساسيات الحاسوب",
                    callback_data="course_computer"
                )
            ],
            [
                InlineKeyboardButton(
                    text="🧪 الكيمياء",
                    callback_data="course_chemistry"
                )
            ],
            [
                InlineKeyboardButton(
                    text="➗ الرياضيات",
                    callback_data="course_math"
                )
            ]
        ]
    )

    await callback.message.edit_text(
        "اختر الدورة التي تريد التسجيل فيها:",
        reply_markup=keyboard
    )

# =========================
# اختيار الدورة
# =========================
@dp.callback_query(F.data.startswith("course_"))
async def select_course(callback: CallbackQuery, state: FSMContext):

    course_map = {
        "course_english": "اللغة الإنجليزية",
        "course_computer": "أساسيات الحاسوب",
        "course_chemistry": "الكيمياء",
        "course_math": "الرياضيات",
    }

    selected_course = course_map.get(callback.data)

    await state.update_data(course=selected_course)

    await callback.message.answer(
        f"📌 لقد اخترت دورة: {selected_course}\n\n"
        "يرجى إدخال اسمك الكامل:"
    )

    await state.set_state(RegisterState.waiting_for_name)

# =========================
# استقبال الاسم
# =========================
@dp.message(RegisterState.waiting_for_name)
async def get_name(message: Message, state: FSMContext):

    await state.update_data(full_name=message.text)

    await message.answer(
        "يرجى مشاركة رقم الهاتف للتواصل:",
        reply_markup=phone_keyboard
    )

    await state.set_state(RegisterState.waiting_for_phone)

# =========================
# استقبال الرقم
# =========================
@dp.message(RegisterState.waiting_for_phone)
async def get_phone(message: Message, state: FSMContext):

    if not message.contact:
        await message.answer("يرجى الضغط على زر مشاركة الرقم.")
        return

    phone = message.contact.phone_number

    data = await state.get_data()

    course = data["course"]
    full_name = data["full_name"]

    # حفظ البيانات
    cursor.execute("""
    INSERT INTO registrations (course, full_name, phone)
    VALUES (?, ?, ?)
    """, (course, full_name, phone))

    db.commit()

    success_text = f"""
✅ تم تسجيلك بنجاح في دورة <b>{course}</b>

📍 مكان الدورة: الكلية

🕒 سيتم تحديد الموعد النهائي وإبلاغك لاحقًا عبر إدارة الملتقى الطلابي.

شكرًا لاهتمامك ونتمنى لك التوفيق 🌟
"""

    await message.answer(
        success_text,
        reply_markup=None
    )

    await state.clear()

# =========================
# تشغيل البوت
# =========================
async def main():
    print("Bot Started...")
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
