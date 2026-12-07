import asyncio
import json
import math
import os
import tempfile
import uuid
from contextlib import contextmanager
from datetime import datetime

import openpyxl
import psycopg2
from aiohttp import web
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
)
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BOT_TOKEN = os.getenv("BOT_TOKEN")
DATABASE_URL = os.getenv("DATABASE_URL")
SUPER_ADMIN_ID = int(os.getenv("SUPER_ADMIN_ID", "228691998"))

if not BOT_TOKEN:
    raise RuntimeError("BOT_TOKEN environment variable is required")
if not DATABASE_URL:
    raise RuntimeError("DATABASE_URL environment variable is required")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()


def get_conn():
    return psycopg2.connect(
        DATABASE_URL, sslmode=os.getenv("DB_SSLMODE", "require")
    )


@contextmanager
def db_cursor():
    conn = get_conn()
    try:
        with conn:
            with conn.cursor() as cursor:
                yield cursor
    finally:
        conn.close()


def init_db():
    with db_cursor() as cursor:
        cursor.execute(
            "CREATE TABLE IF NOT EXISTS users ("
            "user_id BIGINT PRIMARY KEY, full_name TEXT, username TEXT, joined_at TEXT)"
        )
        cursor.execute(
            "CREATE TABLE IF NOT EXISTS surveys ("
            "id TEXT PRIMARY KEY, creator_id BIGINT, title TEXT, questions TEXT, "
            "is_active INTEGER DEFAULT 1, max_responses INTEGER DEFAULT 0, "
            "req_channel TEXT, created_at TEXT)"
        )
        cursor.execute(
            "CREATE TABLE IF NOT EXISTS responses ("
            "id SERIAL PRIMARY KEY, survey_id TEXT, user_id BIGINT, user_name TEXT, "
            "username TEXT, answers TEXT, submitted_at TEXT)"
        )


def save_user(user: types.User):
    with db_cursor() as cursor:
        cursor.execute(
            "INSERT INTO users (user_id, full_name, username, joined_at) "
            "VALUES (%s, %s, %s, %s) ON CONFLICT (user_id) DO NOTHING",
            (
                user.id,
                user.full_name,
                user.username or "Yo'q",
                datetime.now().strftime("%Y-%m-%d %H:%M"),
            ),
        )


def owns_survey(survey_id: str, user_id: int) -> bool:
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT 1 FROM surveys WHERE id = %s AND creator_id = %s",
            (survey_id, user_id),
        )
        return cursor.fetchone() is not None


class CreateSurvey(StatesGroup):
    waiting_for_title = State()
    waiting_for_q_text = State()
    waiting_for_q_type = State()
    waiting_for_q_options = State()


class FillSurvey(StatesGroup):
    answering = State()


class EditSettings(StatesGroup):
    waiting_for_limit = State()
    waiting_for_channel = State()


class AdminBroadcast(StatesGroup):
    waiting_for_msg = State()


def main_menu_kb():
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="➕ Yangi so'rovnoma")],
            [KeyboardButton(text="📋 Mening so'rovnomalarim")],
        ],
        resize_keyboard=True,
    )


def q_types_kb():
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="✍️ Oddiy matn"), KeyboardButton(text="🔢 Faqat raqam")],
            [KeyboardButton(text="📱 Telefon raqam"), KeyboardButton(text="🔘 Variantli")],
            [KeyboardButton(text="❌ Bekor qilish")],
        ],
        resize_keyboard=True,
    )


def finish_questions_kb():
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="✅ Savollarni yakunlash")],
            [KeyboardButton(text="❌ Bekor qilish")],
        ],
        resize_keyboard=True,
    )


async def check_sub(user_id: int, channel: str) -> bool:
    if not channel:
        return True
    try:
        member = await bot.get_chat_member(chat_id=channel, user_id=user_id)
        return member.status in {"member", "administrator", "creator"}
    except Exception:
        # Membership could not be verified; do not silently bypass the restriction.
        return False


async def send_question(message: types.Message, q_obj: dict, num: int, total: int):
    header = f"❓ {num}/{total}-savol: {q_obj['text']}"
    q_type = q_obj["type"]
    if q_type == "phone":
        keyboard = ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="📱 Telefon raqamni yuborish", request_contact=True)]],
            resize_keyboard=True,
        )
        await message.answer(
            f"{header}\n(Tugmani bosing yoki raqam yozing)", reply_markup=keyboard
        )
    elif q_type == "choice":
        keyboard = ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text=option)] for option in q_obj["options"]],
            resize_keyboard=True,
        )
        await message.answer(f"{header}\n(Variantni tanlang)", reply_markup=keyboard)
    else:
        await message.answer(
            f"{header}\n(Faqat raqam kiriting)" if q_type == "number" else header,
            reply_markup=types.ReplyKeyboardRemove(),
        )


@dp.message(CommandStart())
async def cmd_start(
    message: types.Message, command: CommandObject, state: FSMContext
):
    await state.clear()
    save_user(message.from_user)
    if not command.args:
        return await message.answer(
            f"👋 Salom, {message.from_user.first_name}!\n"
            "So'rovnoma tuzib, natijalarni Excel (.xlsx) qilib yuklab oling:",
            reply_markup=main_menu_kb(),
        )

    survey_id = command.args.strip()
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT title, questions, is_active, max_responses, req_channel "
            "FROM surveys WHERE id = %s",
            (survey_id,),
        )
        survey = cursor.fetchone()
        if not survey:
            return await message.answer("❌ So'rovnoma topilmadi.")

        title, questions_json, active, max_responses, required_channel = survey
        if not active:
            return await message.answer("⏸ So'rovnoma to'xtatilgan.")
        if max_responses > 0:
            cursor.execute(
                "SELECT COUNT(*) FROM responses WHERE survey_id = %s", (survey_id,)
            )
            if cursor.fetchone()[0] >= max_responses:
                return await message.answer(f"🚫 Limit ({max_responses} ta) to'lgan!")
        cursor.execute(
            "SELECT id FROM responses WHERE survey_id = %s AND user_id = %s",
            (survey_id, message.from_user.id),
        )
        already_answered = cursor.fetchone() is not None

    if required_channel and not await check_sub(message.from_user.id, required_channel):
        bot_info = await bot.get_me()
        channel_name = required_channel.lstrip("@")
        keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="📢 A'zo bo'lish", url=f"https://t.me/{channel_name}")],
                [
                    InlineKeyboardButton(
                        text="✅ Tekshirish",
                        url=f"https://t.me/{bot_info.username}?start={survey_id}",
                    )
                ],
            ]
        )
        return await message.answer(
            f"🔒 Avval {required_channel} kanaliga a'zo bo'ling!", reply_markup=keyboard
        )
    if already_answered:
        return await message.answer("⚠️ Siz allaqachon to'ldirgansiz!")

    questions = json.loads(questions_json)
    if not questions:
        return await message.answer("❌ So'rovnomada savollar mavjud emas.")
    await state.set_state(FillSurvey.answering)
    await state.update_data(
        survey_id=survey_id,
        title=title,
        questions=questions,
        current_q=0,
        answers=[],
    )
    await send_question(message, questions[0], 1, len(questions))


@dp.message(F.text == "➕ Yangi so'rovnoma")
async def start_create(message: types.Message, state: FSMContext):
    await state.set_state(CreateSurvey.waiting_for_title)
    await message.answer(
        "📌 So'rovnoma nomini kiriting:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ Bekor qilish")]], resize_keyboard=True
        ),
    )


@dp.message(F.text == "❌ Bekor qilish")
async def cancel_all(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer("❌ Bekor qilindi.", reply_markup=main_menu_kb())


@dp.message(CreateSurvey.waiting_for_title)
async def get_title(message: types.Message, state: FSMContext):
    title = (message.text or "").strip()
    if not title:
        return await message.answer("⚠️ So'rovnoma nomini kiriting.")
    await state.update_data(title=title, questions=[])
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer("✅ Endi 1-savol matnini yozing:", reply_markup=finish_questions_kb())


@dp.message(CreateSurvey.waiting_for_q_text)
async def get_q_text(message: types.Message, state: FSMContext):
    text = (message.text or "").strip()
    data = await state.get_data()
    questions = data.get("questions", [])
    if text == "✅ Savollarni yakunlash":
        if not questions:
            return await message.answer("⚠️ Kamida 1 ta savol yozing!")
        survey_id = str(uuid.uuid4())[:8]
        with db_cursor() as cursor:
            cursor.execute(
                "INSERT INTO surveys (id, creator_id, title, questions, created_at) "
                "VALUES (%s, %s, %s, %s, %s)",
                (
                    survey_id,
                    message.from_user.id,
                    data["title"],
                    json.dumps(questions, ensure_ascii=False),
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                ),
            )
        bot_info = await bot.get_me()
        await state.clear()
        return await message.answer(
            f"🎉 Tayyor!\n📌 {data['title']}\n🔗 "
            f"https://t.me/{bot_info.username}?start={survey_id}",
            reply_markup=main_menu_kb(),
        )
    if not text:
        return await message.answer("⚠️ Savol matnini yuboring.")
    await state.update_data(temp_q=text)
    await state.set_state(CreateSurvey.waiting_for_q_type)
    await message.answer("⚙️ Savol turini tanlang:", reply_markup=q_types_kb())


@dp.message(CreateSurvey.waiting_for_q_type)
async def get_q_type(message: types.Message, state: FSMContext):
    type_map = {
        "✍️ Oddiy matn": "text",
        "🔢 Faqat raqam": "number",
        "📱 Telefon raqam": "phone",
        "🔘 Variantli": "choice",
    }
    if message.text not in type_map:
        return await message.answer("⚠️ Tugmalardan tanlang!")
    question_type = type_map[message.text]
    if question_type == "choice":
        await state.set_state(CreateSurvey.waiting_for_q_options)
        return await message.answer(
            "🔘 Variantlarni vergul bilan yozing (Masalan: Ha, Yo'q):",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ Bekor qilish")]], resize_keyboard=True
            ),
        )
    data = await state.get_data()
    questions = data["questions"] + [
        {"text": data["temp_q"], "type": question_type, "options": []}
    ]
    await state.update_data(questions=questions)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        f"✅ {len(questions)}-savol saqlandi! Keyingisini yozing yoki yakunlang:",
        reply_markup=finish_questions_kb(),
    )


@dp.message(CreateSurvey.waiting_for_q_options)
async def get_q_opts(message: types.Message, state: FSMContext):
    options = [option.strip() for option in (message.text or "").split(",") if option.strip()]
    if len(options) < 2:
        return await message.answer("⚠️ Kamida 2 ta variant yozing!")
    data = await state.get_data()
    questions = data["questions"] + [
        {"text": data["temp_q"], "type": "choice", "options": options}
    ]
    await state.update_data(questions=questions)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        f"✅ {len(questions)}-savol saqlandi! Keyingisini yozing yoki yakunlang:",
        reply_markup=finish_questions_kb(),
    )


@dp.message(FillSurvey.answering)
async def get_answer(message: types.Message, state: FSMContext):
    data = await state.get_data()
    questions = data["questions"]
    current = data["current_q"]
    answers = data["answers"]
    question = questions[current]
    question_type = question["type"]
    text = message.text or ""

    if question_type == "phone":
        if message.contact and message.contact.user_id not in (None, message.from_user.id):
            return await message.answer("⚠️ Faqat o'z telefon raqamingizni yuboring.")
        value = message.contact.phone_number if message.contact else text.strip()
        if not value:
            return await message.answer("⚠️ Telefon raqam yuboring!")
    elif question_type == "number":
        try:
            number = float(text)
            if not math.isfinite(number):
                raise ValueError
        except (ValueError, TypeError):
            return await message.answer("⚠️ Faqat raqam kiriting (Masalan: 25)!")
        value = text
    elif question_type == "choice":
        if text not in question["options"]:
            return await message.answer("⚠️ Pastdagi tugmalardan birini bosing!")
        value = text
    else:
        if not text.strip():
            return await message.answer("⚠️ Matn ko'rinishida javob yozing!")
        value = text

    answers.append(value)
    current += 1
    if current < len(questions):
        await state.update_data(current_q=current, answers=answers)
        return await send_question(message, questions[current], current + 1, len(questions))

    survey_id = data["survey_id"]
    with db_cursor() as cursor:
        cursor.execute(
            "INSERT INTO responses (survey_id, user_id, user_name, username, answers, submitted_at) "
            "VALUES (%s, %s, %s, %s, %s, %s)",
            (
                survey_id,
                message.from_user.id,
                message.from_user.full_name,
                message.from_user.username or "Yo'q",
                json.dumps(answers, ensure_ascii=False),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ),
        )
        cursor.execute("SELECT creator_id FROM surveys WHERE id = %s", (survey_id,))
        creator_row = cursor.fetchone()
        cursor.execute("SELECT COUNT(*) FROM responses WHERE survey_id = %s", (survey_id,))
        total = cursor.fetchone()[0]

    await state.clear()
    await message.answer(
        "✅ Rahmat! Javoblaringiz qabul qilindi.", reply_markup=main_menu_kb()
    )
    if creator_row:
        try:
            await bot.send_message(
                creator_row[0],
                f"🔔 Yangi javob!\n📌 {data['title']}\n"
                f"👤 {message.from_user.full_name}\n📊 Jami: {total} ta",
            )
        except Exception:
            pass


@dp.message(F.text == "📋 Mening so'rovnomalarim")
async def my_surveys(message: types.Message):
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT id, title, is_active, max_responses, req_channel FROM surveys "
            "WHERE creator_id = %s",
            (message.from_user.id,),
        )
        surveys = cursor.fetchall()
        survey_counts = []
        for survey in surveys:
            cursor.execute("SELECT COUNT(*) FROM responses WHERE survey_id = %s", (survey[0],))
            survey_counts.append(cursor.fetchone()[0])
    if not surveys:
        return await message.answer("📭 Sizda hali so'rovnomalar yo'q.")

    bot_info = await bot.get_me()
    for survey, count in zip(surveys, survey_counts):
        survey_id, title, active, max_responses, channel = survey
        status = "🟢 Faol" if active else "⏸ To'xtatilgan"
        limit = f"{max_responses} ta" if max_responses > 0 else "Cheksiz"
        channel_text = channel or "Yo'q"
        keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(text="📥 Excel (.xlsx)", callback_data=f"excel_{survey_id}"),
                    InlineKeyboardButton(text="📊 Statistika", callback_data=f"stat_{survey_id}"),
                ],
                [
                    InlineKeyboardButton(text="👥 Limit", callback_data=f"limit_{survey_id}"),
                    InlineKeyboardButton(text="📢 Kanal ulash", callback_data=f"chan_{survey_id}"),
                ],
                [
                    InlineKeyboardButton(text="⏸/▶️ Holat", callback_data=f"toggle_{survey_id}"),
                    InlineKeyboardButton(text="🗑 O'chirish", callback_data=f"del_{survey_id}"),
                ],
            ]
        )
        await message.answer(
            f"📌 {title}\nHolat: {status} | Javoblar: {count} ta\n"
            f"Limit: {limit} | Kanal: {channel_text}\n"
            f"🔗 https://t.me/{bot_info.username}?start={survey_id}",
            reply_markup=keyboard,
        )


async def authorize_callback(callback: types.CallbackQuery, survey_id: str) -> bool:
    if not owns_survey(survey_id, callback.from_user.id):
        await callback.answer("Bu so'rovnoma sizga tegishli emas.", show_alert=True)
        return False
    return True


@dp.callback_query(F.data.startswith("limit_"))
async def set_limit_start(callback: types.CallbackQuery, state: FSMContext):
    survey_id = callback.data.removeprefix("limit_")
    if not await authorize_callback(callback, survey_id):
        return
    await state.set_state(EditSettings.waiting_for_limit)
    await state.update_data(edit_s_id=survey_id)
    await callback.message.answer("👥 Maksimal javoblar sonini yozing (cheksiz uchun 0):")
    await callback.answer()


@dp.message(EditSettings.waiting_for_limit)
async def save_limit(message: types.Message, state: FSMContext):
    text = message.text or ""
    if not text.isdigit():
        return await message.answer("⚠️ Faqat 0 yoki түүнээс их butun son kiriting!")
    data = await state.get_data()
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE surveys SET max_responses = %s WHERE id = %s AND creator_id = %s",
            (int(text), data["edit_s_id"], message.from_user.id),
        )
    await state.clear()
    await message.answer("✅ Limit saqlandi!", reply_markup=main_menu_kb())


@dp.callback_query(F.data.startswith("chan_"))
async def set_chan_start(callback: types.CallbackQuery, state: FSMContext):
    survey_id = callback.data.removeprefix("chan_")
    if not await authorize_callback(callback, survey_id):
        return
    await state.set_state(EditSettings.waiting_for_channel)
    await state.update_data(edit_s_id=survey_id)
    await callback.message.answer(
        "📢 Kanal username'ini yozing (masalan: @kanal_nomi). "
        "Botni kanalga admin qiling. O'chirish uchun 0 yozing:"
    )
    await callback.answer()


@dp.message(EditSettings.waiting_for_channel)
async def save_chan(message: types.Message, state: FSMContext):
    text = (message.text or "").strip()
    if not text:
        return await message.answer("⚠️ Kanal username'ini yozing yoki 0 kiriting.")
    channel = None if text == "0" else text
    if channel and not channel.startswith("@"):
        return await message.answer("⚠️ Kanal nomi @ bilan boshlanishi kerak!")
    data = await state.get_data()
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE surveys SET req_channel = %s WHERE id = %s AND creator_id = %s",
            (channel, data["edit_s_id"], message.from_user.id),
        )
    await state.clear()
    await message.answer("✅ Kanal sozlamasi saqlandi!", reply_markup=main_menu_kb())


@dp.callback_query(F.data.startswith("stat_"))
async def show_stats(callback: types.CallbackQuery):
    survey_id = callback.data.removeprefix("stat_")
    if not await authorize_callback(callback, survey_id):
        return
    with db_cursor() as cursor:
        cursor.execute("SELECT title, questions FROM surveys WHERE id = %s", (survey_id,))
        survey = cursor.fetchone()
        cursor.execute("SELECT answers FROM responses WHERE survey_id = %s", (survey_id,))
        rows = cursor.fetchall()
    if not survey:
        return await callback.answer("So'rovnoma topilmadi.", show_alert=True)
    if not rows:
        return await callback.answer("⚠️ Hali javoblar yo'q!", show_alert=True)
    title, questions_json = survey
    all_answers = [json.loads(row[0]) for row in rows]
    result = f"📊 {title} — Jami: {len(rows)} ta javob\n\n"
    for index, question in enumerate(json.loads(questions_json)):
        if question["type"] == "choice":
            result += f"❓ {question['text']}:\n"
            for option in question["options"]:
                count = sum(
                    1 for answers in all_answers
                    if len(answers) > index and answers[index] == option
                )
                percent = round(count / len(rows) * 100, 1)
                result += f"  • {option}: {count} ta ({percent}%)\n"
            result += "\n"
    await callback.message.answer(result or f"📊 {title}: javoblar mavjud.")
    await callback.answer()


def safe_excel_value(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


@dp.callback_query(F.data.startswith("excel_"))
async def export_excel(callback: types.CallbackQuery):
    survey_id = callback.data.removeprefix("excel_")
    if not await authorize_callback(callback, survey_id):
        return
    with db_cursor() as cursor:
        cursor.execute("SELECT title, questions FROM surveys WHERE id = %s", (survey_id,))
        survey = cursor.fetchone()
        cursor.execute(
            "SELECT user_name, username, answers, submitted_at FROM responses "
            "WHERE survey_id = %s",
            (survey_id,),
        )
        rows = cursor.fetchall()
    if not survey:
        return await callback.answer("So'rovnoma topilmadi.", show_alert=True)
    if not rows:
        return await callback.answer("⚠️ Hali javoblar yo'q!", show_alert=True)

    await callback.answer("⏳ Excel tayyorlanmoqda...")
    title, questions_json = survey
    questions = json.loads(questions_json)
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Natijalar"
    worksheet.append(
        ["№", "Telegram Ism", "Username", "Topshirilgan vaqt"]
        + [question["text"] for question in questions]
    )
    worksheet.auto_filter.ref = worksheet.dimensions

    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    alternate_fill = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for index, (user_name, username, answers_json, submitted_at) in enumerate(rows, 1):
        answers = json.loads(answers_json)
        row_data = [
            index,
            safe_excel_value(user_name),
            f"@{username}" if username != "Yo'q" else "-",
            submitted_at,
        ] + [safe_excel_value(value) for value in answers]
        worksheet.append(row_data)
        for cell in worksheet[index + 1]:
            cell.border = border
            if index % 2 == 0:
                cell.fill = alternate_fill

    for column in worksheet.columns:
        max_length = max((len(str(cell.value or "")) for cell in column), default=10)
        worksheet.column_dimensions[column[0].column_letter].width = min(max_length + 5, 50)

    temp_file = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as file:
            temp_file = file.name
        workbook.save(temp_file)
        await callback.message.answer_document(
            FSInputFile(temp_file, filename=f"Natija_{survey_id}.xlsx"),
            caption=f"📊 {title} ({len(rows)} ta javob)",
        )
    finally:
        if temp_file and os.path.exists(temp_file):
            os.remove(temp_file)


@dp.callback_query(F.data.startswith("toggle_"))
async def toggle_survey(callback: types.CallbackQuery):
    survey_id = callback.data.removeprefix("toggle_")
    if not await authorize_callback(callback, survey_id):
        return
    with db_cursor() as cursor:
        cursor.execute("SELECT is_active FROM surveys WHERE id = %s", (survey_id,))
        row = cursor.fetchone()
        if row:
            cursor.execute(
                "UPDATE surveys SET is_active = %s WHERE id = %s",
                (0 if row[0] else 1, survey_id),
            )
    await callback.answer("Holat o'zgartirildi!", show_alert=True)
    if callback.message:
        await callback.message.delete()


@dp.callback_query(F.data.startswith("del_"))
async def delete_survey(callback: types.CallbackQuery):
    survey_id = callback.data.removeprefix("del_")
    if not await authorize_callback(callback, survey_id):
        return
    with db_cursor() as cursor:
        cursor.execute("DELETE FROM responses WHERE survey_id = %s", (survey_id,))
        cursor.execute(
            "DELETE FROM surveys WHERE id = %s AND creator_id = %s",
            (survey_id, callback.from_user.id),
        )
    await callback.answer("🗑 O'chirildi!", show_alert=True)
    if callback.message:
        await callback.message.delete()


@dp.message(Command("admin"))
async def admin_panel(message: types.Message):
    if message.from_user.id != SUPER_ADMIN_ID:
        return
    with db_cursor() as cursor:
        cursor.execute("SELECT COUNT(*) FROM users")
        user_count = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM surveys")
        survey_count = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM responses")
        response_count = cursor.fetchone()[0]
    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📨 Ommaviy xabar yuborish", callback_data="broadcast")]
        ]
    )
    await message.answer(
        f"👑 Super Admin Panel\n\n👥 Foydalanuvchilar: {user_count} ta\n"
        f"📋 So'rovnomalar: {survey_count} ta\n📝 Jami javoblar: {response_count} ta",
        reply_markup=keyboard,
    )


@dp.callback_query(F.data == "broadcast")
async def start_broadcast(callback: types.CallbackQuery, state: FSMContext):
    if callback.from_user.id != SUPER_ADMIN_ID:
        return await callback.answer("Ruxsat yo'q.", show_alert=True)
    await state.set_state(AdminBroadcast.waiting_for_msg)
    await callback.message.answer("📨 Barcha foydalanuvchilarga yuboriladigan xabarni yozing:")
    await callback.answer()


@dp.message(AdminBroadcast.waiting_for_msg)
async def send_broadcast(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID:
        await state.clear()
        return
    with db_cursor() as cursor:
        cursor.execute("SELECT user_id FROM users")
        users = cursor.fetchall()
    await state.clear()
    sent = 0
    for (user_id,) in users:
        try:
            await message.copy_to(user_id)
            sent += 1
        except Exception:
            pass
    await message.answer(
        f"✅ Xabar {sent} ta foydalanuvchiga yuborildi!",
        reply_markup=main_menu_kb(),
    )


async def handle(_request):
    return web.Response(text="Bot 24/7 ishlayapti!")


async def main():
    init_db()
    app = web.Application()
    app.router.add_get("/", handle)
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.getenv("PORT", "8080"))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()
    print(f"Bot {port}-portda ishga tushdi...")
    try:
        await bot.delete_webhook(drop_pending_updates=True)
        await dp.start_polling(bot)
    finally:
        await runner.cleanup()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
