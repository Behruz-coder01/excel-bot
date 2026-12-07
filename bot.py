import asyncio
import json
import math
import os
import tempfile
import uuid
from contextlib import contextmanager
from datetime import datetime, timedelta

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
    return psycopg2.connect(DATABASE_URL, sslmode=os.getenv("DB_SSLMODE", "require"))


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
            "user_id BIGINT PRIMARY KEY, full_name TEXT, username TEXT, "
            "lang TEXT DEFAULT 'uz', premium_until TEXT, "
            "referred_by BIGINT, ref_count INTEGER DEFAULT 0, joined_at TEXT)"
        )
        for col in [
            "lang TEXT DEFAULT 'uz'",
            "premium_until TEXT",
            "referred_by BIGINT",
            "ref_count INTEGER DEFAULT 0",
        ]:
            cursor.execute(f"ALTER TABLE users ADD COLUMN IF NOT EXISTS {col}")

        cursor.execute(
            "CREATE TABLE IF NOT EXISTS surveys ("
            "id TEXT PRIMARY KEY, creator_id BIGINT, title TEXT, questions TEXT, "
            "is_active INTEGER DEFAULT 1, max_responses INTEGER DEFAULT 0, "
            "req_channel TEXT, allow_edit INTEGER DEFAULT 0, created_at TEXT)"
        )
        cursor.execute("ALTER TABLE surveys ADD COLUMN IF NOT EXISTS allow_edit INTEGER DEFAULT 0")

        cursor.execute(
            "CREATE TABLE IF NOT EXISTS responses ("
            "id SERIAL PRIMARY KEY, survey_id TEXT, user_id BIGINT, user_name TEXT, "
            "username TEXT, answers TEXT, submitted_at TEXT)"
        )

        cursor.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_resp ON responses"
            " (survey_id, user_id)"
        )

        cursor.execute(
            "CREATE TABLE IF NOT EXISTS bot_settings ("
            "key TEXT PRIMARY KEY, value TEXT)"
        )
        defaults = {
            "premium_price": "15 000 so'm / oy",
            "ref_target": "5",
            "free_max_surveys": "2",
            "free_max_responses": "30",
            "global_channels": "[]",
            "admin_contact": "@admin",
        }
        for k, v in defaults.items():
            cursor.execute(
                "INSERT INTO bot_settings (key, value) VALUES (%s, %s) ON CONFLICT (key) DO NOTHING",
                (k, v),
            )
def get_setting(key: str, default: str = "") -> str:
    with db_cursor() as cursor:
        cursor.execute("SELECT value FROM bot_settings WHERE key = %s", (key,))
        row = cursor.fetchone()
        return row[0] if row else default


def set_setting(key: str, value: str):
    with db_cursor() as cursor:
        cursor.execute(
            "INSERT INTO bot_settings (key, value) VALUES (%s, %s) "
            "ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value",
            (key, value),
        )


def is_premium(user_id: int) -> bool:
    if user_id == SUPER_ADMIN_ID:
        return True
    with db_cursor() as cursor:
        cursor.execute("SELECT premium_until FROM users WHERE user_id = %s", (user_id,))
        row = cursor.fetchone()
        if not row or not row[0]:
            return False
        try:
            until = datetime.strptime(row[0], "%Y-%m-%d %H:%M")
            return until > datetime.now()
        except Exception:
            return False


def get_lang(user_id: int) -> str:
    with db_cursor() as cursor:
        cursor.execute("SELECT lang FROM users WHERE user_id = %s", (user_id,))
        row = cursor.fetchone()
        return row[0] if row and row[0] in ("uz", "ru", "en") else "uz"


def register_user(user: types.User, ref_id: int | None = None) -> tuple[bool, int | None]:
    is_new = False
    rewarded_referrer = None
    with db_cursor() as cursor:
        cursor.execute("SELECT user_id FROM users WHERE user_id = %s", (user.id,))
        if not cursor.fetchone():
            is_new = True
            trial_until = (datetime.now() + timedelta(days=7)).strftime("%Y-%m-%d %H:%M")
            valid_ref = ref_id if (ref_id and ref_id != user.id) else None
            cursor.execute(
                "INSERT INTO users (user_id, full_name, username, lang, premium_until, referred_by, ref_count, joined_at) "
                "VALUES (%s, %s, %s, 'uz', %s, %s, 0, %s)",
                (
                    user.id,
                    user.full_name,
                    user.username or "Yo'q",
                    trial_until,
                    valid_ref,
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                ),
            )
            if valid_ref:
                cursor.execute(
                    "UPDATE users SET ref_count = COALESCE(ref_count, 0) + 1 WHERE user_id = %s RETURNING ref_count, premium_until",
                    (valid_ref,),
                )
                ref_row = cursor.fetchone()
                if ref_row:
                    new_cnt, cur_prem = ref_row
                    target = int(get_setting("ref_target", "5"))
                    if target > 0 and new_cnt % target == 0:
                        base_time = datetime.now()
                        if cur_prem:
                            try:
                                parsed = datetime.strptime(cur_prem, "%Y-%m-%d %H:%M")
                                if parsed > base_time:
                                    base_time = parsed
                            except Exception:
                                pass
                        new_until = (base_time + timedelta(days=7)).strftime("%Y-%m-%d %H:%M")
                        cursor.execute(
                            "UPDATE users SET premium_until = %s WHERE user_id = %s",
                            (new_until, valid_ref),
                        )
                        rewarded_referrer = valid_ref
    return is_new, rewarded_referrer


TEXTS = {
    "uz": {
        "welcome": "👋 Salom, {name}!\nSo'rovnoma tuzing, havola ulashing va natijalarni tayyor Excel (.xlsx) jadval ko'rinishida yuklab oling:",
        "trial_gift": "\n\n🎁 Tabriklaymiz! Sizga 7 kunlik (1 hafta) BEPUL 👑 Premium maqomi berildi!",
        "btn_new": "➕ Yangi so'rovnoma",
        "btn_templates": "📋 Tayyor shablonlar",
        "btn_import": "📥 Exceldan yuklash",
        "btn_my": "🗂 Mening so'rovnomalarim",
        "btn_premium": "👑 Premium / Tariflar",
        "btn_ref": "🎁 Do'stlarni taklif qilish",
        "btn_lang": "🌐 Til / Language",
        "btn_cancel": "❌ Bekor qilish",
        "btn_finish": "✅ Savollarni yakunlash",
        "btn_edit_prev": "✏️ Oldingi savolni tahrirlash",
        "create_table_cta": "📊 Jadval tuzish",
        "share_btn": "📤 Do'stlarga / Kanalga ulashish",
        "thanks": "✅ Rahmat! Javoblaringiz saqlandi.",
        "already": "⚠️ Siz bu so'rovnomani allaqachon to'ldirgansiz!",
        "retake_btn": "🔄 Javobni qayta tahrirlash",
    },
    "ru": {
        "welcome": "👋 Привет, {name}!\nСоздавайте опросы, делитесь ссылкой и скачивайте результаты в готовом Excel (.xlsx):",
        "trial_gift": "\n\n🎁 Поздравляем! Вам активирован БЕСПЛАТНЫЙ 👑 Premium на 7 дней (1 неделя)!",
        "btn_new": "➕ Новый опрос",
        "btn_templates": "📋 Готовые шаблоны",
        "btn_import": "📥 Импорт из Excel",
        "btn_my": "🗂 Мои опросы",
        "btn_premium": "👑 Premium / Тарифы",
        "btn_ref": "🎁 Пригласить друзей",
        "btn_lang": "🌐 Til / Language",
        "btn_cancel": "❌ Отмена",
        "btn_finish": "✅ Завершить вопросы",
        "btn_edit_prev": "✏️ Изменить прошлый вопрос",
        "create_table_cta": "📊 Создать таблицу",
        "share_btn": "📤 Поделиться опросом",
        "thanks": "✅ Спасибо! Ваши ответы сохранены.",
        "already": "⚠️ Вы уже проходили этот опрос!",
        "retake_btn": "🔄 Изменить ответ",
    },
    "en": {
        "welcome": "👋 Hello, {name}!\nCreate surveys, share a link, and download responses as a formatted Excel (.xlsx) file:",
        "trial_gift": "\n\n🎁 Congratulations! You received a FREE 7-day 👑 Premium trial!",
        "btn_new": "➕ New Survey",
        "btn_templates": "📋 Templates",
        "btn_import": "📥 Import from Excel",
        "btn_my": "🗂 My Surveys",
        "btn_premium": "👑 Premium / Plans",
        "btn_ref": "🎁 Invite Friends",
        "btn_lang": "🌐 Til / Language",
        "btn_cancel": "❌ Cancel",
        "btn_finish": "✅ Finish Questions",
        "btn_edit_prev": "✏️ Edit Previous Question",
        "create_table_cta": "📊 Create Table",
        "share_btn": "📤 Share Survey",
        "thanks": "✅ Thank you! Your responses have been recorded.",
        "already": "⚠️ You have already completed this survey!",
        "retake_btn": "🔄 Edit my response",
    },
}


def t(user_id: int, key: str) -> str:
    lang = get_lang(user_id)
    return TEXTS.get(lang, TEXTS["uz"]).get(key, TEXTS["uz"].get(key, ""))


TEMPLATES = {
    "tpl_student": {
        "title": "🎓 Talabalar ma'lumoti",
        "questions": [
            {"text": "F.I.Sh (To'liq ism)", "type": "text", "options": []},
            {"text": "Guruh raqami", "type": "text", "options": []},
            {"text": "Telefon raqam", "type": "phone", "options": []},
            {"text": "Kurs", "type": "choice", "options": ["1-kurs", "2-kurs", "3-kurs", "4-kurs"]},
        ],
    },
    "tpl_event": {
        "title": "🎉 Tadbirga ro'yxatdan o'tish",
        "questions": [
            {"text": "Ism va familiyangiz", "type": "text", "options": []},
            {"text": "Yoshingiz", "type": "number", "options": []},
            {"text": "Telefon raqamingiz", "type": "phone", "options": []},
            {"text": "Format", "type": "choice", "options": ["Offline", "Online"]},
        ],
    },
    "tpl_feedback": {
        "title": "⭐️ Mijozlar fikri",
        "questions": [
            {"text": "Ismingiz", "type": "text", "options": []},
            {"text": "Xizmat sifati", "type": "choice", "options": ["⭐️⭐️⭐️⭐️⭐️ A'lo", "⭐️⭐️⭐️⭐️ Yaxshi", "⭐️⭐️⭐️ O'rtacha"]},
            {"text": "Taklif va mulohazalar", "type": "text", "options": []},
        ],
    },
}
class CreateSurvey(StatesGroup):
    waiting_for_title = State()
    waiting_for_q_text = State()
    waiting_for_q_type = State()
    waiting_for_q_options = State()
    selecting_edit_q = State()


class FillSurvey(StatesGroup):
    answering = State()


class ImportExcel(StatesGroup):
    waiting_for_file = State()


class EditSettings(StatesGroup):
    waiting_for_limit = State()
    waiting_for_channel = State()


class AdminStates(StatesGroup):
    waiting_for_msg = State()
    waiting_for_price = State()
    waiting_for_ref_target = State()
    waiting_for_free_surveys = State()
    waiting_for_free_responses = State()
    waiting_for_add_channel = State()
    waiting_for_grant_prem = State()


def main_menu_kb(user_id: int):
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text=t(user_id, "btn_new"))],
            [
                KeyboardButton(text=t(user_id, "btn_templates")),
                KeyboardButton(text=t(user_id, "btn_import")),
            ],
            [KeyboardButton(text=t(user_id, "btn_my"))],
            [
                KeyboardButton(text=t(user_id, "btn_premium")),
                KeyboardButton(text=t(user_id, "btn_ref")),
            ],
            [KeyboardButton(text=t(user_id, "btn_lang"))],
        ],
        resize_keyboard=True,
    )


def q_types_kb(user_id: int):
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="✍️ Oddiy matn"), KeyboardButton(text="🔢 Faqat raqam")],
            [KeyboardButton(text="📱 Telefon raqam"), KeyboardButton(text="🔘 Variantli")],
            [KeyboardButton(text=t(user_id, "btn_cancel"))],
        ],
        resize_keyboard=True,
    )


def finish_questions_kb(user_id: int, has_questions: bool = False):
    rows = [[KeyboardButton(text=t(user_id, "btn_finish"))]]
    if has_questions:
        rows.append([KeyboardButton(text=t(user_id, "btn_edit_prev"))])
    rows.append([KeyboardButton(text=t(user_id, "btn_cancel"))])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


def owns_survey(survey_id: str, user_id: int) -> bool:
    if user_id == SUPER_ADMIN_ID:
        return True
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT 1 FROM surveys WHERE id = %s AND creator_id = %s",
            (survey_id, user_id),
        )
        return cursor.fetchone() is not None


async def check_sub(user_id: int, channel: str) -> bool:
    if user_id == SUPER_ADMIN_ID or not channel:
        return True
    try:
        member = await bot.get_chat_member(chat_id=channel, user_id=user_id)
        return member.status in {"member", "administrator", "creator"}
    except Exception:
        return False


async def check_global_subs(user_id: int) -> list[str]:
    if user_id == SUPER_ADMIN_ID:
        return []
    raw = get_setting("global_channels", "[]")
    try:
        channels = json.loads(raw)
    except Exception:
        channels = []
    missing = []
    for ch in channels:
        if not await check_sub(user_id, ch):
            missing.append(ch)
    return missing


async def enforce_global_sub(message: types.Message, start_arg: str = "") -> bool:
    missing = await check_global_subs(message.from_user.id)
    if not missing:
        return True
    bot_info = await bot.get_me()
    buttons = []
    for ch in missing:
        ch_clean = ch.lstrip("@")
        buttons.append([InlineKeyboardButton(text=f"📢 {ch}", url=f"https://t.me/{ch_clean}")])
    check_url = (
        f"https://t.me/{bot_info.username}?start={start_arg}"
        if start_arg
        else f"https://t.me/{bot_info.username}"
    )
    buttons.append([InlineKeyboardButton(text="✅ Obunani tekshirish", url=check_url)])
    await message.answer(
        "🔒 Botdan foydalanish uchun quyidagi majburiy kanallarga a'zo bo'ling:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    return False
async def send_question(
    message: types.Message, q_obj: dict, num: int, total: int
):
    header = f"❓ {num}/{total}-savol: {q_obj['text']}"
    q_type = q_obj["type"]
    if q_type == "phone":
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [
                    KeyboardButton(
                        text="📱 Telefon raqamni yuborish",
                        request_contact=True,
                    )
                ]
            ],
            resize_keyboard=True,
        )
        await message.answer(
            f"{header}\n(Tugmani bosing yoki raqam yozing)",
            reply_markup=keyboard,
        )
    elif q_type == "choice":
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text=option)] for option in q_obj["options"]
            ],
            resize_keyboard=True,
        )
        await message.answer(
            f"{header}\n(Variantni tanlang)", reply_markup=keyboard
        )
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
    raw_arg = (command.args or "").strip()
    ref_id = None
    if raw_arg.startswith("ref_"):
        ref_part = raw_arg.removeprefix("ref_")
        if ref_part.isdigit():
            ref_id = int(ref_part)

    is_new, rewarded_ref = register_user(message.from_user, ref_id)
    if rewarded_ref:
        try:
            await bot.send_message(
                rewarded_ref,
                "🎉 Tabriklaymiz! Taklif qilgan do'stlaringiz soni yetarli"
                " bo'lgani uchun sizga +7 kunlik 👑 Premium berildi!",
            )
        except Exception:
            pass

    if not await enforce_global_sub(message, raw_arg):
        return

    if not raw_arg or raw_arg.startswith("ref_"):
        welcome_text = t(message.from_user.id, "welcome").format(
            name=message.from_user.first_name
        )
        if is_new:
            welcome_text += t(message.from_user.id, "trial_gift")
        return await message.answer(
            welcome_text, reply_markup=main_menu_kb(message.from_user.id)
        )

    survey_id = raw_arg
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT creator_id, title, questions, is_active, max_responses,"
            " req_channel, allow_edit FROM surveys WHERE id = %s",
            (survey_id,),
        )
        survey = cursor.fetchone()
        if not survey:
            return await message.answer("❌ So'rovnoma topilmadi.")

        (
            creator_id,
            title,
            questions_json,
            active,
            max_responses,
            required_channel,
            allow_edit,
        ) = survey
        if not active:
            return await message.answer("⏸ So'rovnoma to'xtatilgan.")

        cursor.execute(
            "SELECT COUNT(*) FROM responses WHERE survey_id = %s", (survey_id,)
        )
        current_count = cursor.fetchone()[0]

        creator_prem = is_premium(creator_id)
        free_resp_cap = int(get_setting("free_max_responses", "30"))
        effective_limit = (
            max_responses
            if creator_prem
            else (
                min(max_responses, free_resp_cap)
                if max_responses > 0
                else free_resp_cap
            )
        )
        if effective_limit > 0 and current_count >= effective_limit:
            return await message.answer(
                f"🚫 Limit ({effective_limit} ta) to'lgan!"
            )

        cursor.execute(
            "SELECT id FROM responses WHERE survey_id = %s AND user_id = %s",
            (survey_id, message.from_user.id),
        )
        already_answered = cursor.fetchone() is not None

    if required_channel and not await check_sub(
        message.from_user.id, required_channel
    ):
        bot_info = await bot.get_me()
        channel_name = required_channel.lstrip("@")
        keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="📢 A'zo bo'lish",
                        url=f"https://t.me/{channel_name}",
                    )
                ],
                [
                    InlineKeyboardButton(
                        text="✅ Tekshirish",
                        url=f"https://t.me/{bot_info.username}?start={survey_id}",
                    )
                ],
            ]
        )
        return await message.answer(
            f"🔒 Avval {required_channel} kanaliga a'zo bo'ling!",
            reply_markup=keyboard,
        )

    if already_answered:
        if allow_edit and creator_prem:
            kb = InlineKeyboardMarkup(
                inline_keyboard=[
                    [
                        InlineKeyboardButton(
                            text=t(message.from_user.id, "retake_btn"),
                            callback_data=f"retake_{survey_id}",
                        )
                    ]
                ]
            )
            return await message.answer(
                t(message.from_user.id, "already"), reply_markup=kb
            )
        return await message.answer(t(message.from_user.id, "already"))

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
        is_edit=False,
    )
    await send_question(message, questions[0], 1, len(questions))
@dp.callback_query(F.data.startswith("retake_"))
async def start_retake(callback: types.CallbackQuery, state: FSMContext):
    survey_id = callback.data.removeprefix("retake_")
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT title, questions FROM surveys WHERE id = %s", (survey_id,)
        )
        row = cursor.fetchone()
    if not row:
        return await callback.answer("Topilmadi!", show_alert=True)
    questions = json.loads(row[1])
    await state.set_state(FillSurvey.answering)
    await state.update_data(
        survey_id=survey_id,
        title=row[0],
        questions=questions,
        current_q=0,
        answers=[],
        is_edit=True,
    )
    await callback.answer()
    await send_question(callback.message, questions[0], 1, len(questions))


@dp.message(F.text.in_({"🌐 Til / Language"}))
async def choose_lang(message: types.Message):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🇺🇿 O'zbekcha", callback_data="lang_uz"
                ),
                InlineKeyboardButton(
                    text="🇷🇺 Русский", callback_data="lang_ru"
                ),
                InlineKeyboardButton(
                    text="🇬🇧 English", callback_data="lang_en"
                ),
            ]
        ]
    )
    await message.answer(
        "🌐 Tilni tanlang / Выберите язык / Choose language:", reply_markup=kb
    )


@dp.callback_query(F.data.startswith("lang_"))
async def set_lang(callback: types.CallbackQuery):
    lang = callback.data.removeprefix("lang_")
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE users SET lang = %s WHERE user_id = %s",
            (lang, callback.from_user.id),
        )
    await callback.answer("✅")
    await callback.message.answer(
        "✅ Til o'zgartirildi!", reply_markup=main_menu_kb(callback.from_user.id)
    )


@dp.message(
    F.text.in_(
        {"👑 Premium / Tariflar", "👑 Premium / Тарифы", "👑 Premium / Plans"}
    )
)
async def show_premium_info(message: types.Message):
    uid = message.from_user.id
    prem = is_premium(uid)
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT premium_until FROM users WHERE user_id = %s", (uid,)
        )
        row = cursor.fetchone()
    until_str = row[0] if (row and row[0]) else "-"
    status_line = (
        f"👑 Holatingiz: PREMIUM (muddati: {until_str})"
        if prem
        else "🆓 Holatingiz: ODDIY (FREE)"
    )

    free_s = get_setting("free_max_surveys", "2")
    free_r = get_setting("free_max_responses", "30")
    price = get_setting("premium_price", "15 000 so'm / oy")
    ref_t = get_setting("ref_target", "5")
    admin_c = get_setting("admin_contact", "@admin")

    text = (
        f"{status_line}\n\n"
        f"📊 TARIFLAR FARQI:\n"
        f"🆓 Oddiy tarif:\n"
        f"  • Faol so'rovnomalar: {free_s} tagacha\n"
        f"  • Bitta so'rovnomada javoblar: {free_r} tagacha\n"
        f"  • Exceldan import va majburiy kanal: ❌\n\n"
        f"👑 Premium tarif:\n"
        f"  • Faol so'rovnomalar: Cheksiz ♾\n"
        f"  • Javoblar soni: Cheksiz ♾\n"
        f"  • Excel (.xlsx) dan avtomatik import: ✅\n"
        f"  • Majburiy kanal ulash va javobni tahrirlash: ✅\n\n"
        f"💰 Premium narxi: {price}\n"
        f"🎁 Yoki {ref_t} ta do'stingizni taklif qilib BEPUL 7 kunlik Premium"
        " oling!\n"
        f"💳 Sotib olish uchun admin: {admin_c}"
    )
    await message.answer(text)
@dp.message(
    F.text.in_(
        {
            "🎁 Do'stlarni taklif qilish",
            "🎁 Пригласить друзей",
            "🎁 Invite Friends",
        }
    )
)
async def referral_menu(message: types.Message):
    uid = message.from_user.id
    bot_info = await bot.get_me()
    ref_link = f"https://t.me/{bot_info.username}?start=ref_{uid}"
    target = int(get_setting("ref_target", "5"))
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT COALESCE(ref_count, 0) FROM users WHERE user_id = %s",
            (uid,),
        )
        row = cursor.fetchone()
    cnt = row[0] if row else 0
    rem = target - (cnt % target)
    await message.answer(
        "🎁 Do'stlarni taklif qiling va BEPUL 👑 Premium oling!\n\n"
        f"👥 Siz taklif qilgan do'stlar: {cnt} ta\n"
        f"🎯 Keyingi +7 kunlik Premium uchun yana: {rem} ta do'st kerak\n\n"
        f"🔗 Shaxsiy referal havolangiz:\n{ref_link}"
    )


@dp.message(
    F.text.in_(
        {"📋 Tayyor shablonlar", "📋 Готовые шаблоны", "📋 Templates"}
    )
)
async def show_templates(message: types.Message):
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=v["title"], callback_data=k)]
            for k, v in TEMPLATES.items()
        ]
    )
    await message.answer(
        "📋 Tayyor shablonlardan birini tanlang:", reply_markup=kb
    )


@dp.callback_query(F.data.startswith("tpl_"))
async def use_template(callback: types.CallbackQuery):
    uid = callback.from_user.id
    if not is_premium(uid):
        free_cap = int(get_setting("free_max_surveys", "2"))
        with db_cursor() as cursor:
            cursor.execute(
                "SELECT COUNT(*) FROM surveys WHERE creator_id = %s", (uid,)
            )
            if cursor.fetchone()[0] >= free_cap:
                return await callback.answer(
                    f"🚫 Oddiy tarifda maksimal {free_cap} ta so'rovnoma"
                    " mumkin! Premium oling.",
                    show_alert=True,
                )
    tpl = TEMPLATES.get(callback.data)
    if not tpl:
        return await callback.answer("Topilmadi!", show_alert=True)
    survey_id = str(uuid.uuid4())[:8]
    with db_cursor() as cursor:
        cursor.execute(
            "INSERT INTO surveys (id, creator_id, title, questions, created_at)"
            " VALUES (%s, %s, %s, %s, %s)",
            (
                survey_id,
                uid,
                tpl["title"],
                json.dumps(tpl["questions"], ensure_ascii=False),
                datetime.now().strftime("%Y-%m-%d %H:%M"),
            ),
        )
    bot_info = await bot.get_me()
    link = f"https://t.me/{bot_info.username}?start={survey_id}"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text=t(uid, "create_table_cta"),
                    url=f"https://t.me/{bot_info.username}",
                )
            ]
        ]
    )
    await callback.answer("✅ Yaratildi!")
    await callback.message.answer(
        f"🎉 Tayyor!\n📌 {tpl['title']}\n🔗 {link}", reply_markup=kb
    )


@dp.message(
    F.text.in_(
        {"📥 Exceldan yuklash", "📥 Импорт из Excel", "📥 Import from Excel"}
    )
)
async def start_excel_import(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    if not is_premium(uid):
        return await message.answer(
            "👑 Excel (.xlsx) fayldan avtomatik so'rovnoma yaratish faqat"
            " Premium foydalanuvchilar uchun!"
        )
    await state.set_state(ImportExcel.waiting_for_file)
    await message.answer(
        "📥 Birinchi qatorida ustun nomlari yozilgan Excel (.xlsx) faylni"
        " yuboring:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text=t(uid, "btn_cancel"))]],
            resize_keyboard=True,
        ),
    )


@dp.message(ImportExcel.waiting_for_file)
async def process_excel_import(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    if message.text == t(uid, "btn_cancel"):
        await state.clear()
        return await message.answer(
            "❌ Bekor qilindi.", reply_markup=main_menu_kb(uid)
        )
    if not message.document or not (
        message.document.file_name or ""
    ).endswith(".xlsx"):
        return await message.answer(
            "⚠️ Iltimos, .xlsx formatidagi Excel fayl yuboring!"
        )

    temp_path = None
    try:
        file_info = await bot.get_file(message.document.file_id)
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            temp_path = tf.name
        await bot.download_file(file_info.file_path, temp_path)

        wb = openpyxl.load_workbook(temp_path, read_only=True)
        ws = wb.active
        first_row = next(
            ws.iter_rows(min_row=1, max_row=1, values_only=True), None
        )
        wb.close()
        if not first_row:
            return await message.answer("⚠️ Excel fayl bo'sh!")

        headers = [
            str(cell).strip()
            for cell in first_row
            if cell is not None and str(cell).strip()
        ]
        if not headers:
            return await message.answer("⚠️ 1-qatorda ustun nomlari topilmadi!")

        questions = [
            {"text": h, "type": "text", "options": []} for h in headers[:30]
        ]
        title = (
            message.document.file_name or "Excel So'rovnoma"
        ).removesuffix(".xlsx")
        survey_id = str(uuid.uuid4())[:8]

        with db_cursor() as cursor:
            cursor.execute(
                "INSERT INTO surveys (id, creator_id, title, questions,"
                " created_at) VALUES (%s, %s, %s, %s, %s)",
                (
                    survey_id,
                    uid,
                    title,
                    json.dumps(questions, ensure_ascii=False),
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                ),
            )
        bot_info = await bot.get_me()
        link = f"https://t.me/{bot_info.username}?start={survey_id}"
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text=t(uid, "create_table_cta"),
                        url=f"https://t.me/{bot_info.username}",
                    )
                ]
            ]
        )
        await state.clear()
        await message.answer(
            f"🎉 Exceldan {len(questions)} ta savol yaratildi!\n📌 {title}\n🔗"
            f" {link}",
            reply_markup=main_menu_kb(uid),
        )
        await message.answer(
            "👇 Havola ostidagi taklif tugmasi:", reply_markup=kb
        )
    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)
@dp.message(F.text.in_({"➕ Yangi so'rovnoma", "➕ Новый опрос", "➕ New Survey"}))
async def start_create(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    if not is_premium(uid):
        free_cap = int(get_setting("free_max_surveys", "2"))
        with db_cursor() as cursor:
            cursor.execute("SELECT COUNT(*) FROM surveys WHERE creator_id = %s", (uid,))
            if cursor.fetchone()[0] >= free_cap:
                return await message.answer(
                    f"🚫 Oddiy tarifda maksimal {free_cap} ta so'rovnoma yaratish mumkin!\n"
                    "Cheksiz so'rovnomalar uchun 👑 Premium oling yoki do'stlarni taklif qiling."
                )
    await state.set_state(CreateSurvey.waiting_for_title)
    await message.answer(
        "📌 So'rovnoma nomini kiriting:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text=t(uid, "btn_cancel"))]], resize_keyboard=True
        ),
    )


@dp.message(F.text.in_({"❌ Bekor qilish", "❌ Отмена", "❌ Cancel"}))
async def cancel_all(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer("❌ Bekor qilindi.", reply_markup=main_menu_kb(message.from_user.id))


@dp.message(CreateSurvey.waiting_for_title)
async def get_title(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    title = (message.text or "").strip()
    if not title:
        return await message.answer("⚠️ So'rovnoma nomini kiriting.")
    await state.update_data(title=title, questions=[], edit_index=None)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        "✅ Endi 1-savol matnini yozing:",
        reply_markup=finish_questions_kb(uid, has_questions=False),
    )


@dp.message(CreateSurvey.waiting_for_q_text)
async def get_q_text(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    text = (message.text or "").strip()
    data = await state.get_data()
    questions = data.get("questions", [])

    if text == t(uid, "btn_finish"):
        if not questions:
            return await message.answer("⚠️ Kamida 1 ta savol yozing!")
        survey_id = str(uuid.uuid4())[:8]
        with db_cursor() as cursor:
            cursor.execute(
                "INSERT INTO surveys (id, creator_id, title, questions, created_at) "
                "VALUES (%s, %s, %s, %s, %s)",
                (
                    survey_id,
                    uid,
                    data["title"],
                    json.dumps(questions, ensure_ascii=False),
                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                ),
            )
        bot_info = await bot.get_me()
        link = f"https://t.me/{bot_info.username}?start={survey_id}"
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=t(uid, "create_table_cta"), url=f"https://t.me/{bot_info.username}")]
            ]
        )
        await state.clear()
        await message.answer(
            f"🎉 Tayyor!\n📌 {data['title']}\n🔗 {link}",
            reply_markup=main_menu_kb(uid),
        )
        return await message.answer("👇 Havola ostidagi taklif tugmasi:", reply_markup=kb)

    if text == t(uid, "btn_edit_prev"):
        if not questions:
            return await message.answer("⚠️ Tahrirlash uchun savollar yo'q!")
        buttons = [
            [InlineKeyboardButton(text=f"✏️ {i+1}. {q['text'][:35]}", callback_data=f"editq_{i}")]
            for i, q in enumerate(questions)
        ]
        await state.set_state(CreateSurvey.selecting_edit_q)
        return await message.answer(
            "✏️ Qaysi savolni tahrirlamoqchisiz? Tanlang:",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        )

    if not text:
        return await message.answer("⚠️ Savol matnini yuboring.")
    await state.update_data(temp_q=text)
    await state.set_state(CreateSurvey.waiting_for_q_type)
    await message.answer("⚙️ Savol turini tanlang:", reply_markup=q_types_kb(uid))


@dp.callback_query(CreateSurvey.selecting_edit_q, F.data.startswith("editq_"))
async def select_question_to_edit(callback: types.CallbackQuery, state: FSMContext):
    idx = int(callback.data.removeprefix("editq_"))
    await state.update_data(edit_index=idx)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await callback.answer()
    await callback.message.answer(f"✏️ {idx + 1}-savol uchun yangi matnni yozing:")
@dp.message(CreateSurvey.waiting_for_q_type)
async def get_q_type(message: types.Message, state: FSMContext):
    uid = message.from_user.id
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
                keyboard=[[KeyboardButton(text=t(uid, "btn_cancel"))]], resize_keyboard=True
            ),
        )
    data = await state.get_data()
    questions = list(data["questions"])
    edit_idx = data.get("edit_index")
    new_q = {"text": data["temp_q"], "type": question_type, "options": []}
    if edit_idx is not None and 0 <= edit_idx < len(questions):
        questions[edit_idx] = new_q
        msg = f"✅ {edit_idx + 1}-savol tahrirlandi! Keyingisini yozing yoki yakunlang:"
    else:
        questions.append(new_q)
        msg = f"✅ {len(questions)}-savol saqlandi! Keyingisini yozing yoki yakunlang:"

    await state.update_data(questions=questions, edit_index=None)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(msg, reply_markup=finish_questions_kb(uid, has_questions=True))


@dp.message(CreateSurvey.waiting_for_q_options)
async def get_q_opts(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    options = [option.strip() for option in (message.text or "").split(",") if option.strip()]
    if len(options) < 2:
        return await message.answer("⚠️ Kamida 2 ta variant yozing!")
    data = await state.get_data()
    questions = list(data["questions"])
    edit_idx = data.get("edit_index")
    new_q = {"text": data["temp_q"], "type": "choice", "options": options}
    if edit_idx is not None and 0 <= edit_idx < len(questions):
        questions[edit_idx] = new_q
        msg = f"✅ {edit_idx + 1}-savol tahrirlandi! Keyingisini yozing yoki yakunlang:"
    else:
        questions.append(new_q)
        msg = f"✅ {len(questions)}-savol saqlandi! Keyingisini yozing yoki yakunlang:"

    await state.update_data(questions=questions, edit_index=None)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(msg, reply_markup=finish_questions_kb(uid, has_questions=True))


@dp.message(FillSurvey.answering)
async def get_answer(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    data = await state.get_data()
    questions = data["questions"]
    current = data["current_q"]
    answers = data["answers"]
    question = questions[current]
    question_type = question["type"]
    text = message.text or ""

    if question_type == "phone":
        if message.contact and message.contact.user_id not in (None, uid):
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
    is_edit = data.get("is_edit", False)
    

    bot_info = await bot.get_me()
    cta_kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=t(uid, "create_table_cta"), url=f"https://t.me/{bot_info.username}")]
        ]
    )
    await state.clear()
    await message.answer(t(uid, "thanks"), reply_markup=main_menu_kb(uid))
    await message.answer("👇 O'zingiz ham jadval tuzmoqchimisiz?", reply_markup=cta_kb)
    with db_cursor() as cursor:
        if is_edit:
            cursor.execute(
                "UPDATE responses SET answers = %s, submitted_at = %s "
                "WHERE survey_id = %s AND user_id = %s",
                (
                    json.dumps(answers, ensure_ascii=False),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    survey_id,
                    uid,
                ),
            )
        else:
            cursor.execute(
                "SELECT creator_id, max_responses FROM surveys WHERE id = %s"
                " FOR UPDATE",
                (survey_id,),
            )
            s_row = cursor.fetchone()
            if not s_row:
                await state.clear()
                return await message.answer(
                    "❌ So'rovnoma topilmadi.", reply_markup=main_menu_kb(uid)
                )
            cr_id, max_r = s_row
            free_cap = int(get_setting("free_max_responses", "30"))
            eff_lim = (
                max_r
                if is_premium(cr_id)
                else (min(max_r, free_cap) if max_r > 0 else free_cap)
            )
            cursor.execute(
                "SELECT COUNT(*) FROM responses WHERE survey_id = %s",
                (survey_id,),
            )
            if eff_lim > 0 and cursor.fetchone()[0] >= eff_lim:
                await state.clear()
                return await message.answer(
                    f"🚫 Kechirasiz, limit ({eff_lim} ta) hozirgina to'ldi!",
                    reply_markup=main_menu_kb(uid),
                )
            cursor.execute(
                "INSERT INTO responses (survey_id, user_id, user_name,"
                " username, answers, submitted_at) VALUES (%s, %s, %s, %s, %s,"
                " %s) ON CONFLICT (survey_id, user_id) DO NOTHING",
                (
                    survey_id,
                    uid,
                    message.from_user.full_name,
                    message.from_user.username or "Yo'q",
                    json.dumps(answers, ensure_ascii=False),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ),
            )
        cursor.execute(
            "SELECT creator_id FROM surveys WHERE id = %s", (survey_id,)
        )
        creator_row = cursor.fetchone()
        cursor.execute(
            "SELECT COUNT(*) FROM responses WHERE survey_id = %s", (survey_id,)
        )
        total = cursor.fetchone()[0]
    if creator_row and not is_edit:
        try:
            await bot.send_message(
                creator_row[0],
                f"🔔 Yangi javob!\n📌 {data['title']}\n"
                f"👤 {message.from_user.full_name}\n📊 Jami: {total} ta",
            )
        except Exception:
            pass
@dp.message(F.text.in_({"🗂 Mening so'rovnomalarim", "🗂 Мои опросы", "🗂 My Surveys"}))
async def my_surveys(message: types.Message):
    uid = message.from_user.id
    with db_cursor() as cursor:
        cursor.execute(
            "SELECT id, title, is_active, max_responses, req_channel, allow_edit "
            "FROM surveys WHERE creator_id = %s",
            (uid,),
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
        survey_id, title, active, max_responses, channel, allow_edit = survey
        status = "🟢 Faol" if active else "⏸ To'xtatilgan"
        limit = f"{max_responses} ta" if max_responses > 0 else "Cheksiz"
        channel_text = channel or "Yo'q"
        edit_text = "✅" if allow_edit else "❌"
        link = f"https://t.me/{bot_info.username}?start={survey_id}"
        share_text = f"📝 {title}\nSo'rovnomani to'ldirish uchun bosing:\n{link}"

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
                    InlineKeyboardButton(text=f"🔄 Tahrirlash: {edit_text}", callback_data=f"edittog_{survey_id}"),
                    InlineKeyboardButton(text="⏸/▶️ Holat", callback_data=f"toggle_{survey_id}"),
                ],
                [
                    InlineKeyboardButton(text="📤 Ulashish", switch_inline_query=share_text),
                    InlineKeyboardButton(text="🗑 O'chirish", callback_data=f"del_{survey_id}"),
                ],
            ]
        )
        await message.answer(
            f"📌 {title}\nHolat: {status} | Javoblar: {count} ta\n"
            f"Limit: {limit} | Kanal: {channel_text}\n🔗 {link}",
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
    uid = message.from_user.id
    text = (message.text or "").strip()
    if not text.isdigit():
        return await message.answer("⚠️ Faqat 0 yoki musbat butun son kiriting!")
    val = int(text)
    if not is_premium(uid):
        free_cap = int(get_setting("free_max_responses", "30"))
        if val == 0 or val > free_cap:
            return await message.answer(
                f"🚫 Oddiy tarifda maksimal {free_cap} ta javob limiti mumkin! "
                "Cheksiz qilish uchun 👑 Premium oling."
            )
    data = await state.get_data()
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE surveys SET max_responses = %s WHERE id = %s AND creator_id = %s",
            (val, data["edit_s_id"], uid),
        )
    await state.clear()
    await message.answer("✅ Limit saqlandi!", reply_markup=main_menu_kb(uid))


@dp.callback_query(F.data.startswith("chan_"))
async def set_chan_start(callback: types.CallbackQuery, state: FSMContext):
    uid = callback.from_user.id
    survey_id = callback.data.removeprefix("chan_")
    if not await authorize_callback(callback, survey_id):
        return
    if not is_premium(uid):
        return await callback.answer(
            "👑 Majburiy kanal ulash faqat Premium tarifda ishlaydi!", show_alert=True
        )
    await state.set_state(EditSettings.waiting_for_channel)
    await state.update_data(edit_s_id=survey_id)
    await callback.message.answer(
        "📢 Kanal username'ini yozing (masalan: @kanal_nomi). "
        "Botni kanalga admin qiling. O'chirish uchun 0 yozing:"
    )
    await callback.answer()


@dp.message(EditSettings.waiting_for_channel)
async def save_chan(message: types.Message, state: FSMContext):
    uid = message.from_user.id
    text = (message.text or "").strip()
    if not text:
        return await message.answer("⚠️ Kanal username'ini yozing yoki 0 kiriting.")
    channel = None if text == "0" else text
    if channel and not channel.startswith("@"):
        return await message.answer("⚠️ Kanal nomi @ bilan boshlanishi kerak!")
    if channel:
        try:
            bot_member = await bot.get_chat_member(chat_id=channel, user_id=bot.id)
            if bot_member.status != "administrator":
                return await message.answer(
                    "⚠️ Bot ushbu kanalda ADMIN emas! Avval botni kanalga admin qiling."
                )
        except Exception:
            return await message.answer("❌ Kanal topilmadi yoki bot admin qilinmagan!")
    data = await state.get_data()
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE surveys SET req_channel = %s WHERE id = %s AND creator_id = %s",
            (channel, data["edit_s_id"], uid),
        )
    await state.clear()
    await message.answer("✅ Kanal sozlamasi saqlandi!", reply_markup=main_menu_kb(uid))
@dp.callback_query(F.data.startswith("edittog_"))
async def toggle_allow_edit(callback: types.CallbackQuery):
    uid = callback.from_user.id
    survey_id = callback.data.removeprefix("edittog_")
    if not await authorize_callback(callback, survey_id):
        return
    if not is_premium(uid):
        return await callback.answer(
            "👑 Qayta tahrirlash ruxsati faqat Premium tarifda ishlaydi!", show_alert=True
        )
    with db_cursor() as cursor:
        cursor.execute("SELECT allow_edit FROM surveys WHERE id = %s", (survey_id,))
        row = cursor.fetchone()
        if row:
            cursor.execute(
                "UPDATE surveys SET allow_edit = %s WHERE id = %s",
                (0 if row[0] else 1, survey_id),
            )
    await callback.answer("🔄 Tahrirlash ruxsati o'zgartirildi!", show_alert=True)
    if callback.message:
        await callback.message.delete()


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
        full_res = result or f"📊 {title}: javoblar mavjud."
    for chunk_i in range(0, len(full_res), 4000):
     await callback.message.answer(full_res[chunk_i : chunk_i + 4000])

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
            "SELECT user_name, username, answers, submitted_at FROM responses WHERE survey_id = %s",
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

    worksheet.auto_filter.ref = worksheet.dimensions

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

    price = get_setting("premium_price", "15 000 so'm / oy")
    ref_t = get_setting("ref_target", "5")
    free_s = get_setting("free_max_surveys", "2")
    free_r = get_setting("free_max_responses", "30")
    chans = ", ".join(json.loads(get_setting("global_channels", "[]"))) or "Yo'q"

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="💰 Premium narxini o'zgartirish", callback_data="adm_price")],
            [InlineKeyboardButton(text="🎁 Referal sonini o'zgartirish", callback_data="adm_ref")],
            [
                InlineKeyboardButton(text="📋 Free so'rovnoma limiti", callback_data="adm_fsurv"),
                InlineKeyboardButton(text="👥 Free javob limiti", callback_data="adm_fresp"),
            ],
            [
                InlineKeyboardButton(text="📢 Kanal qo'shish", callback_data="adm_addch"),
                InlineKeyboardButton(text="🗑 Kanallarni tozalash", callback_data="adm_clrch"),
            ],
            [InlineKeyboardButton(text="👑 Foydalanuvchiga Premium berish", callback_data="adm_grant")],
            [InlineKeyboardButton(text="📨 Ommaviy xabar (Broadcast)", callback_data="broadcast")],
        ]
    )
    await message.answer(
        f"👑 SUPER ADMIN PANEL\n\n"
        f"👥 Foydalanuvchilar: {user_count} ta\n"
        f"📋 So'rovnomalar: {survey_count} ta\n"
        f"📝 Jami javoblar: {response_count} ta\n\n"
        f"⚙️ JORIY SOZLAMALAR:\n"
        f"• Premium narxi: {price}\n"
        f"• Referal talabi: {ref_t} ta do'st = +7 kun Premium\n"
        f"• Oddiy tarif limiti: {free_s} ta so'rovnoma / {free_r} ta javob\n"
        f"• Majburiy kanallar: {chans}",
        reply_markup=keyboard,
    )


@dp.callback_query(F.data.startswith("adm_"))
async def admin_callbacks(callback: types.CallbackQuery, state: FSMContext):
    if callback.from_user.id != SUPER_ADMIN_ID:
        return
    action = callback.data.removeprefix("adm_")
    if action == "price":
        await state.set_state(AdminStates.waiting_for_price)
        await callback.message.answer("💰 Yangi Premium narxini yozing (Masalan: 20 000 so'm / oy):")
    elif action == "ref":
        await state.set_state(AdminStates.waiting_for_ref_target)
        await callback.message.answer("🎁 Nechta do'st taklif qilganda +7 kun Premium berilsin? (Raqam yozing):")
    elif action == "fsurv":
        await state.set_state(AdminStates.waiting_for_free_surveys)
        await callback.message.answer("📋 Oddiy tarifda nechta so'rovnoma yaratish mumkin? (Raqam yozing):")
    elif action == "fresp":
        await state.set_state(AdminStates.waiting_for_free_responses)
        await callback.message.answer("👥 Oddiy tarifda bitta so'rovnomada nechta javob mumkin? (Raqam yozing):")
    elif action == "addch":
        await state.set_state(AdminStates.waiting_for_add_channel)
        await callback.message.answer("📢 Majburiy kanal username'ini yozing (Masalan: @kanal_nomi):")
    elif action == "clrch":
        set_setting("global_channels", "[]")
        await callback.answer("🗑 Barcha majburiy kanallar o'chirildi!", show_alert=True)
        return
    elif action == "grant":
        await state.set_state(AdminStates.waiting_for_grant_prem)
        await callback.message.answer("👑 Foydalanuvchi ID raqami va kun sonini yozing (Masalan: 123456789 30):")
    await callback.answer()


@dp.message(AdminStates.waiting_for_price)
async def adm_save_price(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID:
        return
    set_setting("premium_price", (message.text or "").strip())
    await state.clear()
    await message.answer("✅ Premium narxi yangilandi!", reply_markup=main_menu_kb(message.from_user.id))


@dp.message(AdminStates.waiting_for_ref_target)
async def adm_save_ref(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID or not (message.text or "").isdigit():
        return await message.answer("⚠️ Faqat raqam kiriting!")
    set_setting("ref_target", message.text.strip())
    await state.clear()
    await message.answer("✅ Referal talabi yangilandi!", reply_markup=main_menu_kb(message.from_user.id))


@dp.message(AdminStates.waiting_for_free_surveys)
async def adm_save_fsurv(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID or not (message.text or "").isdigit():
        return await message.answer("⚠️ Faqat raqam kiriting!")
    set_setting("free_max_surveys", message.text.strip())
    await state.clear()
    await message.answer("✅ Oddiy tarif so'rovnoma limiti yangilandi!", reply_markup=main_menu_kb(message.from_user.id))


@dp.message(AdminStates.waiting_for_free_responses)
async def adm_save_fresp(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID or not (message.text or "").isdigit():
        return await message.answer("⚠️ Faqat raqam kiriting!")
    set_setting("free_max_responses", message.text.strip())
    await state.clear()
    await message.answer("✅ Oddiy tarif javoblar limiti yangilandi!", reply_markup=main_menu_kb(message.from_user.id))


@dp.message(AdminStates.waiting_for_add_channel)
async def adm_save_channel(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID:
        return
    ch = (message.text or "").strip()
    if not ch.startswith("@"):
        return await message.answer("⚠️ Kanal nomi @ bilan boshlanishi kerak!")
    try:
        bm = await bot.get_chat_member(chat_id=ch, user_id=bot.id)
        if bm.status != "administrator":
            return await message.answer(
                "⚠️ Bot ushbu kanalda ADMIN emas! Avval botni kanalga admin"
                " qiling."
            )
    except Exception:
        return await message.answer(
            "❌ Kanal topilmadi yoki bot kanalga admin qilinmagan!"
        )
    channels = json.loads(get_setting("global_channels", "[]"))
    if ch not in channels:
        channels.append(ch)
        set_setting("global_channels", json.dumps(channels))
    await state.clear()
    await message.answer(
        f"✅ {ch} majburiy kanallar ro'yxatiga qo'shildi!",
        reply_markup=main_menu_kb(message.from_user.id),
    )



@dp.message(AdminStates.waiting_for_grant_prem)
async def adm_grant_premium(message: types.Message, state: FSMContext):
    if message.from_user.id != SUPER_ADMIN_ID:
        return
    parts = (message.text or "").split()
    if len(parts) != 2 or not parts[0].isdigit() or not parts[1].isdigit():
        return await message.answer("⚠️ Format: `ID KUN` (Masalan: 123456789 30)")
    target_id, days = int(parts[0]), int(parts[1])
    until_str = (datetime.now() + timedelta(days=days)).strftime("%Y-%m-%d %H:%M")
    with db_cursor() as cursor:
        cursor.execute(
            "UPDATE users SET premium_until = %s WHERE user_id = %s",
            (until_str, target_id),
        )
    await state.clear()
    await message.answer(
        f"✅ {target_id} foydalanuvchiga {days} kunlik Premium berildi!",
        reply_markup=main_menu_kb(message.from_user.id),
    )
    try:
        await bot.send_message(
            target_id, f"🎉 Admin tomonidan sizga {days} kunlik 👑 Premium faollashtirildi!"
        )
    except Exception:
        pass


@dp.callback_query(F.data == "broadcast")
async def start_broadcast(callback: types.CallbackQuery, state: FSMContext):
    if callback.from_user.id != SUPER_ADMIN_ID:
        return await callback.answer("Ruxsat yo'q.", show_alert=True)
    await state.set_state(AdminStates.waiting_for_msg)
    await callback.message.answer("📨 Barcha foydalanuvchilarga yuboriladigan xabarni yozing:")
    await callback.answer()


@dp.message(AdminStates.waiting_for_msg)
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
        reply_markup=main_menu_kb(message.from_user.id),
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
