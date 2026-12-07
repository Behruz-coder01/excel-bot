import asyncio, json, os, uuid
import psycopg2
from datetime import datetime
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import FSInputFile, InlineKeyboardButton, InlineKeyboardMarkup, KeyboardButton, ReplyKeyboardMarkup

BOT_TOKEN = "9035125765:AAEcPhXqsa9zyt6zYyVOtgtnLl7vM4Ak7xE"
SUPER_ADMIN_ID = 228691998
DATABASE_URL = (
    "postgresql://postgres.nihfwbgsuanhyennbwfm:[_SWhyG!py3J%saxx]@aws-1-ap-southeast-2.pooler.supabase.com:5432/postgres"
)    
bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()


def ```python
   def get_conn():
       return psycopg2.connect(DATABASE_URL)


   def init_db():
       conn = get_conn()
       c = conn.cursor()
       c.execute(
           "CREATE TABLE IF NOT EXISTS users (user_id BIGINT PRIMARY KEY,"
           " full_name TEXT, username TEXT, joined_at TEXT)"
       )
       c.execute(
           "CREATE TABLE IF NOT EXISTS surveys (id TEXT PRIMARY KEY, creator_id"
           " BIGINT, title TEXT, questions TEXT, is_active INTEGER DEFAULT 1,"
           " max_responses INTEGER DEFAULT 0, req_channel TEXT, created_at"
           " TEXT)"
       )
       c.execute(
           "CREATE TABLE IF NOT EXISTS responses (id SERIAL PRIMARY KEY,"
           " survey_id TEXT, user_id BIGINT, user_name TEXT, username TEXT,"
           " answers TEXT, submitted_at TEXT)"
       )
       conn.commit()
       conn.close()
def def save_user(user: types.User):
    conn = get_conn()
    c = conn.cursor()
    c.execute(
        "INSERT INTO users VALUES (%s, %s, %s, %s) ON CONFLICT (user_id) DO"
        " NOTHING",
        (
            user.id,
            user.full_name,
            user.username or "Yo'q",
            datetime.now().strftime("%Y-%m-%d %H:%M"),
        ),
    )
    conn.commit()
    conn.close()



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
            [
                KeyboardButton(text="✍️ Oddiy matn"),
                KeyboardButton(text="🔢 Faqat raqam"),
            ],
            [
                KeyboardButton(text="📱 Telefon raqam"),
                KeyboardButton(text="🔘 Variantli"),
            ],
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
        m = await bot.get_chat_member(chat_id=channel, user_id=user_id)
        return m.status in ["member", "administrator", "creator"]
    except Exception:
        return True


async def send_question(
    message: types.Message, q_obj: dict, num: int, total: int
):
    header = f"❓ **{num}/{total}-savol:** {q_obj['text']}"
    q_type = q_obj["type"]
    if q_type == "phone":
        kb = ReplyKeyboardMarkup(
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
            f"{header}\n_(Tugmani bosing yoki raqam yozing)_",
            parse_mode=None,
            reply_markup=kb,
        )
    elif q_type == "choice":
        kb = ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text=o)] for o in q_obj["options"]],
            resize_keyboard=True,
        )
        await message.answer(
            f"{header}\n_(Variantni tanlang)_",
            parse_mode=None,
            reply_markup=kb,
        )
    elif q_type == "number":
        await message.answer(
            f"{header}\n_(Faqat raqam kiriting)_",
            parse_mode=None,
            reply_markup=types.ReplyKeyboardRemove(),
        )
    else:
        await message.answer(
            header,
            parse_mode=None,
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
            f"👋 Salom, {message.from_user.first_name}!\nSo'rovnoma tuzib,"
            " natijalarni Excel (.xlsx) qilib yuklab oling:",
            reply_markup=main_menu_kb(),
        )
    s_id = command.args.strip()
    conn = get_conn())
    c = conn.cursor()
    c.execute(
        "SELECT title, questions, is_active, max_responses, req_channel FROM"
        " surveys WHERE id = %s",
        (s_id,),
    )
    survey = c.fetchone()
    if not survey:
        conn.close()
        return await message.answer("❌ So'rovnoma topilmadi.")
    title, q_json, active, max_r, req_ch = survey
    if not active:
        conn.close()
        return await message.answer("⏸ So'rovnoma to'xtatilgan.")
    if max_r > 0:
        c.execute("SELECT COUNT(*) FROM responses WHERE survey_id = %s", (s_id,))
        if c.fetchone()[0] >= max_r:
            conn.close()
            return await message.answer(f"🚫 Limit ({max_r} ta) to'lgan!")
    if req_ch and not await check_sub(message.from_user.id, req_ch):
        conn.close()
        b_info = await bot.get_me()
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="📢 A'zo bo'lish",
                        url=f"https://t.me/{req_ch.replace('@', '')}",
                    )
                ],
                [
                    InlineKeyboardButton(
                        text="✅ Tekshirish",
                        url=f"https://t.me/{b_info.username}?start={s_id}",
                    )
                ],
            ]
        )
        return await message.answer(
            f"🔒 Avval **{req_ch}** kanaliga a'zo bo'ling!",
            parse_mode=None,
            reply_markup=kb,
        )
    c.execute(
        "SELECT id FROM responses WHERE survey_id = %s AND user_id = %s",
        (s_id, message.from_user.id),
    )
    if c.fetchone():
        conn.close()
        return await message.answer("⚠️ Siz allaqachon to'ldirgansiz!")
    conn.close()
    qs = json.loads(q_json)
    await state.set_state(FillSurvey.answering)
    await state.update_data(
        survey_id=s_id, title=title, questions=qs, current_q=0, answers=[]
    )
    await send_question(message, qs[0], 1, len(qs))
@dp.message(F.text == "➕ Yangi so'rovnoma")
async def start_create(message: types.Message, state: FSMContext):
    await state.set_state(CreateSurvey.waiting_for_title)
    await message.answer(
        "📌 **So'rovnoma nomini kiriting:**",
        parse_mode=None,
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
            resize_keyboard=True,
        ),
    )


@dp.message(F.text == "❌ Bekor qilish")
async def cancel_all(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer("❌ Bekor qilindi.", reply_markup=main_menu_kb())


@dp.message(CreateSurvey.waiting_for_title)
async def get_title(message: types.Message, state: FSMContext):
    await state.update_data(title=message.text, questions=[])
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        "✅ Endi **1-savol matnini** yozing:",
        parse_mode=None,
        reply_markup=finish_questions_kb(),
    )


@dp.message(CreateSurvey.waiting_for_q_text)
async def get_q_text(message: types.Message, state: FSMContext):
    data = await state.get_data()
    qs = data.get("questions", [])
    if message.text == "✅ Savollarni yakunlash":
        if not qs:
            return await message.answer("⚠️ Kamida 1 ta savol yozing!")
        s_id = str(uuid.uuid4())[:8]
        conn = get_conn())
        c = conn.cursor()
        c.execute(
            "INSERT INTO surveys (id, creator_id, title, questions, created_at)"
            " VALUES (%s, %s, %s, %s, %s)",
            (
                s_id,
                message.from_user.id,
                data["title"],
                json.dumps(qs),
                datetime.now().strftime("%Y-%m-%d %H:%M"),
            ),
        )
        conn.commit()
        conn.close()
        b_info = await bot.get_me()
        await state.clear()
        return await message.answer(
            f"🎉 **Tayyor!**\n📌 {data['title']}\n🔗"
            f" `https://t.me/{b_info.username}?start={s_id}",
            parse_mode=None,
            reply_markup=main_menu_kb(),
        )
    await state.update_data(temp_q=message.text)
    await state.set_state(CreateSurvey.waiting_for_q_type)
    await message.answer("⚙️ Savol turini tanlang:", reply_markup=q_types_kb())
@dp.message(CreateSurvey.waiting_for_q_type)
async def get_q_type(message: types.Message, state: FSMContext):
    t_map = {
        "✍️ Oddiy matn": "text",
        "🔢 Faqat raqam": "number",
        "📱 Telefon raqam": "phone",
        "🔘 Variantli": "choice",
    }
    if message.text not in t_map:
        return await message.answer("⚠️ Tugmalardan tanlang!")
    q_t = t_map[message.text]
    if q_t == "choice":
        await state.set_state(CreateSurvey.waiting_for_q_options)
        return await message.answer(
            "🔘 Variantlarni vergul bilan yozing (Masalan: *Ha, Yo'q*):",
            parse_mode=None,
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
                resize_keyboard=True,
            ),
        )
    data = await state.get_data()
    qs = data["questions"] + [
        {"text": data["temp_q"], "type": q_t, "options": []}
    ]
    await state.update_data(questions=qs)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        f"✅ **{len(qs)}-savol saqlandi!** Keyingisini yozing yoki yakunlang:",
        parse_mode=None,
        reply_markup=finish_questions_kb(),
    )


@dp.message(CreateSurvey.waiting_for_q_options)
async def get_q_opts(message: types.Message, state: FSMContext):
    opts = [o.strip() for o in message.text.split(",") if o.strip()]
    if len(opts) < 2:
        return await message.answer("⚠️ Kamida 2 ta variant yozing!")
    data = await state.get_data()
    qs = data["questions"] + [
        {"text": data["temp_q"], "type": "choice", "options": opts}
    ]
    await state.update_data(questions=qs)
    await state.set_state(CreateSurvey.waiting_for_q_text)
    await message.answer(
        f"✅ **{len(qs)}-savol saqlandi!** Keyingisini yozing yoki yakunlang:",
        parse_mode=None,
        reply_markup=finish_questions_kb(),
    )
@dp.message(FillSurvey.answering)
async def get_answer(message: types.Message, state: FSMContext):
    data = await state.get_data()
    qs, cur, ans = data["questions"], data["current_q"], data["answers"]
    q_obj = qs[cur]
    q_type = q_obj["type"]

    if q_type == "phone":
        val = (
            message.contact.phone_number if message.contact else message.text
        )
        if not val:
            return await message.answer("⚠️ Telefon raqam yuboring!")
    elif q_type == "number":
        if not message.text or not message.text.replace(".", "", 1).isdigit():
            return await message.answer(
                "⚠️ Faqat raqam kiriting (Masalan: 25)!"
            )
        val = message.text
    elif q_type == "choice":
        if message.text not in q_obj["options"]:
            return await message.answer("⚠️ Pastdagi tugmalardan birini bosing!")
        val = message.text
    else:
        if not message.text:
            return await message.answer("⚠️ Matn ko'rinishida javob yozing!")
        val = message.text

    ans.append(val)
    cur += 1
    if cur < len(qs):
        await state.update_data(current_q=cur, answers=ans)
        return await send_question(message, qs[cur], cur + 1, len(qs))

    s_id, title = data["survey_id"], data["title"]
    conn = get_conn())
    c = conn.cursor()
    c.execute(
        "INSERT INTO responses (survey_id, user_id, user_name, username,"
        " answers, submitted_at) VALUES (%s, %s, %s, %s, %s, %s)",
        (
            s_id,
            message.from_user.id,
            message.from_user.full_name,
            message.from_user.username or "Yo'q",
            json.dumps(ans),
            datetime.now().strftime("%Y-%m-%d %H:%M:%s"),
        ),
    )
    c.execute("SELECT creator_id FROM surveys WHERE id = %s", (s_id,))
    cr_row = c.fetchone()
    c.execute("SELECT COUNT(*) FROM responses WHERE survey_id = %s", (s_id,))
    tot = c.fetchone()[0]
    conn.commit()
    conn.close()

    await state.clear()
    await message.answer(
        "✅ **Rahmat! Javoblaringiz qabul qilindi.**",
        parse_mode=None,
        reply_markup=main_menu_kb(),
    )
    if cr_row:
        try:
            await bot.send_message(
                cr_row[0],
                f"🔔 **Yangi javob!**\n📌 {title}\n👤"
                f" {message.from_user.full_name}\n📊 Jami: **{tot} ta**",
                parse_mode=None,
            )
        except Exception:
            pass
@dp.message(F.text == "📋 Mening so'rovnomalarim")
async def my_surveys(message: types.Message):
    conn = get_conn())
    c = conn.cursor()
    c.execute(
        "SELECT id, title, is_active, max_responses, req_channel FROM surveys"
        " WHERE creator_id = %s",
        (message.from_user.id,),
    )
    surveys = c.fetchall()
    if not surveys:
        conn.close()
        return await message.answer("📭 Sizda hali so'rovnomalar yo'q.")
    b_info = await bot.get_me()
    for s_id, title, active, max_r, req_ch in surveys:
        c.execute("SELECT COUNT(*) FROM responses WHERE survey_id = %s", (s_id,))
        cnt = c.fetchone()[0]
        st = "🟢 Faol" if active else "⏸ To'xtatilgan"
        lim = f"{max_r} ta" if max_r > 0 else "Cheksiz"
        ch = req_ch if req_ch else "Yo'q"
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="📥 Excel (.xlsx)", callback_data=f"excel_{s_id}"
                    ),
                    InlineKeyboardButton(
                        text="📊 Statistika", callback_data=f"stat_{s_id}"
                    ),
                ],
                [
                    InlineKeyboardButton(
                        text="👥 Limit", callback_data=f"limit_{s_id}"
                    ),
                    InlineKeyboardButton(
                        text="📢 Kanal ulash", callback_data=f"chan_{s_id}"
                    ),
                ],
                [
                    InlineKeyboardButton(
                        text="⏸/▶️ Holat", callback_data=f"toggle_{s_id}"
                    ),
                    InlineKeyboardButton(
                        text="🗑 O'chirish", callback_data=f"del_{s_id}"
                    ),
                ],
            ]
        )
        await message.answer(
            f"📌 **{title}**\nHolat: {st} | Javoblar: **{cnt} ta**\nLimit:"
            f" {lim} | Kanal: {ch}\n🔗"
            f" `https://t.me/{b_info.username}?start={s_id}",
            parse_mode=None,
            reply_markup=kb,
        )
    conn.close()


@dp.callback_query(F.data.startswith("limit_"))
async def set_limit_start(callback: types.CallbackQuery, state: FSMContext):
    s_id = callback.data.split("_")[1]
    await state.set_state(EditSettings.waiting_for_limit)
    await state.update_data(edit_s_id=s_id)
    await callback.message.answer(
        "👥 Maksimal javoblar sonini yozing (Cheksiz qilish uchun `0`"
        " yozing):",
        parse_mode=None,
    )
    await callback.answer()


@dp.message(EditSettings.waiting_for_limit)
async def save_limit(message: types.Message, state: FSMContext):
    if not message.text.isdigit():
        return await message.answer("⚠️ Faqat raqam kiriting!")
    data = await state.get_data()
    conn = get_conn())
    c = conn.cursor()
    c.execute(
        "UPDATE surveys SET max_responses = %s WHERE id = %s",
        (int(message.text), data["edit_s_id"]),
    )
    conn.commit()
    conn.close()
    await state.clear()
    await message.answer("✅ Limit saqlandi!", reply_markup=main_menu_kb())


@dp.callback_query(F.data.startswith("chan_"))
async def set_chan_start(callback: types.CallbackQuery, state: FSMContext):
    s_id = callback.data.split("_")[1]
    await state.set_state(EditSettings.waiting_for_channel)
    await state.update_data(edit_s_id=s_id)
    await callback.message.answer(
        "📢 Kanal username'ini yozing (Masalan: `@kanal_nomi`).\n⚠️ Botni o'sha"
        " kanalga **admin** qiling!\n_(O'chirish uchun `0` yozing)_",
        parse_mode=None,
    )
    await callback.answer()


@dp.message(EditSettings.waiting_for_channel)
async def save_chan(message: types.Message, state: FSMContext):
    val = None if message.text.strip() == "0" else message.text.strip()
    if val and not val.startswith("@"):
        return await message.answer(
            "⚠️ Kanal nomi `@` bilan boshlanishi kerak!"
        )
    data = await state.get_data()
    conn = get_conn())
    c = conn.cursor()
    c.execute(
        "UPDATE surveys SET req_channel = %s WHERE id = %s",
        (val, data["edit_s_id"]),
    )
    conn.commit()
    conn.close()
    await state.clear()
    await message.answer(
        "✅ Kanal sozlamasi saqlandi!", reply_markup=main_menu_kb()
    )
@dp.callback_query(F.data.startswith("stat_"))
async def show_stats(callback: types.CallbackQuery):
    s_id = callback.data.split("_")[1]
    conn = get_conn())
    c = conn.cursor()
    c.execute("SELECT title, questions FROM surveys WHERE id = %s", (s_id,))
    survey = c.fetchone()
    c.execute("SELECT answers FROM responses WHERE survey_id = %s", (s_id,))
    rows = c.fetchall()
    conn.close()
    if not rows:
        return await callback.answer("⚠️ Hali javoblar yo'q!", show_alert=True)
    title, qs = survey[0], json.loads(survey[1])
    all_ans = [json.loads(r[0]) for r in rows]
    text = f"📊 **{title}** — Jami: {len(rows)} ta javob\n\n"
    for i, q in enumerate(qs):
        if q["type"] == "choice":
            text += f"❓ *{q['text']}:*\n"
            for opt in q["options"]:
                cnt = sum(1 for a in all_ans if len(a) > i and a[i] == opt)
                pct = round((cnt / len(rows)) * 100, 1)
                text += f"  • {opt}: **{cnt} ta** ({pct}%)\n"
            text += "\n"
    await callback.message.answer(text, parse_mode=None)
    await callback.answer()


@dp.callback_query(F.data.startswith("excel_"))
async def export_excel(callback: types.CallbackQuery):
    s_id = callback.data.split("_")[1]
    conn = get_conn())
    c = conn.cursor()
    c.execute("SELECT title, questions FROM surveys WHERE id = %s", (s_id,))
    survey = c.fetchone()
    c.execute(
        "SELECT user_name, username, answers, submitted_at FROM responses WHERE"
        " survey_id = %s",
        (s_id,),
    )
    rows = c.fetchall()
    conn.close()
    if not rows:
        return await callback.answer("⚠️ Hali javoblar yo'q!", show_alert=True)

    await callback.answer("⏳ Excel tayyorlanmoqda...")
    title, qs = survey[0], json.loads(survey[1])
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Natijalar"

    headers = ["№", "Telegram Ism", "Username", "Topshirilgan vaqt"] + [
        q["text"] for q in qs
    ]
    ws.append(headers)
    ws.auto_filter.ref = ws.dimensions

    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    h_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    z_fill = PatternFill(
        start_color="F2F6FA", end_color="F2F6FA", fill_type="solid"
    )

    for cell in ws[1]:
        cell.fill = h_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for idx, (u_name, u_user, ans_j, sub_t) in enumerate(rows, 1):
        r_data = [
            idx,
            u_name,
            f"@{u_user}" if u_user != "Yo'q" else "-",
            sub_t,
        ] + json.loads(ans_j)
        ws.append(r_data)
        for cell in ws[idx + 1]:
            cell.border = border
            if idx % 2 == 0:
                cell.fill = z_fill

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 5, 50)

    fname = f"Natija_{s_id}.xlsx"
    wb.save(fname)
    await callback.message.answer_document(
        FSInputFile(fname), caption=f"📊 **{title}** ({len(rows)} ta javob)"
    )
    os.remove(fname)
@dp.callback_query(F.data.startswith("toggle_"))
async def toggle_survey(callback: types.CallbackQuery):
    s_id = callback.data.split("_")[1]
    conn = get_conn())
    c = conn.cursor()
    c.execute("SELECT is_active FROM surveys WHERE id = %s", (s_id,))
    row = c.fetchone()
    if row:
        c.execute(
            "UPDATE surveys SET is_active = %s WHERE id = %s",
            (0 if row[0] else 1, s_id),
        )
        conn.commit()
        await callback.answer("Holat o'zgartirildi!", show_alert=True)
        await callback.message.delete()
    conn.close()


@dp.callback_query(F.data.startswith("del_"))
async def delete_survey(callback: types.CallbackQuery):
    s_id = callback.data.split("_")[1]
    conn = get_conn())
    c = conn.cursor()
    c.execute("DELETE FROM surveys WHERE id = %s", (s_id,))
    c.execute("DELETE FROM responses WHERE survey_id = %s", (s_id,))
    conn.commit()
    conn.close()
    await callback.answer("🗑 O'chirildi!", show_alert=True)
    await callback.message.delete()


@dp.message(Command("admin"))
async def admin_panel(message: types.Message):
    if message.from_user.id != SUPER_ADMIN_ID:
        return
    conn = get_conn())
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM users")
    u_cnt = c.fetchone()[0]
    c.execute("SELECT COUNT(*) FROM surveys")
    s_cnt = c.fetchone()[0]
    c.execute("SELECT COUNT(*) FROM responses")
    r_cnt = c.fetchone()[0]
    conn.close()
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📨 Ommaviy xabar yuborish", callback_data="broadcast"
                )
            ]
        ]
    )
    await message.answer(
        f"👑 **Super Admin Panel**\n\n👥 Foydalanuvchilar: **{u_cnt} ta**\n📋"
        f" So'rovnomalar: **{s_cnt} ta**\n📝 Jami javoblar: **{r_cnt} ta**",
        parse_mode=None,
        reply_markup=kb,
    )


@dp.callback_query(F.data == "broadcast")
async def start_broadcast(callback: types.CallbackQuery, state: FSMContext):
    if callback.from_user.id != SUPER_ADMIN_ID:
        return
    await state.set_state(AdminBroadcast.waiting_for_msg)
    await callback.message.answer(
        "📨 Barcha foydalanuvchilarga yuboriladigan xabarni yozing:"
    )
    await callback.answer()


@dp.message(AdminBroadcast.waiting_for_msg)
async def send_broadcast(message: types.Message, state: FSMContext):
    conn = get_conn())
    c = conn.cursor()
    c.execute("SELECT user_id FROM users")
    users = c.fetchall()
    conn.close()
    await state.clear()
    sent = 0
    for (u_id,) in users:
        try:
            await message.copy_to(u_id)
            sent += 1
        except Exception:
            pass
    await message.answer(
        f"✅ Xabar **{sent} ta** foydalanuvchiga yuborildi!",
        parse_mode=None,
        reply_markup=main_menu_kb(),
    )


from aiohttp import web


async def handle(request):
    return web.Response(text="Bot 24/7 ishlayapti!")


async def main():
    init_db()
    app = web.Application()
    app.router.add_get("/", handle)
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.environ.get("PORT", 8080))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()
    print(f"Bot {port}-portda ishga tushdi...")
    await bot.delete_webhook(drop_pending_updates=True)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
