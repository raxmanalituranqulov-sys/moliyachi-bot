"""Moliyachi Telegram bot: kirim-chiqim nazorati va oylik hisobotlar."""
import asyncio
import hashlib
import html
import io
import logging
import os
import re
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation, localcontext
from zoneinfo import ZoneInfo

import aiohttp
from aiohttp import web
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from aiogram import Bot, Dispatcher, F, Router
from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application
from aiogram.client.default import DefaultBotProperties
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from dotenv import load_dotenv

import db

load_dotenv()
def _clean_token(raw: str) -> str:
    """Bo'sh joy, qo'shtirnoq yoki 'BOT_TOKEN=' qo'shimchasi qolib ketgan bo'lsa tozalaydi."""
    m = re.search(r"\d{5,}:[A-Za-z0-9_-]{30,}", raw or "")
    return m.group(0) if m else (raw or "").strip()


TOKEN = _clean_token(os.getenv("BOT_TOKEN", ""))
try:
    TZ = ZoneInfo(os.getenv("TIMEZONE", "Asia/Tashkent"))
except Exception:  # tzdata o'rnatilmagan bo'lsa — Toshkent vaqti (UTC+5)
    TZ = timezone(timedelta(hours=5))

KIRIM_CATS = ["Yangi ish tushumi", "Yangi ishdan tushum", "Eski ish tushumi", "Topasyomka tushumi"]
CHIQIM_CATS = [
    "Taksi",
    "Abet",
    "Nurbek aka",
    "Arizalar",
    "Direktor oylik",
    "Kadastr harajatlari",
    "Reklama harajatlari",
    "Oylik ish haqi avans",
    "Oylik ish haqi qolgan qismi",
]
OLCHOVCHILAR_CATS = [
    "Turankulov Ermaxan",
    "Normirzayev Nodirbek",
    "Ergashev Azamatjon",
    "Anvarov Akrom",
]
_OLD_OLCH_SET = {"O'lchovchi 1 Nodir aka", "O'lchovchi 2 Azamat aka", "O'lchovchi 3 Akrom aka"}
CHIZUVCHILAR_CATS = [
    "Asosiy chizuvchi 1 Avazov Samandar",
    "Chizuvchi 2 Ergashev Azamatjon",
    "Chizuvchi 3 Gofurjonov Azizjon",
    "Chizuvchi 4 Ismatov Shohrux",
    "Chizuvchi 5 Mamasoliyev Azimjon",
    "Chizuvchi 6 Mirsodiqov Mirzohid",
    "Chizuvchi 7 Normirzayev Asilbek",
    "Chizuvchi 8 Orifjonov Temurmalik",
    "Chizuvchi 9 Sodiqjonov Asadbek",
    "Chizuvchi 10 Temiraliyev Sirajiddin",
    "Chizuvchi 11 Yusufjanov Fayoz",
]
OYLAR = ["Yanvar", "Fevral", "Mart", "Aprel", "May", "Iyun", "Iyul",
         "Avgust", "Sentabr", "Oktabr", "Noyabr", "Dekabr"]

BTN_KIRIM = "➕ Kirim"
BTN_CHIQIM = "🔴 Chiqim"
BTN_ASOSIY = "📋 Asosiy"
BTN_HISOB = "📊 Hisob"
BTN_OLCHOVCHILAR = "📏 O'lchovchilar"
BTN_CHIZUVCHILAR = "✏️ Chizuvchilar"
BTN_TUSHUM = "💵 Tushum"
BTN_BALANS = "💰 Balans"
BTN_HISOBOT = "📅 Oylik hisobot"
BTN_OXIRGI = "📜 Oxirgi amallar"
BTN_ARXIV = "🗂 Oylar arxivi"
BTN_EXCEL = "📥 Excel yuklash"

MENU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text=BTN_ASOSIY), KeyboardButton(text=BTN_HISOB)],
        [KeyboardButton(text=BTN_TUSHUM), KeyboardButton(text=BTN_CHIQIM)],
        [KeyboardButton(text=BTN_OLCHOVCHILAR), KeyboardButton(text=BTN_CHIZUVCHILAR)],
        [KeyboardButton(text=BTN_BALANS), KeyboardButton(text=BTN_HISOBOT)],
        [KeyboardButton(text=BTN_ARXIV), KeyboardButton(text=BTN_EXCEL)],
    ],
    resize_keyboard=True,
)

MENU_BUTTONS = {
    BTN_ASOSIY, BTN_HISOB, BTN_OLCHOVCHILAR, BTN_CHIZUVCHILAR,
    BTN_TUSHUM, BTN_CHIQIM, BTN_BALANS, BTN_HISOBOT, BTN_ARXIV, BTN_EXCEL,
}

router = Router()


class AddTx(StatesGroup):
    category = State()
    amount = State()
    note = State()


class AsosiyState(StatesGroup):
    sana = State()
    ish = State()


class YangiIshState(StatesGroup):
    mijoz_tel = State()
    kelishilgan_summa = State()
    avans_summa = State()
    mijoz_fio = State()
    adres_arentir = State()
    chizuvchi = State()
    olchovchi = State()
    olchovchi_summa = State()
    olchovchi_avans = State()
    ish_beruvchi = State()


# ---------- Yordamchi funksiyalar ----------

def now_str() -> str:
    return datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")


def current_month() -> str:
    return datetime.now(TZ).strftime("%Y-%m")


def shift_month(month: str, delta: int) -> str:
    y, m = map(int, month.split("-"))
    idx = y * 12 + (m - 1) + delta
    return f"{idx // 12:04d}-{idx % 12 + 1:02d}"


def month_title(month: str) -> str:
    y, m = month.split("-")
    return f"{OYLAR[int(m) - 1]} {y}"


def money(v) -> str:
    s = f"{v:,.0f}".replace(",", " ")
    return f"{s} so'm"


_AMOUNT_SUFFIXES = (
    ("trillion", Decimal("1000000000000")),
    ("trln", Decimal("1000000000000")),
    ("milliard", Decimal("1000000000")),
    ("mlrd", Decimal("1000000000")),
    ("million", Decimal("1000000")),
    ("mln", Decimal("1000000")),
    ("ming", Decimal("1000")),
    ("k", Decimal("1000")),
)


def parse_amount(text: str, allow_zero: bool = False):
    """'50000', '50 000', '50k', '50 ming', '1.5mln', '2mlrd', '1trln' kabi yozuvlarni tushunadi."""
    t = re.sub(r"\s+", "", (text or "").lower())
    t = t.replace("’", "'").replace("‘", "'").replace("`", "'").replace(",", "")
    for suffix in ("so'm", "som", "sum", "сум"):
        t = t.removesuffix(suffix)
    t = t.rstrip(".")
    mult = Decimal(1)
    for suf, factor in _AMOUNT_SUFFIXES:
        if t.endswith(suf):
            mult, t = factor, t[:-len(suf)]
            break
    t = t.rstrip(".")
    try:
        with localcontext() as ctx:
            ctx.prec = max(100, len(t) + 20)
            value = Decimal(t) * mult
    except (InvalidOperation, ValueError):
        return None
    if not value.is_finite() or value < 0 or (value == 0 and not allow_zero):
        return None
    return value


def cats_for(tx_type: str):
    return KIRIM_CATS if tx_type == "kirim" else CHIQIM_CATS


def category_kb(tx_type: str) -> InlineKeyboardMarkup:
    cats = cats_for(tx_type)
    rows, row = [], []
    for i, name in enumerate(cats):
        btn = InlineKeyboardButton(text=name, callback_data=f"cat:{i}")
        if len(name) > 14 or len(cats) <= 4:
            if row:
                rows.append(row)
                row = []
            rows.append([btn])
        else:
            row.append(btn)
            if len(row) == 2:
                rows.append(row)
                row = []
    if row:
        rows.append(row)
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def list_kb(cats, prefix: str) -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton(text=name, callback_data=f"{prefix}:{i}")]
        for i, name in enumerate(cats)
    ]
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


AMOUNT_KB = InlineKeyboardMarkup(inline_keyboard=[[
    InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:cats"),
]])

SKIP_KB = InlineKeyboardMarkup(inline_keyboard=[
    [InlineKeyboardButton(text="⏭ Izohsiz saqlash", callback_data="skipnote")],
    [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:amount")],
])


def build_report(user_id: int, month: str) -> str:
    rows = db.month_by_category(user_id, month)
    kirim = sum(r["total"] for r in rows if r["type"] == "kirim")
    chiqim = sum(r["total"] for r in rows if r["type"] == "chiqim")
    sof = kirim - chiqim

    lines = [f"📅 <b>{month_title(month)} hisoboti</b>", ""]
    if not rows:
        lines.append("Bu oyda hech qanday amal yo'q.")
        return "\n".join(lines)

    lines += [
        f"🟢 Kirim: <b>{money(kirim)}</b>",
        f"🔴 Chiqim: <b>{money(chiqim)}</b>",
        f"{'✅' if sof >= 0 else '⚠️'} Sof qoldiq: <b>{money(sof)}</b>",
    ]
    if kirim > 0:
        lines.append(f"📈 Tejash darajasi: {sof / kirim * 100:.0f}%")

    for tx_type, title, total in (("kirim", "Kirim manbalari", kirim),
                                  ("chiqim", "Xarajatlar", chiqim)):
        part = [r for r in rows if r["type"] == tx_type]
        if not part:
            continue
        lines += ["", f"<b>{title}:</b>"]
        for r in part:
            pct = r["total"] / total * 100 if total else 0
            lines.append(
                f"• {html.escape(r['category'])} — {money(r['total'])} "
                f"({pct:.0f}%, {r['cnt']} ta)"
            )
    return "\n".join(lines)


def report_kb(month: str) -> InlineKeyboardMarkup:
    nav = [InlineKeyboardButton(text="◀️ Oldingi", callback_data=f"rep:{shift_month(month, -1)}")]
    if month < current_month():
        nav.append(InlineKeyboardButton(text="Keyingi ▶️", callback_data=f"rep:{shift_month(month, 1)}"))
    return InlineKeyboardMarkup(inline_keyboard=[
        nav,
        [InlineKeyboardButton(text="📥 Shu oyni Excel yuklab olish", callback_data=f"xlsx:{month}")],
        [InlineKeyboardButton(text="📥 Barcha ma'lumotlarni Excel yuklab olish", callback_data="xlsx:all")],
        [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")],
    ])


def save_tx(user_id, tx_type, amount, category, note):
    tx_id = db.add_transaction(user_id, tx_type, amount, category, note, now_str())
    kirim, chiqim = db.balance(user_id)
    icon = "🟢" if tx_type == "kirim" else "🔴"
    text = (
        f"{icon} <b>Saqlandi</b> (#{tx_id})\n"
        f"Turi: {'Tushum' if tx_type == 'kirim' else 'Chiqim'}\n"
        f"Bo'lim: {html.escape(category)}\n"
        f"Summa: {money(amount)}\n"
    )
    if note:
        text += f"Izoh: {html.escape(note)}\n"
    text += f"\n💰 Joriy balans: <b>{money(kirim - chiqim)}</b>"
    return text


# ---------- Buyruqlar ----------

@router.message(CommandStart())
async def cmd_start(msg: Message, state: FSMContext):
    await state.clear()
    db.add_user(msg.from_user.id, msg.from_user.full_name, now_str())
    await msg.answer(
        f"Assalomu alaykum, {html.escape(msg.from_user.first_name)}! 👋\n\n"
        "Men sizning shaxsiy <b>moliyachi</b> botingizman. "
        "Kirim va chiqimlaringizni yozib boraman, har oy hisobot tayyorlayman.\n\n"
        "<b>Tez kiritish:</b>\n"
        "<code>+5000000 maosh</code> — kirim\n"
        "<code>-25000 transport taksi</code> — chiqim\n"
        "<code>-50k oziq-ovqat</code> — 50 000 so'm\n\n"
        "Yoki pastdagi tugmalardan foydalaning 👇",
        reply_markup=MENU,
    )


@router.message(Command("help"))
async def cmd_help(msg: Message):
    await msg.answer(
        "<b>Buyruqlar:</b>\n"
        "/start — bosh menyu\n"
        "/hisobot — joriy oy hisoboti\n"
        "/hisobot 2026-10 — tanlangan oy hisoboti\n"
        "/arxiv — barcha oylar jamlanmasi\n"
        "/excel — barcha ma'lumotlarni Excel (.xlsx) yuklab olish\n"
        "/ortga — bosh menyuga qaytish\n"
        "/ochir 15 — #15 raqamli amalni o'chirish\n"
        "/bekor — joriy kiritishni bekor qilish\n\n"
        "<b>Tez kiritish:</b> <code>+summa kategoriya izoh</code> yoki "
        "<code>-summa kategoriya izoh</code>",
        reply_markup=MENU,
    )


@router.message(Command("bekor"))
@router.message(Command("ortga"))
@router.message(F.text.casefold() == "ortga")
async def cmd_cancel(msg: Message, state: FSMContext):
    await state.clear()
    await msg.answer("🏠 Bosh menyu.", reply_markup=MENU)


@router.callback_query(F.data == "cancel")
async def cb_cancel(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    await cb.message.edit_text("❌ Bekor qilindi.")
    await cb.answer()


def _cats_screen(group: str) -> tuple[str, InlineKeyboardMarkup]:
    if group == "olch":
        return "📏 <b>O'lchovchilar</b> — kerakli o'lchovchini tanlang:", list_kb(OLCHOVCHILAR_CATS, "olch")
    if group == "chiz":
        return "✏️ <b>Chizuvchilar</b> — kerakli chizuvchini tanlang:", list_kb(CHIZUVCHILAR_CATS, "chiz")
    if group == "tushum":
        return "💵 Tushum — bo'limni tanlang:", category_kb("kirim")
    return "🔴 Chiqim — bo'limni tanlang:", category_kb("chiqim")


@router.callback_query(F.data.startswith("back:"))
async def cb_back(cb: CallbackQuery, state: FSMContext):
    dest = cb.data.split(":", 1)[1]
    if dest == "menu":
        await state.clear()
        await cb.message.edit_text("🏠 Bosh menyuga qaytildi.")
    elif dest == "asosiy":
        await state.clear()
        await cb.message.edit_text("📋 <b>Asosiy bo'limi</b>\n\nKerakli bandni tanlang:", reply_markup=ASOSIY_KB)
    elif dest == "tushum":
        await state.clear()
        await state.update_data(tx_type="kirim", group="tushum")
        await state.set_state(AddTx.category)
        title, kb = _cats_screen("tushum")
        await cb.message.edit_text(title, reply_markup=kb)
    elif dest == "cats":
        data = await state.get_data()
        group = data.get("group") or ("tushum" if data.get("tx_type") == "kirim" else "chiqim")
        await state.set_state(AddTx.category)
        title, kb = _cats_screen(group)
        await cb.message.edit_text(title, reply_markup=kb)
    elif dest == "amount":
        data = await state.get_data()
        category = data.get("category", "")
        await state.set_state(AddTx.amount)
        await cb.message.edit_text(
            f"Bo'lim: <b>{html.escape(category)}</b>\n\n"
            "Summani kiriting (masalan: <code>150000</code>, <code>150k</code>, <code>1.2mln</code>):",
            reply_markup=AMOUNT_KB,
        )
    await cb.answer()


# ---------- Bosqichma-bosqich kiritish ----------

@router.message(F.text.in_({BTN_KIRIM, BTN_TUSHUM, BTN_CHIQIM}))
async def start_add(msg: Message, state: FSMContext):
    tx_type = "kirim" if msg.text in {BTN_KIRIM, BTN_TUSHUM} else "chiqim"
    group = "tushum" if tx_type == "kirim" else "chiqim"
    await state.clear()
    await state.update_data(tx_type=tx_type, group=group)
    await state.set_state(AddTx.category)
    title, kb = _cats_screen(group)
    await msg.answer(title, reply_markup=kb)


@router.message(F.text.in_({BTN_OLCHOVCHILAR, BTN_CHIZUVCHILAR}))
async def start_worker_chiqim(msg: Message, state: FSMContext):
    group = "olch" if msg.text == BTN_OLCHOVCHILAR else "chiz"
    await state.clear()
    await state.update_data(tx_type="chiqim", group=group)
    await state.set_state(AddTx.category)
    title, kb = _cats_screen(group)
    await msg.answer(title, reply_markup=kb)


@router.callback_query(AddTx.category, F.data.startswith(("cat:", "olch:", "chiz:")))
async def pick_category(cb: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    prefix, idx = cb.data.split(":", 1)
    if prefix == "olch":
        cats = OLCHOVCHILAR_CATS
    elif prefix == "chiz":
        cats = CHIZUVCHILAR_CATS
    else:
        cats = cats_for(data["tx_type"])
    category = cats[int(idx)]
    if prefix == "cat" and data.get("tx_type") == "kirim" and category == "Yangi ish tushumi":
        await state.clear()
        await cb.message.edit_text("🆕 <b>Yangi ish tushumi</b>\n\nKerakli bandni tanlang:", reply_markup=YANGI_ISH_KB)
        await cb.answer()
        return
    await state.update_data(category=category)
    await state.set_state(AddTx.amount)
    await cb.message.edit_text(
        f"Bo'lim: <b>{html.escape(category)}</b>\n\n"
        "Summani kiriting (masalan: <code>150000</code>, <code>150k</code>, <code>1.2mln</code>):",
        reply_markup=AMOUNT_KB,
    )
    await cb.answer()


ASOSIY_KB = InlineKeyboardMarkup(inline_keyboard=[
    [
        InlineKeyboardButton(text="📅 Sana", callback_data="asosiy:sana"),
        InlineKeyboardButton(text="📝 Ish nomi / izoh", callback_data="asosiy:ish"),
    ],
    [
        InlineKeyboardButton(text="📜 Saqlanganlar", callback_data="asosiy:list"),
        InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu"),
    ],
])


def sana_kb() -> InlineKeyboardMarkup:
    today = datetime.now(TZ).strftime("%Y-%m-%d")
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"📆 Bugun ({today})", callback_data="asosiy:today")],
        [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:asosiy")],
    ])


ISH_KB = InlineKeyboardMarkup(inline_keyboard=[[
    InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:asosiy"),
]])


@router.message(F.text == BTN_ASOSIY)
async def show_asosiy(msg: Message, state: FSMContext):
    await state.clear()
    await msg.answer(
        "📋 <b>Asosiy bo'limi</b>\n\nKerakli bandni tanlang:",
        reply_markup=ASOSIY_KB,
    )


@router.callback_query(F.data == "asosiy:sana")
async def asosiy_pick_sana(cb: CallbackQuery, state: FSMContext):
    await state.set_state(AsosiyState.sana)
    await cb.message.edit_text(
        "📅 <b>Sanani kiriting</b> (masalan: <code>2026-12-04</code> yoki <code>04.12.2026</code>):",
        reply_markup=sana_kb(),
    )
    await cb.answer()


@router.callback_query(F.data == "asosiy:ish")
async def asosiy_pick_ish(cb: CallbackQuery, state: FSMContext):
    await state.set_state(AsosiyState.ish)
    await cb.message.edit_text(
        "📝 <b>Ish nomi / izohni</b> yozing:",
        reply_markup=ISH_KB,
    )
    await cb.answer()


@router.callback_query(F.data == "asosiy:list")
async def asosiy_list(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    back_kb = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:asosiy")
    ]])
    rows = db.recent_asosiy(cb.from_user.id, 10)
    if not rows:
        await cb.message.edit_text(
            "📋 <b>Asosiy bo'limi</b>\n\nHali hech narsa saqlanmagan.",
            reply_markup=back_kb,
        )
        await cb.answer()
        return
    lines = ["📋 <b>Asosiy — oxirgi saqlanganlar:</b>", ""]
    for r in rows:
        label = "📅 Sana" if r["kind"] == "sana" else "📝 Ish nomi / izoh"
        lines.append(f"• <b>#{r['id']}</b> {label}: {html.escape(r['value'])}")
    await cb.message.edit_text("\n".join(lines), reply_markup=back_kb)
    await cb.answer()


@router.callback_query(AsosiyState.sana, F.data == "asosiy:today")
async def asosiy_save_today(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    today = datetime.now(TZ).strftime("%Y-%m-%d")
    entry_id = db.add_asosiy(cb.from_user.id, "sana", today, now_str())
    await cb.message.edit_text(
        f"✅ <b>Sana saqlandi</b> (#{entry_id}): <b>{today}</b>\n\n"
        "Yana band tanlashingiz mumkin:",
        reply_markup=ASOSIY_KB,
    )
    await cb.answer()


YANGI_ISH_KB = InlineKeyboardMarkup(inline_keyboard=[
    [InlineKeyboardButton(text="➕ Yangi ish kiritish", callback_data="yi:new")],
    [InlineKeyboardButton(text="📋 Ishlar ro'yxati", callback_data="yi:list")],
    [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:tushum")],
])


def _yi_kb(back_cb: str, zero_cb: str | None = None) -> InlineKeyboardMarkup:
    rows = [[InlineKeyboardButton(text="0️⃣ 0 so'm", callback_data=zero_cb)]] if zero_cb else []
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data=back_cb)])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _yi_chiz_kb() -> InlineKeyboardMarkup:
    rows = [[InlineKeyboardButton(text=c, callback_data=f"yi:chiz:{i}")] for i, c in enumerate(CHIZUVCHILAR_CATS)]
    rows.append([InlineKeyboardButton(text="⏭ Hali belgilanmagan", callback_data="yi:chiz:none")])
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="yi:back:adres")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _yi_olch_kb() -> InlineKeyboardMarkup:
    rows = [[InlineKeyboardButton(text=c, callback_data=f"yi:olch:{i}")] for i, c in enumerate(OLCHOVCHILAR_CATS)]
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="yi:back:chiz")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _yi_step_ui(step: str, data: dict):
    if step == "tel":
        return (
            YangiIshState.mijoz_tel,
            "1/10. 📱 <b>Mijoz telefon raqamini</b> kiriting (masalan: <code>+998901234567</code>):",
            _yi_kb("yi:menu"),
        )
    if step == "kelishilgan":
        return (
            YangiIshState.kelishilgan_summa,
            "2/10. 💰 <b>Umumiy kelishilgan summani</b> kiriting (masalan: <code>5mln</code>, <code>5000000</code>):",
            _yi_kb("yi:back:tel"),
        )
    if step == "avans":
        return (
            YangiIshState.avans_summa,
            "3/10. 💵 <b>Avans summasini</b> kiriting (avans bo'lmasa <code>0 so'm</code> tugmasini bosing):",
            _yi_kb("yi:back:kelishilgan", "yi:zero:avans"),
        )
    if step == "fio":
        qoldiq = Decimal(str(data["mijoz_qoldiq"]))
        return (
            YangiIshState.mijoz_fio,
            f"📊 Mijoz qoldig'i: <b>{money(qoldiq)}</b>\n\n"
            "4/10. 👤 <b>Mijoz ism familiyasini</b> kiriting:",
            _yi_kb("yi:back:avans"),
        )
    if step == "adres":
        return (
            YangiIshState.adres_arentir,
            "5/10. 📍 <b>Adres va arentirni</b> kiriting:",
            _yi_kb("yi:back:fio"),
        )
    if step == "chiz":
        return (
            YangiIshState.chizuvchi,
            "6/10. ✏️ <b>Kim chizganligini</b> tanlang (yoki ismini yozing):",
            _yi_chiz_kb(),
        )
    if step == "olch":
        return (
            YangiIshState.olchovchi,
            "7/10. 📏 <b>O'lchovchini</b> tanlang:",
            _yi_olch_kb(),
        )
    if step == "olch_summa":
        return (
            YangiIshState.olchovchi_summa,
            f"O'lchovchi: <b>{html.escape(data['olchovchi'])}</b>\n\n"
            "8/10. 📏 <b>O'lchovchi umumiy summasini</b> kiriting:",
            _yi_kb("yi:back:olch", "yi:zero:olch_summa"),
        )
    if step == "olch_avans":
        return (
            YangiIshState.olchovchi_avans,
            "9/10. 💸 <b>O'lchovchiga berilgan avans summasini</b> kiriting:",
            _yi_kb("yi:back:olch_summa", "yi:zero:olch_avans"),
        )
    astatka = Decimal(str(data["olchovchi_astatka"]))
    return (
        YangiIshState.ish_beruvchi,
        f"📊 O'lchovchi astatkasi: <b>{money(astatka)}</b>\n\n"
        "10/10. 🤝 <b>Ish kim tomonidan berilganligini</b> kiriting:",
        _yi_kb("yi:back:olch_avans"),
    )


def _format_yangi_ish(r: dict) -> str:
    return (
        f"🆕 <b>Yangi ish #{r['id']}</b> ({r['created_at'][:16]})\n\n"
        f"👤 Mijoz: <b>{html.escape(r['mijoz_fio'])}</b>\n"
        f"📱 Telefon: <code>{html.escape(r['mijoz_tel'])}</code>\n"
        f"📍 Adres / arentir: {html.escape(r['adres_arentir'])}\n\n"
        f"💰 Kelishilgan summa: <b>{money(r['kelishilgan_summa'])}</b>\n"
        f"💵 Mijoz avans: <b>{money(r['avans_summa'])}</b>\n"
        f"📌 Mijoz qoldiq: <b>{money(r['mijoz_qoldiq'])}</b>\n\n"
        f"✏️ Chizuvchi: {html.escape(r['chizuvchi'])}\n"
        f"📏 O'lchovchi: {html.escape(r['olchovchi'])}\n"
        f"📏 O'lchovchi summa: <b>{money(r['olchovchi_summa'])}</b>\n"
        f"💸 O'lchovchi avans: <b>{money(r['olchovchi_avans'])}</b>\n"
        f"📌 O'lchovchi astatka: <b>{money(r['olchovchi_astatka'])}</b>\n\n"
        f"🤝 Ish kimdan: <b>{html.escape(r['ish_beruvchi'])}</b>"
    )


@router.callback_query(F.data == "yi:menu")
async def yi_menu(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    await cb.message.edit_text("🆕 <b>Yangi ish tushumi</b>\n\nKerakli bandni tanlang:", reply_markup=YANGI_ISH_KB)
    await cb.answer()


@router.callback_query(F.data == "yi:new")
async def yi_start(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    st, text, kb = _yi_step_ui("tel", {})
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.callback_query(F.data == "yi:list")
async def yi_list(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    rows = db.recent_yangi_ish(cb.from_user.id, 10)
    back_kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="⬅️ Ortga", callback_data="yi:menu")]])
    if not rows:
        await cb.message.edit_text("🆕 <b>Ishlar ro'yxati</b>\n\nHali yangi ish kiritilmagan.", reply_markup=back_kb)
        await cb.answer()
        return
    lines = ["🆕 <b>Oxirgi yangi ishlar:</b>", ""]
    btns = []
    for r in rows:
        lines.append(
            f"• <b>#{r['id']}</b> {html.escape(r['mijoz_fio'])} ({html.escape(r['mijoz_tel'])})\n"
            f"   Kelishilgan: {money(r['kelishilgan_summa'])} | Qoldiq: <b>{money(r['mijoz_qoldiq'])}</b>\n"
            f"   O'lchovchi: {html.escape(r['olchovchi'])} (astatka: {money(r['olchovchi_astatka'])})"
        )
        btns.append([InlineKeyboardButton(text=f"📄 #{r['id']} — {r['mijoz_fio'][:22]}", callback_data=f"yi:view:{r['id']}")])
    btns.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="yi:menu")])
    await cb.message.edit_text("\n".join(lines), reply_markup=InlineKeyboardMarkup(inline_keyboard=btns))
    await cb.answer()


@router.callback_query(F.data.startswith("yi:view:"))
async def yi_view(cb: CallbackQuery):
    job_id = int(cb.data.split(":")[2])
    r = db.get_yangi_ish(cb.from_user.id, job_id)
    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="⬅️ Ortga", callback_data="yi:list")]])
    if not r:
        await cb.answer("Topilmadi", show_alert=True)
        return
    await cb.message.edit_text(_format_yangi_ish(r), reply_markup=kb)
    await cb.answer()


@router.callback_query(F.data.startswith("yi:back:"))
async def yi_back(cb: CallbackQuery, state: FSMContext):
    step = cb.data.split(":")[2]
    data = await state.get_data()
    st, text, kb = _yi_step_ui(step, data)
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(StateFilter(AddTx, AsosiyState, YangiIshState), F.text.in_(MENU_BUTTONS))
async def interrupted(msg: Message, state: FSMContext):
    await state.clear()
    await msg.answer("Kiritish bekor qilindi. Tugmani qaytadan bosing.", reply_markup=MENU)


@router.message(AsosiyState.sana)
async def asosiy_enter_sana(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:100]
    if not val:
        await msg.answer("⚠️ Sanani yozing. Masalan: <code>2026-12-04</code>")
        return
    await state.clear()
    entry_id = db.add_asosiy(msg.from_user.id, "sana", val, now_str())
    await msg.answer(
        f"✅ <b>Sana saqlandi</b> (#{entry_id}): <b>{html.escape(val)}</b>",
        reply_markup=ASOSIY_KB,
    )


@router.message(AsosiyState.ish)
async def asosiy_enter_ish(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:300]
    if not val:
        await msg.answer("⚠️ Ish nomi yoki izohni yozing.")
        return
    await state.clear()
    entry_id = db.add_asosiy(msg.from_user.id, "ish", val, now_str())
    await msg.answer(
        f"✅ <b>Ish nomi / izoh saqlandi</b> (#{entry_id}): <b>{html.escape(val)}</b>",
        reply_markup=ASOSIY_KB,
    )


@router.message(YangiIshState.mijoz_tel)
async def yi_tel(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:50]
    if not val:
        await msg.answer("⚠️ Mijoz telefon raqamini kiriting.", reply_markup=_yi_kb("yi:menu"))
        return
    await state.update_data(mijoz_tel=val)
    data = await state.get_data()
    st, text, kb = _yi_step_ui("kelishilgan", data)
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.message(YangiIshState.kelishilgan_summa)
async def yi_kelishilgan(msg: Message, state: FSMContext):
    amt = parse_amount(msg.text or "")
    if amt is None:
        await msg.answer("⚠️ Umumiy kelishilgan summani to'g'ri kiriting.", reply_markup=_yi_kb("yi:back:tel"))
        return
    await state.update_data(kelishilgan_summa=str(amt))
    data = await state.get_data()
    st, text, kb = _yi_step_ui("avans", data)
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


async def _yi_apply_avans(state: FSMContext, amt: Decimal) -> tuple[str | None, dict]:
    data = await state.get_data()
    kel = Decimal(str(data["kelishilgan_summa"]))
    if amt > kel:
        return "⚠️ Avans umumiy kelishilgan summadan katta bo'lmasligi kerak.", data
    await state.update_data(avans_summa=str(amt), mijoz_qoldiq=str(kel - amt))
    return None, await state.get_data()


@router.callback_query(YangiIshState.avans_summa, F.data == "yi:zero:avans")
async def yi_avans_zero(cb: CallbackQuery, state: FSMContext):
    _, data = await _yi_apply_avans(state, Decimal(0))
    st, text, kb = _yi_step_ui("fio", data)
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(YangiIshState.avans_summa)
async def yi_avans(msg: Message, state: FSMContext):
    amt = parse_amount(msg.text or "", allow_zero=True)
    if amt is None:
        await msg.answer("⚠️ Avans summasini to'g'ri kiriting (yoki <code>0</code>).", reply_markup=_yi_kb("yi:back:kelishilgan", "yi:zero:avans"))
        return
    err, data = await _yi_apply_avans(state, amt)
    if err:
        await msg.answer(err, reply_markup=_yi_kb("yi:back:kelishilgan", "yi:zero:avans"))
        return
    st, text, kb = _yi_step_ui("fio", data)
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.message(YangiIshState.mijoz_fio)
async def yi_fio(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:120]
    if not val:
        await msg.answer("⚠️ Mijoz ism familiyasini kiriting.", reply_markup=_yi_kb("yi:back:avans"))
        return
    await state.update_data(mijoz_fio=val)
    st, text, kb = _yi_step_ui("adres", await state.get_data())
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.message(YangiIshState.adres_arentir)
async def yi_adres(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:200]
    if not val:
        await msg.answer("⚠️ Adres va arentirni kiriting.", reply_markup=_yi_kb("yi:back:fio"))
        return
    await state.update_data(adres_arentir=val)
    st, text, kb = _yi_step_ui("chiz", await state.get_data())
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.callback_query(YangiIshState.chizuvchi, F.data.startswith("yi:chiz:"))
async def yi_chiz_cb(cb: CallbackQuery, state: FSMContext):
    raw = cb.data.split(":")[2]
    val = "Belgilanmagan" if raw == "none" else CHIZUVCHILAR_CATS[int(raw)]
    await state.update_data(chizuvchi=val)
    st, text, kb = _yi_step_ui("olch", await state.get_data())
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(YangiIshState.chizuvchi)
async def yi_chiz_text(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:120]
    if not val:
        await msg.answer("⚠️ Chizuvchini tanlang yoki ismini yozing.", reply_markup=_yi_chiz_kb())
        return
    await state.update_data(chizuvchi=val)
    st, text, kb = _yi_step_ui("olch", await state.get_data())
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.callback_query(YangiIshState.olchovchi, F.data.startswith("yi:olch:"))
async def yi_olch_cb(cb: CallbackQuery, state: FSMContext):
    val = OLCHOVCHILAR_CATS[int(cb.data.split(":")[2])]
    await state.update_data(olchovchi=val)
    st, text, kb = _yi_step_ui("olch_summa", await state.get_data())
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(YangiIshState.olchovchi)
async def yi_olch_text(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:120]
    if not val:
        await msg.answer("⚠️ O'lchovchini tanlang yoki ismini yozing.", reply_markup=_yi_olch_kb())
        return
    await state.update_data(olchovchi=val)
    st, text, kb = _yi_step_ui("olch_summa", await state.get_data())
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


async def _yi_set_olch_summa(state: FSMContext, amt: Decimal):
    await state.update_data(olchovchi_summa=str(amt))
    return await state.get_data()


@router.callback_query(YangiIshState.olchovchi_summa, F.data == "yi:zero:olch_summa")
async def yi_olch_summa_zero(cb: CallbackQuery, state: FSMContext):
    data = await _yi_set_olch_summa(state, Decimal(0))
    st, text, kb = _yi_step_ui("olch_avans", data)
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(YangiIshState.olchovchi_summa)
async def yi_olch_summa(msg: Message, state: FSMContext):
    amt = parse_amount(msg.text or "", allow_zero=True)
    if amt is None:
        await msg.answer("⚠️ O'lchovchi summasini to'g'ri kiriting (yoki <code>0</code>).", reply_markup=_yi_kb("yi:back:olch", "yi:zero:olch_summa"))
        return
    data = await _yi_set_olch_summa(state, amt)
    st, text, kb = _yi_step_ui("olch_avans", data)
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


async def _yi_apply_olch_avans(state: FSMContext, amt: Decimal) -> tuple[str | None, dict]:
    data = await state.get_data()
    total = Decimal(str(data["olchovchi_summa"]))
    if amt > total:
        return "⚠️ O'lchovchi avansi umumiy o'lchovchi summasidan katta bo'lmasligi kerak.", data
    await state.update_data(olchovchi_avans=str(amt), olchovchi_astatka=str(total - amt))
    return None, await state.get_data()


@router.callback_query(YangiIshState.olchovchi_avans, F.data == "yi:zero:olch_avans")
async def yi_olch_avans_zero(cb: CallbackQuery, state: FSMContext):
    _, data = await _yi_apply_olch_avans(state, Decimal(0))
    st, text, kb = _yi_step_ui("ish_beruvchi", data)
    await state.set_state(st)
    await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(YangiIshState.olchovchi_avans)
async def yi_olch_avans(msg: Message, state: FSMContext):
    amt = parse_amount(msg.text or "", allow_zero=True)
    if amt is None:
        await msg.answer("⚠️ O'lchovchi avansini to'g'ri kiriting (yoki <code>0</code>).", reply_markup=_yi_kb("yi:back:olch_summa", "yi:zero:olch_avans"))
        return
    err, data = await _yi_apply_olch_avans(state, amt)
    if err:
        await msg.answer(err, reply_markup=_yi_kb("yi:back:olch_summa", "yi:zero:olch_avans"))
        return
    st, text, kb = _yi_step_ui("ish_beruvchi", data)
    await state.set_state(st)
    await msg.answer(text, reply_markup=kb)


@router.message(YangiIshState.ish_beruvchi)
async def yi_finish(msg: Message, state: FSMContext):
    val = (msg.text or "").strip()[:120]
    if not val:
        await msg.answer("⚠️ Ish kim tomonidan berilganligini kiriting.", reply_markup=_yi_kb("yi:back:olch_avans"))
        return
    data = await state.get_data()
    data["ish_beruvchi"] = val
    await state.clear()

    now = now_str()
    uid = msg.from_user.id
    job_id = db.add_yangi_ish(uid, data, now)

    avans = Decimal(str(data["avans_summa"]))
    if avans > 0:
        db.add_transaction(uid, "kirim", avans, "Yangi ish tushumi", f"{data['mijoz_fio']} ({data['mijoz_tel']})"[:200], now)

    olch_avans = Decimal(str(data["olchovchi_avans"]))
    if olch_avans > 0:
        db.add_transaction(uid, "chiqim", olch_avans, data["olchovchi"], f"{data['mijoz_fio']} ({data['adres_arentir']})"[:200], now)

    saved = db.get_yangi_ish(uid, job_id)
    kirim, chiqim = db.balance(uid)
    await msg.answer(
        f"✅ <b>Saqlandi!</b>\n\n{_format_yangi_ish(saved)}\n\n"
        f"💰 Joriy balans: <b>{money(kirim - chiqim)}</b>",
        reply_markup=MENU,
    )


@router.message(AddTx.amount)
async def enter_amount(msg: Message, state: FSMContext):
    amount = parse_amount(msg.text or "")
    if amount is None:
        await msg.answer("⚠️ Summani to'g'ri kiriting. Masalan: <code>150000</code>", reply_markup=AMOUNT_KB)
        return
    await state.update_data(amount=amount)
    await state.set_state(AddTx.note)
    await msg.answer(f"Summa: <b>{money(amount)}</b>\n\nIzoh yozing yoki o'tkazib yuboring:",
                     reply_markup=SKIP_KB)


async def finish_add(user_id: int, state: FSMContext, note):
    data = await state.get_data()
    await state.clear()
    return save_tx(user_id, data["tx_type"], data["amount"], data["category"], note)


@router.message(AddTx.note)
async def enter_note(msg: Message, state: FSMContext):
    text = await finish_add(msg.from_user.id, state, (msg.text or "").strip()[:200] or None)
    await msg.answer(text, reply_markup=MENU)


@router.callback_query(AddTx.note, F.data == "skipnote")
async def skip_note(cb: CallbackQuery, state: FSMContext):
    text = await finish_add(cb.from_user.id, state, None)
    await cb.message.edit_text(text)
    await cb.answer()


# ---------- Ko'rish ----------

def _summarize_rows(rows):
    olch_set, chiz_set = set(OLCHOVCHILAR_CATS) | _OLD_OLCH_SET, set(CHIZUVCHILAR_CATS)
    s = {
        "tushum": Decimal(0), "tushum_cnt": 0,
        "chiqim": Decimal(0), "chiqim_cnt": 0,
        "olch": Decimal(0), "olch_cnt": 0,
        "chiz": Decimal(0), "chiz_cnt": 0,
        "by_cat": {},
    }
    for r in rows:
        amt, t, cat = r["amount"], r["type"], r["category"]
        if t == "kirim":
            s["tushum"] += amt
            s["tushum_cnt"] += 1
        else:
            s["chiqim"] += amt
            s["chiqim_cnt"] += 1
            if cat in olch_set:
                s["olch"] += amt
                s["olch_cnt"] += 1
            elif cat in chiz_set:
                s["chiz"] += amt
                s["chiz_cnt"] += 1
        key = (t, cat)
        if key not in s["by_cat"]:
            s["by_cat"][key] = [Decimal(0), 0]
        s["by_cat"][key][0] += amt
        s["by_cat"][key][1] += 1
    s["other_chiqim"] = s["chiqim"] - s["olch"] - s["chiz"]
    return s


def hisob_kb() -> InlineKeyboardMarkup:
    cur = current_month()
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="🟢 Jami tushum", callback_data="hisob:tushum"),
            InlineKeyboardButton(text="🔴 Jami chiqim", callback_data="hisob:chiqim"),
        ],
        [
            InlineKeyboardButton(text="📏 O'lchovchilar jami", callback_data="hisob:olch"),
            InlineKeyboardButton(text="✏️ Chizuvchilar jami", callback_data="hisob:chiz"),
        ],
        [
            InlineKeyboardButton(text="📅 Hafta oxiri (Shanba)", callback_data="hisob:shanba:0"),
            InlineKeyboardButton(text="🗓 Oy tekshiruv", callback_data=f"hisob:oy:{cur}"),
        ],
        [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")],
    ])


def _hisob_back_kb(extra_row=None) -> InlineKeyboardMarkup:
    rows = [extra_row] if extra_row else []
    rows.append([InlineKeyboardButton(text="⬅️ Ortga", callback_data="hisob:menu")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _cat_breakdown_lines(by_cat, tx_type: str, total: Decimal):
    items = sorted(
        ((cat, val[0], val[1]) for (t, cat), val in by_cat.items() if t == tx_type),
        key=lambda x: x[1],
        reverse=True,
    )
    lines = []
    for cat, amt, cnt in items:
        pct = amt / total * 100 if total else 0
        lines.append(f"• {html.escape(cat)} — {money(amt)} ({pct:.0f}%, {cnt} ta)")
    return lines


def build_hisob_tushum(user_id: int) -> str:
    s = _summarize_rows(db.all_transactions(user_id))
    lines = [
        "🟢 <b>Jami tushum</b>",
        "",
        f"Umumiy: <b>{money(s['tushum'])}</b> ({s['tushum_cnt']} ta amal)",
    ]
    cat_lines = _cat_breakdown_lines(s["by_cat"], "kirim", s["tushum"])
    if cat_lines:
        lines += ["", "<b>Bo'limlar bo'yicha:</b>"] + cat_lines
    return "\n".join(lines)


def build_hisob_group(user_id: int, title: str, cats) -> str:
    s = _summarize_rows(db.all_transactions(user_id))
    total, total_cnt = Decimal(0), 0
    lines = []
    for cat in cats:
        amt, cnt = s["by_cat"].get(("chiqim", cat), (Decimal(0), 0))
        total += amt
        total_cnt += cnt
        lines.append(f"• {html.escape(cat)} — <b>{money(amt)}</b> ({cnt} ta)")
    return "\n".join([
        f"<b>{title}</b>",
        "",
        f"Jami: <b>{money(total)}</b> ({total_cnt} ta amal)",
        "",
        *lines,
    ])


def build_hisob_chiqim(user_id: int) -> str:
    s = _summarize_rows(db.all_transactions(user_id))
    lines = [
        "🔴 <b>Jami chiqim</b>",
        "",
        f"Umumiy chiqim: <b>{money(s['chiqim'])}</b> ({s['chiqim_cnt']} ta amal)",
        f"• Chiqim bo'limi: {money(s['other_chiqim'])}",
        f"• O'lchovchilar jami: {money(s['olch'])} ({s['olch_cnt']} ta)",
        f"• Chizuvchilar jami: {money(s['chiz'])} ({s['chiz_cnt']} ta)",
    ]
    cat_lines = _cat_breakdown_lines(s["by_cat"], "chiqim", s["chiqim"])
    if cat_lines:
        lines += ["", "<b>Batafsil:</b>"] + cat_lines
    return "\n".join(lines)


def build_hisob_shanba(user_id: int, offset: int = 0) -> tuple[str, InlineKeyboardMarkup]:
    today = datetime.now(TZ).date()
    mon = today - timedelta(days=today.weekday()) + timedelta(weeks=offset)
    sat = mon + timedelta(days=5)
    start_s, end_s = mon.strftime("%Y-%m-%d"), sat.strftime("%Y-%m-%d")
    s = _summarize_rows(db.range_transactions(user_id, start_s, end_s))
    sof = s["tushum"] - s["chiqim"]
    lines = [
        f"📅 <b>Hafta oxiri (Shanba: {sat.strftime('%d.%m.%Y')})</b>",
        f"Davr: {mon.strftime('%d.%m.%Y')} — {sat.strftime('%d.%m.%Y')}",
        "",
        f"🟢 Jami tushum: <b>{money(s['tushum'])}</b> ({s['tushum_cnt']} ta)",
        f"🔴 Jami chiqim: <b>{money(s['chiqim'])}</b> ({s['chiqim_cnt']} ta)",
        f"   • Chiqim bo'limi: {money(s['other_chiqim'])}",
        f"   • O'lchovchilar: {money(s['olch'])}",
        f"   • Chizuvchilar: {money(s['chiz'])}",
        f"{'✅' if sof >= 0 else '⚠️'} Haftalik qoldiq: <b>{money(sof)}</b>",
    ]
    nav = [InlineKeyboardButton(text="◀️ Oldingi hafta", callback_data=f"hisob:shanba:{offset - 1}")]
    if offset < 0:
        nav.append(InlineKeyboardButton(text="Keyingi hafta ▶️", callback_data=f"hisob:shanba:{offset + 1}"))
    return "\n".join(lines), _hisob_back_kb(nav)


def build_hisob_oy(user_id: int, month: str) -> tuple[str, InlineKeyboardMarkup]:
    s = _summarize_rows(db.month_transactions(user_id, month))
    sof = s["tushum"] - s["chiqim"]
    lines = [
        f"🗓 <b>Oy tekshiruv — {month_title(month)}</b>",
        "",
        f"🟢 Jami tushum: <b>{money(s['tushum'])}</b> ({s['tushum_cnt']} ta)",
        f"🔴 Jami chiqim: <b>{money(s['chiqim'])}</b> ({s['chiqim_cnt']} ta)",
        f"   • Chiqim bo'limi: {money(s['other_chiqim'])}",
        f"   • O'lchovchilar jami: {money(s['olch'])} ({s['olch_cnt']} ta)",
        f"   • Chizuvchilar jami: {money(s['chiz'])} ({s['chiz_cnt']} ta)",
        f"{'✅' if sof >= 0 else '⚠️'} Sof qoldiq: <b>{money(sof)}</b>",
    ]
    if s["tushum"] > 0:
        lines.append(f"📈 Tejash darajasi: {sof / s['tushum'] * 100:.0f}%")
    nav = [InlineKeyboardButton(text="◀️ Oldingi oy", callback_data=f"hisob:oy:{shift_month(month, -1)}")]
    if month < current_month():
        nav.append(InlineKeyboardButton(text="Keyingi oy ▶️", callback_data=f"hisob:oy:{shift_month(month, 1)}"))
    return "\n".join(lines), _hisob_back_kb(nav)


@router.message(F.text == BTN_HISOB)
async def show_hisob(msg: Message, state: FSMContext):
    await state.clear()
    await msg.answer("📊 <b>Hisob bo'limi</b>\n\nKerakli hisobni tanlang:", reply_markup=hisob_kb())


@router.callback_query(F.data.startswith("hisob:"))
async def cb_hisob(cb: CallbackQuery):
    parts = cb.data.split(":")
    action = parts[1]
    uid = cb.from_user.id
    if action == "menu":
        await cb.message.edit_text("📊 <b>Hisob bo'limi</b>\n\nKerakli hisobni tanlang:", reply_markup=hisob_kb())
    elif action == "tushum":
        await cb.message.edit_text(build_hisob_tushum(uid), reply_markup=_hisob_back_kb())
    elif action == "olch":
        await cb.message.edit_text(
            build_hisob_group(uid, "📏 O'lchovchilar jami", OLCHOVCHILAR_CATS),
            reply_markup=_hisob_back_kb(),
        )
    elif action == "chiz":
        await cb.message.edit_text(
            build_hisob_group(uid, "✏️ Chizuvchilar jami", CHIZUVCHILAR_CATS),
            reply_markup=_hisob_back_kb(),
        )
    elif action == "chiqim":
        await cb.message.edit_text(build_hisob_chiqim(uid), reply_markup=_hisob_back_kb())
    elif action == "shanba":
        text, kb = build_hisob_shanba(uid, int(parts[2]))
        await cb.message.edit_text(text, reply_markup=kb)
    elif action == "oy":
        text, kb = build_hisob_oy(uid, parts[2])
        await cb.message.edit_text(text, reply_markup=kb)
    await cb.answer()


@router.message(F.text == BTN_BALANS)
async def show_balance(msg: Message):
    kirim, chiqim = db.balance(msg.from_user.id)
    month = current_month()
    rows = db.month_by_category(msg.from_user.id, month)
    mk = sum(r["total"] for r in rows if r["type"] == "kirim")
    mc = sum(r["total"] for r in rows if r["type"] == "chiqim")
    await msg.answer(
        f"💰 <b>Umumiy balans: {money(kirim - chiqim)}</b>\n"
        f"Jami kirim: {money(kirim)}\n"
        f"Jami chiqim: {money(chiqim)}\n\n"
        f"<b>{month_title(month)}:</b>\n"
        f"🟢 {money(mk)}   🔴 {money(mc)}",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")
        ]]),
    )


@router.message(F.text == BTN_HISOBOT)
@router.message(Command("hisobot"))
async def show_report(msg: Message):
    month = current_month()
    parts = (msg.text or "").split()
    if len(parts) > 1 and re.fullmatch(r"\d{4}-\d{2}", parts[1]):
        month = parts[1]
    await msg.answer(build_report(msg.from_user.id, month), reply_markup=report_kb(month))


@router.callback_query(F.data.startswith("rep:"))
async def nav_report(cb: CallbackQuery):
    month = cb.data.split(":")[1]
    await cb.message.edit_text(build_report(cb.from_user.id, month), reply_markup=report_kb(month))
    await cb.answer()


def _excel_num(v):
    return int(v) if v == int(v) else float(v)


def _auto_width(ws):
    for col in ws.columns:
        width = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 3, 10), 45)


def _write_tx_sheet(ws, tx_rows, total_label: str, hdr_font: Font, hdr_fill: PatternFill):
    ws.append(["ID", "Sana", "Kategoriya", "Summa", "Izoh"])
    for cell in ws[1]:
        cell.font = hdr_font
        cell.fill = hdr_fill

    total = Decimal(0)
    for r in tx_rows:
        amt = r["amount"]
        total += amt
        ws.append([r["id"], r["created_at"], r["category"], _excel_num(amt), r["note"] or ""])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    ws.append([])
    ws.append(["", "", total_label, _excel_num(total), ""])
    ws.cell(row=ws.max_row, column=3).font = hdr_font
    c = ws.cell(row=ws.max_row, column=4)
    c.font = hdr_font
    c.number_format = "#,##0"
    _auto_width(ws)


def build_excel(rows, archive_rows=None, asosiy_rows=None, yangi_ish_rows=None) -> bytes:
    wb = Workbook()
    hdr_font = Font(bold=True)
    hdr_fill = PatternFill("solid", fgColor="E8EEF5")

    ws_kirim = wb.active
    ws_kirim.title = "Kirim"
    _write_tx_sheet(ws_kirim, [r for r in rows if r["type"] == "kirim"], "Jami kirim", hdr_font, hdr_fill)

    ws_chiqim = wb.create_sheet("Chiqim")
    _write_tx_sheet(ws_chiqim, [r for r in rows if r["type"] == "chiqim"], "Jami chiqim", hdr_font, hdr_fill)

    if archive_rows is not None:
        ws_hisob = wb.create_sheet("Hisob")
        s = _summarize_rows(rows)
        ws_hisob.append(["Ko'rsatkich", "Summa"])
        for cell in ws_hisob[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
        for label, val in (
            ("Jami tushum", s["tushum"]),
            ("O'lchovchilar jami", s["olch"]),
            ("Chizuvchilar jami", s["chiz"]),
            ("Chiqim bo'limi", s["other_chiqim"]),
            ("Jami chiqim", s["chiqim"]),
            ("Sof qoldiq", s["tushum"] - s["chiqim"]),
        ):
            ws_hisob.append([label, _excel_num(val)])
            ws_hisob.cell(row=ws_hisob.max_row, column=2).number_format = "#,##0"
        _auto_width(ws_hisob)

        ws_arch = wb.create_sheet("Oylik jamlanma")
        ws_arch.append(["Oy", "Kirim", "Chiqim", "Sof qoldiq"])
        for cell in ws_arch[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
        for ar in archive_rows:
            sof = ar["kirim"] - ar["chiqim"]
            ws_arch.append([month_title(ar["month"]), _excel_num(ar["kirim"]), _excel_num(ar["chiqim"]), _excel_num(sof)])
            for col_idx in (2, 3, 4):
                ws_arch.cell(row=ws_arch.max_row, column=col_idx).number_format = "#,##0"
        _auto_width(ws_arch)

    if asosiy_rows:
        ws_as = wb.create_sheet("Asosiy")
        ws_as.append(["ID", "Band", "Qiymat", "Kiritilgan vaqt"])
        for cell in ws_as[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
        for r in asosiy_rows:
            label = "Sana" if r["kind"] == "sana" else "Ish nomi / izoh"
            ws_as.append([r["id"], label, r["value"], r["created_at"]])
        _auto_width(ws_as)

    if yangi_ish_rows:
        ws_yi = wb.create_sheet("Yangi ishlar")
        ws_yi.append([
            "ID", "Sana", "Mijoz FIO", "Telefon", "Adres / Arentir",
            "Kelishilgan summa", "Mijoz avans", "Mijoz qoldiq",
            "Chizuvchi", "O'lchovchi",
            "O'lchovchi summa", "O'lchovchi avans", "O'lchovchi astatka",
            "Ish kimdan",
        ])
        for cell in ws_yi[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
        money_cols = (6, 7, 8, 11, 12, 13)
        totals = [Decimal(0)] * 6
        money_keys = (
            "kelishilgan_summa", "avans_summa", "mijoz_qoldiq",
            "olchovchi_summa", "olchovchi_avans", "olchovchi_astatka",
        )
        for r in yangi_ish_rows:
            ws_yi.append([
                r["id"], r["created_at"], r["mijoz_fio"], r["mijoz_tel"], r["adres_arentir"],
                _excel_num(r["kelishilgan_summa"]), _excel_num(r["avans_summa"]), _excel_num(r["mijoz_qoldiq"]),
                r["chizuvchi"], r["olchovchi"],
                _excel_num(r["olchovchi_summa"]), _excel_num(r["olchovchi_avans"]), _excel_num(r["olchovchi_astatka"]),
                r["ish_beruvchi"],
            ])
            for idx, key in enumerate(money_keys):
                totals[idx] += r[key]
                ws_yi.cell(row=ws_yi.max_row, column=money_cols[idx]).number_format = "#,##0"
        ws_yi.append([])
        ws_yi.append([
            "", "", "", "", "Jami",
            _excel_num(totals[0]), _excel_num(totals[1]), _excel_num(totals[2]),
            "", "",
            _excel_num(totals[3]), _excel_num(totals[4]), _excel_num(totals[5]),
            "",
        ])
        ws_yi.cell(row=ws_yi.max_row, column=5).font = hdr_font
        for col_idx in money_cols:
            c = ws_yi.cell(row=ws_yi.max_row, column=col_idx)
            c.font = hdr_font
            c.number_format = "#,##0"
        _auto_width(ws_yi)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@router.message(F.text == BTN_EXCEL)
@router.message(Command("excel"))
async def export_all_excel(msg: Message):
    rows = db.all_transactions(msg.from_user.id)
    asosiy_rows = db.all_asosiy(msg.from_user.id)
    yangi_ish_rows = db.all_yangi_ish(msg.from_user.id)
    if not rows and not asosiy_rows and not yangi_ish_rows:
        await msg.answer("Hali hech qanday amal kiritilmagan.")
        return
    archive = db.monthly_archive(msg.from_user.id)
    data = build_excel(rows, archive_rows=archive, asosiy_rows=asosiy_rows, yangi_ish_rows=yangi_ish_rows)
    fname = f"moliyachi_barcha_{datetime.now(TZ).strftime('%Y-%m-%d')}.xlsx"
    await msg.answer_document(
        BufferedInputFile(data, filename=fname),
        caption=f"📥 Barcha ma'lumotlar ({len(rows)} ta amal)",
    )


@router.callback_query(F.data.startswith(("xlsx:", "csv:")))
async def export_excel_cb(cb: CallbackQuery):
    target = cb.data.split(":", 1)[1]
    if target == "all":
        rows = db.all_transactions(cb.from_user.id)
        asosiy_rows = db.all_asosiy(cb.from_user.id)
        yangi_ish_rows = db.all_yangi_ish(cb.from_user.id)
        if not rows and not asosiy_rows and not yangi_ish_rows:
            await cb.answer("Hali ma'lumot yo'q", show_alert=True)
            return
        archive = db.monthly_archive(cb.from_user.id)
        data = build_excel(rows, archive_rows=archive, asosiy_rows=asosiy_rows, yangi_ish_rows=yangi_ish_rows)
        fname = f"moliyachi_barcha_{datetime.now(TZ).strftime('%Y-%m-%d')}.xlsx"
        caption = f"📥 Barcha ma'lumotlar ({len(rows)} ta amal)"
    else:
        rows = db.month_transactions(cb.from_user.id, target)
        if not rows:
            await cb.answer("Bu oyda ma'lumot yo'q", show_alert=True)
            return
        data = build_excel(rows)
        fname = f"hisobot_{target}.xlsx"
        caption = f"📥 {month_title(target)} — barcha amallar ({len(rows)} ta)"
    await cb.message.answer_document(BufferedInputFile(data, filename=fname), caption=caption)
    await cb.answer()


@router.message(F.text == BTN_OXIRGI)
async def show_recent(msg: Message):
    rows = db.recent(msg.from_user.id, 10)
    if not rows:
        await msg.answer("Hali hech qanday amal kiritilmagan.")
        return
    lines = ["📜 <b>Oxirgi 10 ta amal:</b>", ""]
    buttons = []
    for r in rows:
        icon = "🟢" if r["type"] == "kirim" else "🔴"
        note = f" — {html.escape(r['note'])}" if r["note"] else ""
        lines.append(
            f"{icon} <b>#{r['id']}</b> {r['created_at'][:16]}\n"
            f"    {html.escape(r['category'])}: {money(r['amount'])}{note}"
        )
        buttons.append(InlineKeyboardButton(text=f"🗑 #{r['id']}", callback_data=f"del:{r['id']}"))
    kb = InlineKeyboardMarkup(inline_keyboard=[buttons[i:i + 5] for i in range(0, len(buttons), 5)])
    await msg.answer("\n".join(lines), reply_markup=kb)


@router.callback_query(F.data.startswith("del:"))
async def cb_delete(cb: CallbackQuery):
    tx_id = int(cb.data.split(":")[1])
    ok = db.delete_transaction(cb.from_user.id, tx_id)
    await cb.answer(f"#{tx_id} o'chirildi" if ok else "Topilmadi (allaqachon o'chirilgan)",
                    show_alert=True)


@router.message(Command("ochir"))
async def cmd_delete(msg: Message):
    parts = (msg.text or "").split()
    if len(parts) < 2 or not parts[1].lstrip("#").isdigit():
        await msg.answer("Foydalanish: <code>/ochir 15</code>")
        return
    tx_id = int(parts[1].lstrip("#"))
    ok = db.delete_transaction(msg.from_user.id, tx_id)
    await msg.answer(f"🗑 #{tx_id} o'chirildi." if ok else "Bunday amal topilmadi.")


@router.message(F.text == BTN_ARXIV)
@router.message(Command("arxiv"))
async def show_archive(msg: Message):
    rows = db.monthly_archive(msg.from_user.id)
    if not rows:
        await msg.answer("Arxiv bo'sh.")
        return
    lines = ["🗂 <b>Oylar bo'yicha jamlanma:</b>", ""]
    for r in rows:
        sof = r["kirim"] - r["chiqim"]
        lines.append(
            f"<b>{month_title(r['month'])}</b>\n"
            f"   🟢 {money(r['kirim'])}  🔴 {money(r['chiqim'])}  "
            f"{'✅' if sof >= 0 else '⚠️'} {money(sof)}"
        )
    lines.append("\nBatafsil ko'rish: <code>/hisobot YYYY-MM</code>")
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📥 Barcha ma'lumotlarni Excel yuklab olish", callback_data="xlsx:all")],
        [InlineKeyboardButton(text="⬅️ Ortga", callback_data="back:menu")],
    ])
    await msg.answer("\n".join(lines), reply_markup=kb)


# ---------- Tez kiritish: "+50000 maosh" / "-20000 ovqat" ----------

QUICK_RE = re.compile(
    r"^([+-])?\s*(\d[\d\s.,]*(?:k|ming|mln|million|mlrd|milliard|trln|trillion)?)\s*(.*)$",
    re.IGNORECASE,
)


def _norm_cat(s: str) -> str:
    return s.lower().replace("'", "").replace("’", "").replace("`", "").replace("toposyomka", "topasyomka")


def match_category(tx_type: str, text: str):
    """Izohning birinchi so'zi kategoriyaga mos kelsa — o'sha kategoriya."""
    if not text:
        return "Boshqa", None
    words = [_norm_cat(w) for w in text.split()]
    first = words[0]
    if len(first) < 3:
        return "Boshqa", text
    if tx_type == "kirim" and len(words) > 1 and first == "yangi" and words[1].startswith("ishdan"):
        rest = re.sub(r"^\S+\s+\S+", "", text).strip()
        return "Yangi ishdan tushum", rest or None
    for cat in cats_for(tx_type):
        c_norm = _norm_cat(cat)
        if c_norm.startswith(first) or first.startswith(c_norm.split("-")[0]):
            rest = text[len(text.split()[0]):].strip()
            return cat, rest or None
    if tx_type == "chiqim":
        if first.startswith("avans") and "Oylik ish haqi avans" in CHIQIM_CATS:
            rest = text[len(text.split()[0]):].strip()
            return "Oylik ish haqi avans", rest or None
        if first not in {"aka", "asosiy", "chizuvchi", "olchovchi"}:
            for cat in OLCHOVCHILAR_CATS + CHIZUVCHILAR_CATS:
                if any(w.startswith(first) for w in _norm_cat(cat).split()):
                    rest = text[len(text.split()[0]):].strip()
                    return cat, rest or None
    return "Boshqa", text


@router.message(F.text.regexp(QUICK_RE))
async def quick_add(msg: Message, state: FSMContext):
    await state.clear()
    m = QUICK_RE.match(msg.text.strip())
    amount = parse_amount(m.group(2))
    if amount is None:
        await msg.answer("⚠️ Summani tushunmadim. Masalan: <code>20 ming abetga</code> yoki <code>-25000 transport</code>")
        return
    rest = re.sub(r"^(?:so['’‘`]?m|som|sum|сум)\b\s*", "", m.group(3).strip(), flags=re.IGNORECASE)
    sign = m.group(1)
    if sign == "+":
        tx_type = "kirim"
    elif sign == "-":
        tx_type = "chiqim"
    else:
        kirim_cat, _ = match_category("kirim", rest)
        tx_type = "kirim" if kirim_cat != "Boshqa" else "chiqim"
    category, note = match_category(tx_type, rest)
    await msg.answer(save_tx(msg.from_user.id, tx_type, amount, category, note[:200] if note else None),
                     reply_markup=MENU)


@router.message()
async def fallback(msg: Message):
    await msg.answer(
        "Tushunmadim 🤔 Tugmalardan foydalaning yoki shunday yozing:\n"
        "<code>+500000 maosh</code> yoki <code>-30000 oziq-ovqat</code>\n\n/help — yordam",
        reply_markup=MENU,
    )


# ---------- O'tgan oy hisobotini avtomatik yuborish ----------

async def send_monthly_if_due(bot: Bot, user_id: int):
    """O'tgan oy hisoboti hali yuborilmagan bo'lsa — yuboradi (bir marta)."""
    prev = shift_month(current_month(), -1)
    u = db.get_user(user_id)
    if not u or u["last_report"] == prev:
        return
    db.set_last_report(user_id, prev)
    if not db.month_by_category(user_id, prev):
        return  # o'tgan oyda amal bo'lmagan — bo'sh hisobot yubormaymiz
    try:
        await bot.send_message(
            user_id,
            "🔔 <b>O'tgan oy yakunlandi!</b>\n\n" + build_report(user_id, prev),
            reply_markup=report_kb(prev),
        )
    except Exception as e:  # foydalanuvchi botni bloklagan bo'lishi mumkin
        logging.warning("Hisobot yuborilmadi %s: %s", user_id, e)


_SEEN_MONTH: dict[int, str] = {}


@router.message.outer_middleware()
async def monthly_report_middleware(handler, event: Message, data: dict):
    # Webhook rejimida fon jarayon yo'q: yangi oydagi birinchi xabarda hisobot yuboriladi
    if event.from_user:
        uid = event.from_user.id
        cur = current_month()
        if _SEEN_MONTH.get(uid) != cur:
            db.add_user(uid, event.from_user.full_name, now_str())
            await send_monthly_if_due(data["bot"], uid)
            _SEEN_MONTH[uid] = cur
    return await handler(event, data)


async def monthly_report_loop(bot: Bot):
    """Polling rejimi uchun: har oyning 1-sanasida soat 9:00 dan keyin yuboradi."""
    while True:
        now = datetime.now(TZ)
        if now.day == 1 and now.hour >= 9:
            for u in db.all_users():
                await send_monthly_if_due(bot, u["user_id"])
                await asyncio.sleep(0.05)
        await asyncio.sleep(1800)  # har 30 daqiqada tekshiradi


async def keep_awake(url: str):
    """Render tekin tarifi 15 daqiqa so'rov bo'lmasa uxlaydi — har 10 daqiqada o'zimizni chaqiramiz."""
    async with aiohttp.ClientSession() as s:
        while True:
            await asyncio.sleep(600)
            try:
                async with s.get(url, timeout=aiohttp.ClientTimeout(total=30)) as r:
                    logging.info("keep-awake: %s", r.status)
            except Exception as e:
                logging.warning("keep-awake xato: %s", e)


async def run_webhook(bot: Bot, dp: Dispatcher, base_url: str):
    secret = os.getenv("WEBHOOK_SECRET") or hashlib.sha256(TOKEN.encode()).hexdigest()[:40]
    app = web.Application()

    async def health(_request):
        return web.Response(text="Moliyachi bot ishlayapti ✅")

    app.router.add_get("/", health)
    SimpleRequestHandler(dispatcher=dp, bot=bot, secret_token=secret).register(app, path="/webhook")
    setup_application(app, dp, bot=bot)

    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.getenv("PORT", "10000"))
    await web.TCPSite(runner, "0.0.0.0", port).start()
    logging.info("Webhook server %s portda ishga tushdi", port)

    await bot.set_webhook(
        f"{base_url}/webhook",
        secret_token=secret,
        allowed_updates=dp.resolve_used_update_types(),
    )
    logging.info("Webhook o'rnatildi: %s/webhook", base_url)

    asyncio.create_task(monthly_report_loop(bot))
    asyncio.create_task(keep_awake(base_url + "/"))
    await asyncio.Event().wait()  # abadiy ishlaydi


async def main():
    logging.basicConfig(level=logging.INFO)
    if not TOKEN:
        raise SystemExit(
            "XATO: BOT_TOKEN bo'sh. Render -> Environment bo'limida BOT_TOKEN qiymatini kiriting. "
            f"(Mavjud o'zgaruvchilar: {', '.join(k for k in os.environ if k.isupper() and '_' in k)[:300]})"
        )
    if os.getenv("DATABASE_URL") and not db.PG:
        raise SystemExit(
            "XATO: DATABASE_URL noto'g'ri. U 'postgresql://' bilan boshlanadigan Neon manzili bo'lishi kerak."
        )
    try:
        db.init_db()
    except Exception as e:
        raise SystemExit(f"XATO: bazaga ulanib bo'lmadi ({type(e).__name__}: {str(e)[:200]}). "
                         "DATABASE_URL ni Neon -> Connect dan qayta nusxalang.")
    logging.info("Baza: %s", "PostgreSQL" if db.PG else db.DB_PATH)
    try:
        me_check = Bot(TOKEN)
        me = await me_check.get_me()
        await me_check.session.close()
        logging.info("Bot: @%s", me.username)
    except Exception as e:
        raise SystemExit(f"XATO: BOT_TOKEN noto'g'ri yoki bekor qilingan ({type(e).__name__}). "
                         "@BotFather'dan to'g'ri tokenni nusxalang.")
    bot = Bot(TOKEN, default=DefaultBotProperties(parse_mode="HTML"))
    dp = Dispatcher()
    dp.include_router(router)

    # Render o'zi RENDER_EXTERNAL_URL beradi -> webhook rejimi; aks holda polling
    base_url = os.getenv("WEBHOOK_BASE_URL") or os.getenv("RENDER_EXTERNAL_URL")
    if base_url:
        await run_webhook(bot, dp, base_url.rstrip("/"))
    else:
        asyncio.create_task(monthly_report_loop(bot))
        await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
