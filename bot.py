import asyncio
import base64
import io
import json
import os
import sqlite3
import threading
import time
from pathlib import Path

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import CommandStart
from aiogram.types import (
    BufferedInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
)
import docx
from flask import Flask
from google import genai
from openpyxl import load_workbook
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from pypdf import PdfReader

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]

DEFAULT_ADMIN_ID = 1168440752  # @AsadovaMalika
_raw_admin = (
    os.environ.get("BOT_ADMIN_ID")
    or os.environ.get("ADMIN_ID")
    or str(DEFAULT_ADMIN_ID)
).strip()
try:
    ADMIN_ID = int(_raw_admin)
except ValueError:
    ADMIN_ID = DEFAULT_ADMIN_ID

CARD_NUMBER = os.environ.get("CARD_NUMBER", "8600 0000 0000 0000")
MODEL_NAME = "gemini-helium"

PRICE_PER_SLIDE = 2_000
DB_PATH = "bot_billing.db"

# Majburiy obuna kanali
CHANNEL_ID_RAW = os.environ.get("REQUIRED_CHANNEL_ID", "5690919505").strip()
CHANNEL_URL = os.environ.get("REQUIRED_CHANNEL_URL", "https://t.me/+52y1_iiF6rU0YzAy").strip()

bot = Bot(token=TELEGRAM_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)

# Render Web Service uchun Flask uptime server
app = Flask(__name__)


@app.get("/")
def health():
    return "OK", 200


def run_flask():
    port = int(os.environ.get("PORT", "10000"))
    app.run(host="0.0.0.0", port=port, use_reloader=False)


# --- Majburiy obuna funksiyalari ---
def _channel_chat_id() -> int | str | None:
    if not CHANNEL_ID_RAW:
        return None
    cleaned = CHANNEL_ID_RAW.strip()
    if cleaned.startswith("@"):
        return cleaned
    if cleaned.isdigit():
        return int(f"-100{cleaned}")
    if cleaned.lstrip("-").isdigit():
        return int(cleaned)
    return f"@{cleaned}"


async def is_subscribed(user_id: int) -> bool:
    chat_id = _channel_chat_id()
    if chat_id is None:
        return True
    try:
        member = await bot.get_chat_member(chat_id=chat_id, user_id=user_id)
        return member.status in {"member", "administrator", "creator"}
    except Exception as e:
        print("SUB CHECK ERROR:", repr(e), flush=True)
        return False


def subscribe_keyboard() -> InlineKeyboardMarkup:
    rows = []
    if CHANNEL_URL:
        rows.append([InlineKeyboardButton(text="📢 Kanalga a’zo bo‘lish", url=CHANNEL_URL)])
    rows.append([InlineKeyboardButton(text="✅ A’zo bo‘ldim", callback_data="check_sub")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def require_subscription(event: types.Message | types.CallbackQuery) -> bool:
    if await is_subscribed(event.from_user.id):
        return True

    text = (
        "Botdan foydalanish uchun avval bizning yangiliklar kanalimizga a’zo bo‘ling:\n"
        f"👉 {CHANNEL_URL}\n\n"
        "A’zo bo‘lgach, <b>«A’zo bo‘ldim»</b> tugmasini bosing."
    )
    if isinstance(event, types.Message):
        await event.answer(text, parse_mode="HTML", reply_markup=subscribe_keyboard())
    else:
        await event.message.answer(text, parse_mode="HTML", reply_markup=subscribe_keyboard())
        await event.answer()
    return False


# --- Bazani tayyorlash ---
def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            user_id INTEGER PRIMARY KEY,
            slides_balance INTEGER NOT NULL DEFAULT 0,
            pending_slides INTEGER NOT NULL DEFAULT 0,
            waiting_receipt INTEGER NOT NULL DEFAULT 0,
            pending_source_name TEXT,
            pending_content TEXT
        )
        """
    )
    cur.execute("PRAGMA table_info(users)")
    cols = {row[1] for row in cur.fetchall()}
    if "pending_source_name" not in cols:
        cur.execute("ALTER TABLE users ADD COLUMN pending_source_name TEXT")
    if "pending_content" not in cols:
        cur.execute("ALTER TABLE users ADD COLUMN pending_content TEXT")
    conn.commit()
    conn.close()


def get_user(user_id: int) -> tuple[int, int, int, str | None, str | None]:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("INSERT OR IGNORE INTO users (user_id) VALUES (?)", (user_id,))
    conn.commit()
    cur.execute(
        """
        SELECT slides_balance, pending_slides, waiting_receipt,
               pending_source_name, pending_content
        FROM users WHERE user_id = ?
        """,
        (user_id,),
    )
    row = cur.fetchone()
    conn.close()
    return row if row else (0, 0, 0, None, None)


def set_waiting_receipt(user_id: int, pending_slides: int, waiting: int):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        "UPDATE users SET pending_slides = ?, waiting_receipt = ? WHERE user_id = ?",
        (pending_slides, waiting, user_id),
    )
    conn.commit()
    conn.close()


def set_pending_job(user_id: int, source_name: str | None, content: str | None):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        "UPDATE users SET pending_source_name = ?, pending_content = ? WHERE user_id = ?",
        (source_name, content, user_id),
    )
    conn.commit()
    conn.close()


def add_slides_balance(user_id: int, delta: int):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        "UPDATE users SET slides_balance = slides_balance + ? WHERE user_id = ?",
        (delta, user_id),
    )
    conn.commit()
    conn.close()


def deduct_slides_balance(user_id: int, count: int) -> bool:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT slides_balance FROM users WHERE user_id = ?", (user_id,))
    row = cur.fetchone()
    current = row[0] if row else 0
    if current < count:
        conn.close()
        return False
    cur.execute(
        "UPDATE users SET slides_balance = slides_balance - ? WHERE user_id = ?",
        (count, user_id),
    )
    conn.commit()
    conn.close()
    return True


def pay_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="3 bet — 6 000", callback_data="buy:3"),
                InlineKeyboardButton(text="5 bet — 10 000", callback_data="buy:5"),
            ],
            [
                InlineKeyboardButton(text="7 bet — 14 000", callback_data="buy:7"),
                InlineKeyboardButton(text="10 bet — 20 000", callback_data="buy:10"),
            ],
            [
                InlineKeyboardButton(text="15 bet — 30 000", callback_data="buy:15"),
                InlineKeyboardButton(text="20 bet — 40 000", callback_data="buy:20"),
            ],
        ]
    )


def admin_approve_keyboard(user_id: int, slides_count: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text=f"✅ Tasdiqlash (+{slides_count})",
                    callback_data=f"approve:{user_id}:{slides_count}",
                ),
                InlineKeyboardButton(
                    text="❌ Rad etish",
                    callback_data=f"reject:{user_id}:{slides_count}",
                ),
            ]
        ]
    )


def format_user_link(user: types.User) -> str:
    if user.username:
        return f'<a href="https://t.me/{user.username}">@{user.username}</a>'
    return f"ID: <code>{user.id}</code>"


def save_pending_and_prompt_pay(message: types.Message, source_name: str, content: str):
    set_pending_job(message.from_user.id, source_name, content[:18000])


async def ensure_has_balance(
    message: types.Message, source_name: str = "matn.txt", content: str = ""
) -> bool:
    balance, _, _, _, _ = get_user(message.from_user.id)
    if balance <= 0:
        if content:
            save_pending_and_prompt_pay(message, source_name, content)
        await message.answer(
            f"Taqdimot yasash uchun avval to‘lov qiling.\n"
            f"Narx: <b>1 bet = {PRICE_PER_SLIDE:,} so‘m</b>.\n"
            f"Karta: <code>{CARD_NUMBER}</code>\n\n"
            f"Quyidan paketni tanlang, pul o‘tkazing va to‘lov skrinshotini yuboring. "
            f"Admin tasdiqlagach, taqdimotingiz avtomatik tayyorlanadi:",
            parse_mode="HTML",
            reply_markup=pay_keyboard(),
        )
        return False
    return True


async def send_start_menu(user_id: int, user_obj: types.User):
    balance, _, _, _, _ = get_user(user_id)
    try:
        user_link = format_user_link(user_obj)
        await bot.send_message(
            ADMIN_ID,
            f"👤 Yangi /start: {user_obj.full_name} | {user_link} | ID: <code>{user_id}</code>",
            parse_mode="HTML",
        )
    except Exception as e:
        print("ADMIN START REPORT ERROR:", repr(e), flush=True)

    await bot.send_message(
        user_id,
        f"Assalomu alaykum!\n"
        f"1 bet narxi: <b>{PRICE_PER_SLIDE:,} so‘m</b>.\n"
        f"Karta raqami: <code>{CARD_NUMBER}</code>\n"
        f"Sizning balansingiz: <b>{balance} bet</b>.\n\n"
        f"1) Quyidan paketni tanlang\n"
        f"2) Kartaga pul o‘tkazing va skrinshot yuboring\n"
        f"3) Tasdiqlangach PDF, DOCX, XLSX, TXT, rasm yoki matn yuboring.",
        parse_mode="HTML",
        reply_markup=pay_keyboard(),
    )


# --- Gemini & PPTX qismi ---
def _call_gemini_with_retry(input_payload, retries: int = 3) -> str:
    last_err = None
    for attempt in range(retries):
        try:
            interaction = client.interactions.create(
                model=MODEL_NAME,
                input=input_payload,
            )
            return interaction.output_text or ""
        except Exception as e:
            last_err = e
            msg = str(e).lower()
            if (
                "503" in msg
                or "unavailable" in msg
                or "429" in msg
                or "high demand" in msg
            ) and attempt < retries - 1:
                time.sleep(2 * (attempt + 1))
                continue
            raise
    raise last_err


async def gemini_extract_from_image(data: bytes, mime_type: str) -> str:
    def _call():
        b64_data = base64.b64encode(data).decode("utf-8")
        payload = [
            {
                "type": "text",
                "text": "Ushbu rasmdagi barcha matn va asosiy ma'lumotlarni o'zbek tilida tushunarli qilib chiqarib bering.",
            },
            {
                "type": "image",
                "data": b64_data,
                "mime_type": mime_type,
            },
        ]
        return _call_gemini_with_retry(payload)

    return await asyncio.to_thread(_call)


def extract_text_from_bytes(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()

    if ext == ".pdf":
        reader = PdfReader(io.BytesIO(data))
        pages = [(p.extract_text() or "").strip() for p in reader.pages]
        text = "\n\n".join(p for p in pages if p)
        return text or f"PDF fayl: {filename} (matn ajratib bo'lmadi)."

    if ext == ".docx":
        doc = docx.Document(io.BytesIO(data))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        text = "\n".join(parts)
        return text or f"DOCX fayl: {filename} (matn topilmadi)."

    if ext in {".xlsx", ".xls"}:
        wb = load_workbook(io.BytesIO(data), data_only=True)
        lines = []
        for sheet in wb.worksheets[:3]:
            lines.append(f"Varaq: {sheet.title}")
            for row in sheet.iter_rows(values_only=True, max_row=40):
                row_vals = [str(v) for v in row if v is not None and str(v).strip()]
                if row_vals:
                    lines.append(" | ".join(row_vals))
        text = "\n".join(lines)
        return text or f"Excel fayl: {filename}"

    if ext in {".txt", ".md", ".csv", ".json"}:
        return data.decode("utf-8", errors="ignore").strip()

    return f"Fayl nomi: {filename}\nHajmi: {len(data)} bayt"


def _fallback_slides_from_text(source_name: str, content: str, max_slides: int = 7) -> list[dict]:
    title_base = Path(source_name).stem or "Taqdimot"
    chunks = [p.strip() for p in content.splitlines() if p.strip()]
    if not chunks:
        chunks = ["Ma'lumotlar qisqa ko'rinishda tayyorlandi."]

    slides = []
    step = 4
    for idx in range(0, min(len(chunks), max_slides * step), step):
        part = chunks[idx : idx + step]
        slide_num = len(slides) + 1
        slides.append(
            {
                "title": f"{title_base} — {slide_num}-qism" if slide_num > 1 else title_base,
                "bullets": [line[:220] for line in part],
            }
        )
        if len(slides) >= max_slides:
            break
    return slides or [{"title": title_base, "bullets": [chunks[0][:220]]}]


def _build_styled_pptx(source_name: str, slides_data: list[dict]) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    bg_color = RGBColor(0xF3, 0xF6, 0xFA)
    navy = RGBColor(0x0F, 0x29, 0x42)
    gold = RGBColor(0xD4, 0xA0, 0x17)
    white = RGBColor(0xFF, 0xFF, 0xFF)
    text_dark = RGBColor(0x1E, 0x29, 0x3B)
    muted = RGBColor(0x64, 0x74, 0x8B)

    blank_layout = prs.slide_layouts[6]
    total = len(slides_data)

    for i, item in enumerate(slides_data, start=1):
        slide = prs.slides.add_slide(blank_layout)

        bg = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
        bg.fill.solid()
        bg.fill.fore_color.rgb = bg_color
        bg.line.fill.background()

        header = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.25))
        header.fill.solid()
        header.fill.fore_color.rgb = navy
        header.line.fill.background()

        accent = slide.shapes.add_shape(1, Inches(0), Inches(1.25), prs.slide_width, Inches(0.08))
        accent.fill.solid()
        accent.fill.fore_color.rgb = gold
        accent.line.fill.background()

        title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.22), Inches(11.8), Inches(0.85))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = str(item.get("title", "Sarlavha"))[:110]
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(28)
        p_title.font.bold = True
        p_title.font.color.rgb = white

        card = slide.shapes.add_shape(1, Inches(0.6), Inches(1.65), Inches(12.133), Inches(5.15))
        card.fill.solid()
        card.fill.fore_color.rgb = white
        card.line.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
        card.line.width = Pt(1)

        body_box = slide.shapes.add_textbox(Inches(1.0), Inches(1.95), Inches(11.35), Inches(4.55))
        tf_body = body_box.text_frame
        tf_body.word_wrap = True

        bullets = [str(b).strip() for b in (item.get("bullets") or []) if str(b).strip()]
        if not bullets:
            bullets = ["Asosiy tezislar tayyorlanmoqda."]

        for idx, b in enumerate(bullets[:5]):
            p = tf_body.paragraphs[0] if idx == 0 else tf_body.add_paragraph()
            p.text = f"•  {b[:260]}"
            p.space_after = Pt(14)
            p.font.name = "Calibri"
            p.font.size = Pt(20)
            p.font.color.rgb = text_dark

        footer_box = slide.shapes.add_textbox(Inches(0.6), Inches(6.95), Inches(12.133), Inches(0.4))
        tf_foot = footer_box.text_frame
        p_foot = tf_foot.paragraphs[0]
        p_foot.text = f"{Path(source_name).name}   |   {i} / {total}"
        p_foot.font.name = "Calibri"
        p_foot.font.size = Pt(12)
        p_foot.font.color.rgb = muted

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.read()


async def generate_and_send_pptx_for_user(
    user_id: int,
    source_name: str,
    content: str,
    user_obj: types.User | None = None,
):
    balance, _, _, _, _ = get_user(user_id)
    if balance <= 0:
        await bot.send_message(
            user_id,
            f"Balansingizda betlar yo‘q. Paket tanlang:\nKarta: <code>{CARD_NUMBER}</code>",
            parse_mode="HTML",
            reply_markup=pay_keyboard(),
        )
        return

    max_slides = min(balance, 20)
    trimmed = content[:18000]
    prompt = f"""
Quyidagi ma'lumotlar asosida o'zbek tilida 1 dan {max_slides} tagacha betdan iborat ixcham va aniq PowerPoint taqdimoti rejasini tuzing.
Javobni FAQAT quyidagi JSON formatida qaytaring, boshqa hech qanday matn yoki ``` belgilarini yozmang:
[
  {{"title": "Bet sarlavhasi", "bullets": ["1-punkt", "2-punkt", "3-punkt"]}}
]

Manba: {source_name}
Matn:
{trimmed}
"""

    slides_data = None
    try:
        raw_text = await asyncio.to_thread(_call_gemini_with_retry, prompt)
        clean_json = (
            raw_text.strip()
            .removeprefix("```json")
            .removeprefix("```")
            .removesuffix("```")
            .strip()
        )
        parsed = json.loads(clean_json)
        if isinstance(parsed, list) and parsed:
            slides_data = parsed[:max_slides]
    except Exception as e:
        err_msg = str(e).lower()
        if "503" in err_msg or "unavailable" in err_msg or "429" in err_msg:
            await bot.send_message(
                user_id,
                "Gemini modeli hozir vaqtincha band (503). Matn asosida "
                "tayyor dizayndagi taqdimot yuboryapman.",
            )
        slides_data = _fallback_slides_from_text(source_name, trimmed, max_slides=max_slides)

    used_slides = len(slides_data)
    if not deduct_slides_balance(user_id, used_slides):
        await bot.send_message(user_id, "Balans yetarli emas.", reply_markup=pay_keyboard())
        return

    pptx_bytes = _build_styled_pptx(source_name, slides_data)
    out_filename = f"{Path(source_name).stem or 'taqdimot'}.pptx"
    new_balance, _, _, _, _ = get_user(user_id)

    await bot.send_document(
        user_id,
        BufferedInputFile(pptx_bytes, filename=out_filename),
        caption=(
            f"Tayyor! «{source_name}» asosida {used_slides} betli taqdimot yaratildi.\n"
            f"Yechib olindi: {used_slides} bet ({used_slides * PRICE_PER_SLIDE:,} so‘m)\n"
            f"Qolgan balans: {new_balance} bet"
        ),
    )

    try:
        user_info = f"{user_obj.full_name} ({format_user_link(user_obj)})" if user_obj else f"ID: <code>{user_id}</code>"
        await bot.send_message(
            ADMIN_ID,
            f"📊 Taqdimot tayyorlandi!\n"
            f"Foydalanuvchi: {user_info} | ID: <code>{user_id}</code>\n"
            f"Fayl: <code>{source_name}</code>\n"
            f"Yechib olindi: <b>{used_slides} bet</b> ({used_slides * PRICE_PER_SLIDE:,} so‘m)\n"
            f"Qolgan balans: <b>{new_balance} bet</b>",
            parse_mode="HTML",
        )
    except Exception as e:
        print("ADMIN REPORT ERROR:", repr(e), flush=True)


# --- Komandalar va to'lov oqimi ---
@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    if not await require_subscription(message):
        return
    await send_start_menu(message.from_user.id, message.from_user)


@dp.callback_query(F.data == "check_sub")
async def cb_check_sub(callback: types.CallbackQuery):
    if not await is_subscribed(callback.from_user.id):
        await callback.answer("Hali kanalga a’zo bo‘lmagansiz!", show_alert=True)
        return
    try:
        await callback.message.delete()
    except Exception:
        pass
    await callback.answer("Obuna tasdiqlandi!")
    await send_start_menu(callback.from_user.id, callback.from_user)


@dp.callback_query(F.data.startswith("buy:"))
async def cb_buy(callback: types.CallbackQuery):
    if not await require_subscription(callback):
        return
    slides_count = int(callback.data.split(":")[1])
    amount = slides_count * PRICE_PER_SLIDE
    set_waiting_receipt(callback.from_user.id, slides_count, 1)

    await callback.message.answer(
        f"Tanlandi: <b>{slides_count} bet</b> — <b>{amount:,} so‘m</b>.\n"
        f"Karta: <code>{CARD_NUMBER}</code>\n\n"
        f"Pulni o‘tkazing va <b>to‘lov skrinshotini</b> shu yerga rasm qilib yuboring.",
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("approve:"))
async def cb_approve(callback: types.CallbackQuery):
    if callback.from_user.id != ADMIN_ID:
        await callback.answer("Faqat admin tasdiqlay oladi.", show_alert=True)
        return

    _, uid_str, count_str = callback.data.split(":")
    target_user_id = int(uid_str)
    slides_count = int(count_str)

    add_slides_balance(target_user_id, slides_count)
    set_waiting_receipt(target_user_id, 0, 0)
    new_balance, _, _, pending_source, pending_content = get_user(target_user_id)

    try:
        await callback.message.edit_caption(
            caption=(callback.message.caption or "")
            + f"\n\n✅ TASDIQLANDI: +{slides_count} bet (balans: {new_balance})"
        )
    except Exception:
        pass

    await bot.send_message(
        target_user_id,
        f"✅ To‘lovingiz tasdiqlandi! Balansingizga <b>+{slides_count} bet</b> qo‘shildi.\n"
        f"Jami balans: <b>{new_balance} bet</b>.",
        parse_mode="HTML",
    )
    await callback.answer("Tasdiqlandi.")

    if pending_content:
        set_pending_job(target_user_id, None, None)
        await bot.send_message(
            target_user_id,
            f"Slayd tayyorlashni boshlayman («{pending_source or 'matn.txt'}»)...",
        )
        await generate_and_send_pptx_for_user(
            user_id=target_user_id,
            source_name=pending_source or "matn.txt",
            content=pending_content,
        )
    else:
        await bot.send_message(
            target_user_id,
            "Endi slayd yasash uchun mavzu, matn, rasm yoki fayl yuboring.",
        )


@dp.callback_query(F.data.startswith("reject:"))
async def cb_reject(callback: types.CallbackQuery):
    if callback.from_user.id != ADMIN_ID:
        await callback.answer("Faqat admin rad eta oladi.", show_alert=True)
        return

    _, uid_str, count_str = callback.data.split(":")
    target_user_id = int(uid_str)
    slides_count = int(count_str)

    set_waiting_receipt(target_user_id, 0, 0)
    try:
        await callback.message.edit_caption(
            caption=(callback.message.caption or "") + "\n\n❌ RAD ETILDI"
        )
    except Exception:
        pass

    await bot.send_message(
        target_user_id,
        f"❌ To‘lov skrinshoti ({slides_count} bet uchun) tasdiqlanmadi. "
        f"Qayta urinib ko‘ring yoki admin bilan bog‘laning.",
        reply_markup=pay_keyboard(),
    )
    await callback.answer("Rad etildi.")


@dp.message(F.photo)
async def handle_photo(message: types.Message):
    if not await require_subscription(message):
        return
    user_id = message.from_user.id
    _, pending_slides, waiting_receipt, _, _ = get_user(user_id)

    if waiting_receipt == 1 and pending_slides > 0:
        photo = message.photo[-1]
        amount = pending_slides * PRICE_PER_SLIDE
        user_link = format_user_link(message.from_user)

        await message.answer(
            "To‘lov skrinshoti qabul qilindi. Admin to‘lovingizni tasdiqlagach, "
            "sizga xabar beramiz va slayd tayyorlashni boshlaymiz."
        )

        try:
            await bot.send_photo(
                chat_id=ADMIN_ID,
                photo=photo.file_id,
                caption=(
                    f"💳 Yangi to‘lov skrinshoti!\n"
                    f"Foydalanuvchi: {message.from_user.full_name} ({user_link})\n"
                    f"ID: <code>{user_id}</code>\n"
                    f"Paket: <b>{pending_slides} bet</b> ({amount:,} so‘m)"
                ),
                parse_mode="HTML",
                reply_markup=admin_approve_keyboard(user_id, pending_slides),
            )
        except Exception as e:
            print("ADMIN SEND PHOTO ERROR:", repr(e), flush=True)
            await message.answer(
                "Skrinshotni adminga yuborishda vaqtincha xatolik bo‘ldi. "
                "Iltimos, birozdan so‘ng qayta yuboring."
            )
        return

    photo = message.photo[-1]
    buf = io.BytesIO()
    await bot.download(photo, destination=buf)
    data = buf.getvalue()

    text = await gemini_extract_from_image(data, "image/jpeg")
    if not await ensure_has_balance(message, source_name="rasm.jpg", content=text):
        return

    await message.answer(
        "Rasm qabul qilindi, taqdimot tayyorlashni boshladim...\n"
        "Jarayon 6–10 daqiqagacha cho‘zilishi mumkin, iltimos kuting."
    )
    await generate_and_send_pptx_for_user(
        user_id=user_id,
        source_name="rasm.jpg",
        content=text,
        user_obj=message.from_user,
    )


@dp.message(F.document)
async def handle_document(message: types.Message):
    if not await require_subscription(message):
        return
    doc = message.document
    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    data = buf.getvalue()
    name = doc.file_name or "fayl"

    ext = Path(name).suffix.lower()
    if ext in {".png", ".jpg", ".jpeg", ".webp"}:
        mime = doc.mime_type or "image/jpeg"
        text = await gemini_extract_from_image(data, mime)
    else:
        text = extract_text_from_bytes(name, data)

    if not await ensure_has_balance(message, source_name=name, content=text):
        return

    await message.answer(
        "Fayl qabul qilindi, taqdimot tayyorlashni boshladim...\n"
        "Jarayon 6–10 daqiqagacha cho‘zilishi mumkin, iltimos kuting."
    )
    await generate_and_send_pptx_for_user(
        user_id=message.from_user.id,
        source_name=name,
        content=text,
        user_obj=message.from_user,
    )


@dp.message(F.video | F.audio | F.voice | F.video_note | F.animation)
async def handle_media(message: types.Message):
    if not await require_subscription(message):
        return
    media = (
        message.video
        or message.audio
        or message.voice
        or message.video_note
        or message.animation
    )
    name = getattr(media, "file_name", None) or f"{message.content_type}.bin"
    size = getattr(media, "file_size", 0) or 0
    info = f"Fayl turi: {message.content_type}\nNomi: {name}\nHajmi: {size} bayt"

    if not await ensure_has_balance(message, source_name=name, content=info):
        return

    await message.answer(
        "Media qabul qilindi, taqdimot tayyorlashni boshladim...\n"
        "Jarayon 6–10 daqiqagacha cho‘zilishi mumkin, iltimos kuting."
    )
    await generate_and_send_pptx_for_user(
        user_id=message.from_user.id,
        source_name=name,
        content=info,
        user_obj=message.from_user,
    )


@dp.message(F.text)
async def handle_text(message: types.Message):
    if not await require_subscription(message):
        return
    if not await ensure_has_balance(message, source_name="matn.txt", content=message.text):
        return

    print("TEXT RECEIVED:", message.text, flush=True)
    await message.answer(
        "Matn qabul qilindi, taqdimot tayyorlashni boshladim...\n"
        "Jarayon hajm va server yuklamasiga qarab 6–10 daqiqagacha cho‘zilishi mumkin, iltimos kuting."
    )
    try:
        await generate_and_send_pptx_for_user(
            user_id=message.from_user.id,
            source_name="matn.txt",
            content=message.text,
            user_obj=message.from_user,
        )
    except Exception as e:
        print("PPTX ERROR:", repr(e), flush=True)
        await message.answer(f"Xatolik: {e}")


async def main():
    init_db()
    threading.Thread(target=run_flask, daemon=True).start()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
