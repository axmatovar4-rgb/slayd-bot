import asyncio
import base64
import io
import json
import os
import threading
from pathlib import Path

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import CommandStart
from aiogram.types import BufferedInputFile
from flask import Flask
from google import genai
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader
import docx

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
MODEL_NAME = "gemini-helium"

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


import time
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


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


def _fallback_slides_from_text(source_name: str, content: str) -> list[dict]:
    title_base = Path(source_name).stem or "Taqdimot"
    chunks = [p.strip() for p in content.splitlines() if p.strip()]
    if not chunks:
        chunks = ["Ma'lumotlar qisqa ko'rinishda tayyorlandi."]

    slides = []
    step = 4
    for idx in range(0, min(len(chunks), 24), step):
        part = chunks[idx : idx + step]
        slide_num = len(slides) + 1
        slides.append(
            {
                "title": f"{title_base} — {slide_num}-qism" if slide_num > 1 else title_base,
                "bullets": [line[:220] for line in part],
            }
        )
    return slides[:7]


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

        # Fon
        bg = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
        bg.fill.solid()
        bg.fill.fore_color.rgb = bg_color
        bg.line.fill.background()

        # Yuqori banner
        header = slide.shapes.add_shape(1, Inches(0), Inches(0), prs.slide_width, Inches(1.25))
        header.fill.solid()
        header.fill.fore_color.rgb = navy
        header.line.fill.background()

        # Tilla chiziq
        accent = slide.shapes.add_shape(1, Inches(0), Inches(1.25), prs.slide_width, Inches(0.08))
        accent.fill.solid()
        accent.fill.fore_color.rgb = gold
        accent.line.fill.background()

        # Sarlavha
        title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.22), Inches(11.8), Inches(0.85))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = str(item.get("title", "Sarlavha"))[:110]
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(28)
        p_title.font.bold = True
        p_title.font.color.rgb = white

        # Oq kartochka
        card = slide.shapes.add_shape(1, Inches(0.6), Inches(1.65), Inches(12.133), Inches(5.15))
        card.fill.solid()
        card.fill.fore_color.rgb = white
        card.line.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
        card.line.width = Pt(1)

        # Bullet matnlar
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

        # Footer (manba va slayd raqami)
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


async def generate_and_send_pptx(message: types.Message, source_name: str, content: str):
    trimmed = content[:18000]
    prompt = f"""
Quyidagi ma'lumotlar asosida o'zbek tilida 5-7 ta slayddan iborat ixcham va aniq PowerPoint taqdimoti rejasini tuzing.
Javobni FAQAT quyidagi JSON formatida qaytaring, boshqa hech qanday matn yoki ``` belgilarini yozmang:
[
  {{"title": "Slayd sarlavhasi", "bullets": ["1-punkt", "2-punkt", "3-punkt"]}}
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
            slides_data = parsed
    except Exception as e:
        err_msg = str(e).lower()
        if "503" in err_msg or "unavailable" in err_msg or "429" in err_msg:
            await message.answer(
                "Gemini modeli hozir vaqtincha band (503). Xato matnisiz, matn asosida "
                "tayyor dizayndagi taqdimot yuboryapman."
            )
        slides_data = _fallback_slides_from_text(source_name, trimmed)

    pptx_bytes = _build_styled_pptx(source_name, slides_data)
    out_filename = f"{Path(source_name).stem or 'taqdimot'}.pptx"
    await message.answer_document(
        BufferedInputFile(pptx_bytes, filename=out_filename),
        caption=f"Tayyor! «{source_name}» asosida dizaynli taqdimot yaratildi.",
    )


async def generate_and_send_pptx(message: types.Message, source_name: str, content: str):
    trimmed = content[:18000]
    prompt = f"""
Quyidagi ma'lumotlar asosida o'zbek tilida 5-8 ta slayddan iborat chiroyli va qisqa PowerPoint taqdimoti rejasini tuzing.
Javobni FAQAT quyidagi JSON formatida qaytaring, boshqa hech qanday matn yoki ``` belgilarini yozmang:
[
  {{"title": "Slayd sarlavhasi", "bullets": ["1-punkt", "2-punkt", "3-punkt"]}}
]

Manba: {source_name}
Matn:
{trimmed}
"""

    def _call_gemini():
        interaction = client.interactions.create(
            model=MODEL_NAME,
            input=prompt,
        )
        return interaction.output_text or "[]"

    try:
        raw_text = await asyncio.to_thread(_call_gemini)
        clean_json = (
            raw_text.strip()
            .removeprefix("```json")
            .removeprefix("```")
            .removesuffix("```")
            .strip()
        )
        slides_data = json.loads(clean_json)
        if not isinstance(slides_data, list) or not slides_data:
            raise ValueError("Empty slides")
    except Exception as e:
        slides_data = [
            {
                "title": Path(source_name).stem or "Taqdimot",
                "bullets": [
                    f"Eslatma: {e}",
                    trimmed[:500] + ("..." if len(trimmed) > 500 else ""),
                ],
            }
        ]

    prs = Presentation()
    for item in slides_data:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = str(item.get("title", "Sarlavha"))[:120]
        body = slide.placeholders[1].text_frame
        bullets = item.get("bullets") or []
        if bullets:
            body.text = str(bullets[0])[:400]
            for b in bullets[1:]:
                p = body.add_paragraph()
                p.text = str(b)[:400]
                p.level = 0

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)

    out_filename = f"{Path(source_name).stem or 'taqdimot'}.pptx"
    await message.answer_document(
        BufferedInputFile(out_buf.read(), filename=out_filename),
        caption=f"Tayyor! «{source_name}» asosida taqdimot yaratildi.",
    )


@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    await message.answer(
        "Assalomu alaykum! Menga istalgan fayl (PDF, DOCX, XLSX, TXT, rasm yoki boshqa hujjat) "
        "yuboring — men undan PowerPoint (.pptx) taqdimot yasab beraman."
    )


@dp.message(F.document)
async def handle_document(message: types.Message):
    doc = message.document
    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    data = buf.getvalue()
    name = doc.file_name or "fayl"

    await message.answer("Fayl qabul qilindi, taqdimot tayyorlayapman...")
    ext = Path(name).suffix.lower()
    if ext in {".png", ".jpg", ".jpeg", ".webp"}:
        mime = doc.mime_type or "image/jpeg"
        text = await gemini_extract_from_image(data, mime)
    else:
        text = extract_text_from_bytes(name, data)

    await generate_and_send_pptx(message, source_name=name, content=text)


@dp.message(F.photo)
async def handle_photo(message: types.Message):
    photo = message.photo[-1]
    buf = io.BytesIO()
    await bot.download(photo, destination=buf)
    data = buf.getvalue()

    await message.answer("Rasm qabul qilindi, matnini o‘qib taqdimot tayyorlayapman...")
    text = await gemini_extract_from_image(data, "image/jpeg")
    await generate_and_send_pptx(message, source_name="rasm.jpg", content=text)


@dp.message(F.video | F.audio | F.voice | F.video_note | F.animation)
async def handle_media(message: types.Message):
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
    await message.answer("Media qabul qilindi, taqdimot tayyorlayapman...")
    await generate_and_send_pptx(message, source_name=name, content=info)


@dp.message(F.text)
async def handle_text(message: types.Message):
    print("TEXT RECEIVED:", message.text, flush=True)
    await message.answer("Matn qabul qilindi, taqdimot tayyorlayapman...")
    try:
        await generate_and_send_pptx(message, source_name="matn.txt", content=message.text)
    except Exception as e:
        print("PPTX ERROR:", repr(e), flush=True)
        await message.answer(f"Xatolik: {e}")
async def main():
    threading.Thread(target=run_flask, daemon=True).start()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
