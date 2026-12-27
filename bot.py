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


async def gemini_extract_from_image(data: bytes, mime_type: str) -> str:
    def _call():
        b64_data = base64.b64encode(data).decode("utf-8")
        interaction = client.interactions.create(
            model=MODEL_NAME,
            input=[
                {
                    "type": "text",
                    "text": "Ushbu rasmdagi barcha matn va asosiy ma'lumotlarni o'zbek tilida tushunarli qilib chiqarib bering.",
                },
                {
                    "type": "image",
                    "data": b64_data,
                    "mime_type": mime_type,
                },
            ],
        )
        return interaction.output_text or ""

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
        return "\n".join(parts) or f"DOCX fayl: {filename}"

    if ext == ".xlsx":
        wb = load_workbook(io.BytesIO(data), data_only=True)
        lines = []
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            lines.append(f"[Sheet: {sheet}]")
            for row in ws.iter_rows(values_only=True):
                vals = [str(v) for v in row if v is not None]
                if vals:
                    lines.append(" | ".join(vals))
        return "\n".join(lines) or f"XLSX fayl: {filename}"

    if ext in {".txt", ".md", ".csv", ".json", ".py", ".log"}:
        return data.decode("utf-8", errors="replace")

    return f"Fayl nomi: {filename}\nKengaytma: {ext or 'noma’lum'}\nHajmi: {len(data)} bayt"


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
