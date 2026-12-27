import asyncio
import io
import json
import os
import threading
from pathlib import Path

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import CommandStart
from aiogram.types import BufferedInputFile
from docx import Document
from flask import Flask
from google import genai
from google.genai import types as genai_types
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader

# 1. Sozlamalar (Render Environment Variables'dan olinadi)
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_TOKEN")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")

if not TELEGRAM_TOKEN or not GEMINI_API_KEY:
    raise ValueError("TELEGRAM_TOKEN yoki GEMINI_API_KEY topilmadi!")

bot = Bot(token=TELEGRAM_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)

# 2. Render uxlab qolmasligi uchun Flask server
app = Flask(__name__)


@app.route("/")
def home():
    return "Slayd-bot ishlayapti!"


def run_flask():
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)


# 3. Har qanday fayldan matn ajratib olish
def extract_text_from_bytes(filename: str, data: bytes) -> str:
    ext = Path(filename or "").suffix.lower()

    # PDF
    if ext == ".pdf":
        reader = PdfReader(io.BytesIO(data))
        parts = []
        for i, page in enumerate(reader.pages, start=1):
            txt = (page.extract_text() or "").strip()
            if txt:
                parts.append(f"--- Bet {i} ---\n{txt}")
        return "\n\n".join(parts)

    # Word (.docx)
    if ext == ".docx":
        doc = Document(io.BytesIO(data))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                if row_text.strip(" |"):
                    parts.append(row_text)
        return "\n".join(parts)

    # Excel (.xlsx)
    if ext == ".xlsx":
        wb = load_workbook(io.BytesIO(data), data_only=True)
        parts = []
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            parts.append(f"--- Varaq: {sheet} ---")
            for row in ws.iter_rows(values_only=True):
                vals = [str(v) for v in row if v is not None]
                if vals:
                    parts.append(" | ".join(vals))
        return "\n".join(parts)

    # Oddiy matnli fayllar
    text_exts = {
        ".txt", ".md", ".csv", ".tsv", ".json", ".xml", ".html", ".htm",
        ".py", ".js", ".ts", ".css", ".yaml", ".yml", ".ini", ".cfg", ".log"
    }
    if ext in text_exts or ext == "":
        for enc in ("utf-8", "utf-16", "cp1251", "latin-1"):
            try:
                return data.decode(enc)
            except UnicodeDecodeError:
                continue
        return data.decode("utf-8", errors="ignore")

    # Boshqa har qanday fayl
    decoded = data.decode("utf-8", errors="ignore")
    printable_ratio = sum(
        ch.isprintable() or ch in "\r\n\t" for ch in decoded
    ) / max(len(decoded), 1)
    if printable_ratio > 0.75 and decoded.strip():
        return decoded

    return f"Fayl nomi: {filename}\nHajmi: {len(data)} bayt\nFormat: {ext or 'noma’lum'}"


# 4. Rasmdan Gemini orqali matn olish
async def gemini_extract_from_image(data: bytes, mime_type: str) -> str:
    def _call():
        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[
                genai_types.Part.from_bytes(data=data, mime_type=mime_type),
                "Ushbu rasmdagi barcha matn va asosiy ma'lumotlarni o'zbek tilida tushunarli qilib chiqarib bering."
            ],
        )
        return response.text or ""

    return await asyncio.to_thread(_call)


# 5. Gemini orqali slayd rejasini tuzish va PowerPoint (.pptx) yasash
async def generate_and_send_pptx(message: types.Message, source_name: str, content: str):
    prompt = f"""
Quyidagi ma'lumotlar asosida o'zbek tilida 5-8 ta slayddan iborat chiroyli va qisqa PowerPoint taqdimoti rejasini tuzing.
Javobni FAQAT quyidagi JSON formatida qaytaring, boshqa hech qanday matn yoki ``` belgilarini yozmang:
[
  {{"title": "Slayd sarlavhasi", "bullets": ["1-punkt", "2-punkt", "3-punkt"]}}
]

Manba: {source_name}
Matn:
{content}
"""

    def _call_gemini():
        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
        )
        return response.text or "[]"

    try:
        raw_text = await asyncio.to_thread(_call_gemini)
        clean_json = raw_text.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
        slides_data = json.loads(clean_json)
    except Exception:
        # Agar JSON parse bo'lmasa, oddiy bitta slaydga joylaymiz
        slides_data = [
            {
                "title": Path(source_name).stem or "Taqdimot",
                "bullets": [content[:500] + ("..." if len(content) > 500 else "")]
            }
        ]

    # PowerPoint faylini yaratish
    prs = Presentation()
    for item in slides_data:
        slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(slide_layout)
        slide.shapes.title.text = str(item.get("title", "Sarlavha"))
        body = slide.placeholders[1].text_frame
        bullets = item.get("bullets", [])
        if bullets:
            body.text = str(bullets[0])
            for b in bullets[1:]:
                p = body.add_paragraph()
                p.text = str(b)
                p.level = 0

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)

    out_filename = f"{Path(source_name).stem or 'taqdimot'}.pptx"
    await message.answer_document(
        BufferedInputFile(out_buf.read(), filename=out_filename),
        caption=f"Tayyor! «{source_name}» asosida taqdimot yaratildi."
    )


# 6. Telegram buyruqlari va handlerlar
@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    await message.answer(
        "Assalomu alaykum! Menga matn, rasm yoki har qanday fayl (.pdf, .docx, .xlsx, .txt va boshqalar) yuboring — "
        "men uni PowerPoint (.pptx) slaydga aylantirib beraman."
    )


@dp.message(F.document)
async def handle_document(message: types.Message):
    doc = message.document
    if doc.file_size and doc.file_size > 20 * 1024 * 1024:
        await message.answer("Fayl 20 MB dan katta ekan. Kichikroq fayl yuboring.")
        return

    await message.answer(f"«{doc.file_name}» qabul qilindi, tahlil qilyapman...")

    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    data = buf.getvalue()
    ext = Path(doc.file_name or "").suffix.lower()

    if ext in {".jpg", ".jpeg", ".png", ".webp"}:
        extracted_text = await gemini_extract_from_image(data, doc.mime_type or "image/jpeg")
    else:
        extracted_text = extract_text_from_bytes(doc.file_name or "fayl", data)
        if ext == ".pdf" and len(extracted_text.strip()) < 30:
            extracted_text = (
                f"PDF fayl («{doc.file_name}») skanerlangan ko‘rinadi yoki matni ajralmadi. "
                f"Mavzu bo‘yicha qisqa taqdimot tayyorlang."
            )

    max_chars = 35000
    if len(extracted_text) > max_chars:
        extracted_text = extracted_text[:max_chars] + "\n\n[Matn qisqartirildi]"

    await generate_and_send_pptx(message, source_name=doc.file_name or "taqdimot", content=extracted_text)


@dp.message(F.photo)
async def handle_photo(message: types.Message):
    await message.answer("Rasm qabul qilindi, tahlil qilyapman...")
    photo = message.photo[-1]
    buf = io.BytesIO()
    await bot.download(photo, destination=buf)
    extracted_text = await gemini_extract_from_image(buf.getvalue(), "image/jpeg")
    await generate_and_send_pptx(message, source_name="rasm_taqdimot", content=extracted_text)


@dp.message(F.text)
async def handle_text(message: types.Message):
    if message.text.startswith("/"):
        return
    await message.answer("Matn qabul qilindi, slayd tayyorlayapman...")
    await generate_and_send_pptx(message, source_name="matn_taqdimot", content=message.text)


# 7. Bot va Flask serverni birga ishga tushirish
async def main():
    threading.Thread(target=run_flask, daemon=True).start()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
