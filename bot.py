import asyncio
import io
import logging
import os
import tempfile
from threading import Thread

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import Command
from aiogram.types import BufferedInputFile
from flask import Flask
from google import genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pypdf import PdfReader

# 1. Render / UptimeRobot uchun kichik veb-server
app = Flask(__name__)

@app.route("/")
def home():
    return "Slayd bot 24/7 ishlayapti!"

def run_web():
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)

# 2. Kalitlar
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_TOKEN", "")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")

if not TELEGRAM_TOKEN or not GEMINI_API_KEY:
    raise RuntimeError("TELEGRAM_TOKEN va GEMINI_API_KEY muhit o'zgaruvchilarini kiriting!")

bot = Bot(token=TELEGRAM_TOKEN)
dp = Dispatcher()
ai_client = genai.Client(api_key=GEMINI_API_KEY)

def extract_pdf_text(file_bytes: bytes) -> str:
    reader = PdfReader(io.BytesIO(file_bytes))
    parts = []
    for page in reader.pages:
        txt = page.extract_text()
        if txt:
            parts.append(txt)
    return "\n".join(parts).strip()

def generate_slides_json(source_text: str) -> list[dict]:
    prompt = (
        "Quyidagi matn asosida 6-8 ta taqdimot slaydi tayyorla. "
        "Faqat JSON massiv qaytar: "
        '[{"title": "Slayd sarlavhasi", "bullets": ["qisqa tezis 1", "qisqa tezis 2"]}]. '
        "Matn o'zbek tilida bo'lsa, slaydlar ham o'zbek tilida bo'lsin.\n\n"
        f"MATN:\n{source_text[:15000]}"
    )
    response = ai_client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
        config={"response_mime_type": "application/json"},
    )
    import json
    data = json.loads(response.text)
    if not isinstance(data, list) or not data:
        raise ValueError("Slayd tuzilmasi bo'sh qaytdi.")
    return data

def build_pptx(slides_data: list[dict]) -> bytes:
    prs = Presentation()
    blank_layout = prs.slide_layouts[6]

    for item in slides_data:
        slide = prs.slides.add_slide(blank_layout)
        title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.5), Inches(12.0), Inches(1.0))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = str(item.get("title", "Slayd"))
        p_title.font.size = Pt(30)
        p_title.font.bold = True

        body_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.7), Inches(11.5), Inches(4.8))
        tf_body = body_box.text_frame
        tf_body.word_wrap = True
        bullets = item.get("bullets", [])
        for idx, bullet in enumerate(bullets):
            p = tf_body.paragraphs[0] if idx == 0 else tf_body.add_paragraph()
            p.text = f"• {bullet}"
            p.font.size = Pt(20)
            p.space_after = Pt(12)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()

@dp.message(Command("start"))
async def start_handler(message: types.Message):
    await message.answer(
        "Assalomu alaykum! Menga matn, .txt yoki .pdf fayl yuboring — "
        "men undan tayyor PowerPoint (.pptx) slayd yasab beraman."
    )

@dp.message(F.document)
async def doc_handler(message: types.Message):
    doc = message.document
    name = (doc.file_name or "").lower()
    if not (name.endswith(".pdf") or name.endswith(".txt")):
        await message.answer("Hozircha faqat .pdf va .txt fayllarni qo'llab-quvvatlayman.")
        return

    status = await message.answer("Fayl o'qilyapti va slayd tayyorlanyapti...")
    with tempfile.NamedTemporaryFile(delete=False) as tmp:
        tmp_path = tmp.name

    try:
        await bot.download(doc, destination=tmp_path)
        with open(tmp_path, "rb") as f:
            raw = f.read()

        if name.endswith(".pdf"):
            text = extract_pdf_text(raw)
        else:
            text = raw.decode("utf-8", errors="ignore").strip()

        if not text:
            await status.edit_text("Fayldan matn ajratib bo'lmadi.")
            return

        slides = generate_slides_json(text)
        pptx_bytes = build_pptx(slides)
        out_name = (doc.file_name or "taqdimot").rsplit(".", 1)[0] + ".pptx"
        await message.answer_document(BufferedInputFile(pptx_bytes, filename=out_name))
        await status.delete()
    except Exception as e:
        logging.exception("Slayd yaratishda xato")
        await status.edit_text(f"Xatolik yuz berdi: {e}")
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

@dp.message(F.text)
async def text_handler(message: types.Message):
    if len(message.text.strip()) < 15:
        await message.answer("Iltimos, slayd yasash uchun batafsilroq matn yuboring.")
        return
    status = await message.answer("Matn asosida slayd tayyorlanyapti...")
    try:
        slides = generate_slides_json(message.text)
        pptx_bytes = build_pptx(slides)
        await message.answer_document(BufferedInputFile(pptx_bytes, filename="taqdimot.pptx"))
        await status.delete()
    except Exception as e:
        logging.exception("Slayd yaratishda xato")
        await status.edit_text(f"Xatolik yuz berdi: {e}")

async def main():
    logging.basicConfig(level=logging.INFO)
    Thread(target=run_web, daemon=True).start()
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
