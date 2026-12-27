import io
import os
from pathlib import Path
from aiogram import F, types
from pypdf import PdfReader
from docx import Document
from openpyxl import load_workbook


def extract_text_from_bytes(filename: str, data: bytes) -> str:
    ext = Path(filename or "").suffix.lower()

    # 1. PDF
    if ext == ".pdf":
        reader = PdfReader(io.BytesIO(data))
        parts = []
        for i, page in enumerate(reader.pages, start=1):
            txt = (page.extract_text() or "").strip()
            if txt:
                parts.append(f"--- Bet {i} ---\n{txt}")
        return "\n\n".join(parts)

    # 2. Word (.docx)
    if ext == ".docx":
        doc = Document(io.BytesIO(data))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                if row_text.strip(" |"):
                    parts.append(row_text)
        return "\n".join(parts)

    # 3. Excel (.xlsx)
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

    # 4. Oddiy matnli fayllar va boshqa ko'plab kengaytmalar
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

    # 5. Boshqa har qanday fayl (masalan .pptx, .rtf, .zip, noma'lum format)
    # Avval matn bo'lsa o'qib ko'ramiz, juda ko'p "axlat" bo'lsa qisqartiramiz
    decoded = data.decode("utf-8", errors="ignore")
    printable_ratio = sum(ch.isprintable() or ch in "\r\n\t" for ch in decoded) / max(len(decoded), 1)
    if printable_ratio > 0.75 and decoded.strip():
        return decoded

    return f"Fayl nomi: {filename}\nHajmi: {len(data)} bayt\nFormat: {ext or 'noma’lum'}"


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

    # Agar rasm fayli hujjat (document) ko'rinishida yuborilgan bo'lsa
    if ext in {".jpg", ".jpeg", ".png", ".webp"}:
        # Bu yerda Gemini'ga rasm + prompt yuborib slayd matnini oling
        extracted_text = await gemini_extract_from_image(data, doc.mime_type or "image/jpeg")
    else:
        extracted_text = extract_text_from_bytes(doc.file_name or "fayl", data)
        # Skanerlangan PDF bo'lsa (matn bo'sh chiqsa)
        if ext == ".pdf" and len(extracted_text.strip()) < 30:
            extracted_text = (
                f"PDF fayl («{doc.file_name}») skanerlangan ko‘rinadi yoki matni ajralmadi. "
                f"Mavzu bo‘yicha qisqa taqdimot tayyorlang."
            )

    # Juda uzun matnni Gemini limitiga moslab kesish
    max_chars = 35000
    if len(extracted_text) > max_chars:
        extracted_text = extracted_text[:max_chars] + "\n\n[Matn qisqartirildi]"

    await generate_and_send_pptx(message, source_name=doc.file_name or "taqdimot", content=extracted_text)
