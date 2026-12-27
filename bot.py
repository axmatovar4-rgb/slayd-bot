MODEL_NAME = "gemini-helium"


async def gemini_extract_from_image(data: bytes, mime_type: str) -> str:
    def _call():
        import base64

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
    except Exception:
        slides_data = [
            {
                "title": Path(source_name).stem or "Taqdimot",
                "bullets": [content[:500] + ("..." if len(content) > 500 else "")],
            }
        ]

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
        caption=f"Tayyor! «{source_name}» asosida taqdimot yaratildi.",
    )
