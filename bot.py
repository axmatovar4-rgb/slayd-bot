import json
import sqlite3
from dataclasses import dataclass
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

THEMES = {
    "navy_gold": {
        "bg": RGBColor(15, 23, 42),
        "card": RGBColor(30, 41, 59),
        "accent": RGBColor(245, 158, 11),
        "text": RGBColor(248, 250, 252),
        "muted": RGBColor(148, 163, 184),
        "font": "Calibri",
    },
    "emerald_pro": {
        "bg": RGBColor(244, 247, 245),
        "card": RGBColor(255, 255, 255),
        "accent": RGBColor(5, 150, 105),
        "text": RGBColor(17, 24, 39),
        "muted": RGBColor(75, 85, 99),
        "font": "Arial",
    },
}

def init_billing_db(db_path: str = "bot_billing.db"):
    with sqlite3.connect(db_path) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                free_trial_used INTEGER DEFAULT 0,
                paid_credits INTEGER DEFAULT 0
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS slide_prefs (
                user_id INTEGER PRIMARY KEY,
                theme_key TEXT DEFAULT 'navy_gold',
                custom_hex TEXT,
                font_name TEXT DEFAULT 'Calibri',
                layout_style TEXT DEFAULT 'mixed',
                decor_style TEXT DEFAULT 'geometric'
            )
        """)

def can_generate_free_or_paid(conn, user_id: int) -> tuple[bool, str]:
    row = conn.execute(
        "SELECT free_trial_used, paid_credits FROM users WHERE user_id = ?",
        (user_id,),
    ).fetchone()
    if not row:
        conn.execute("INSERT INTO users (user_id, free_trial_used, paid_credits) VALUES (?, 0, 0)", (user_id,))
        return True, "trial"
    free_used, credits = row
    if free_used == 0:
        return True, "trial"
    if credits > 0:
        return True, "paid"
    return False, "none"

def consume_quota(conn, user_id: int, mode: str):
    if mode == "trial":
        conn.execute("UPDATE users SET free_trial_used = 1 WHERE user_id = ?", (user_id,))
    elif mode == "paid":
        conn.execute("UPDATE users SET paid_credits = MAX(paid_credits - 1, 0) WHERE user_id = ?", (user_id,))

def build_styled_pptx(slides_data: list[dict], prefs: dict, out_path: str):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    theme = THEMES.get(prefs["theme_key"], THEMES["navy_gold"]).copy()
    if prefs.get("custom_hex"):
        h = prefs["custom_hex"].lstrip("#")
        theme["accent"] = RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    font_name = prefs.get("font_name") or theme["font"]

    for idx, item in enumerate(slides_data, start=1):
        slide = prs.slides.add_slide(blank)

        # Fon
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        bg.fill.solid()
        bg.fill.fore_color.rgb = theme["bg"]
        bg.line.fill.background()

        # Bezak (mavzuga mos geometrik aksent)
        if prefs.get("decor_style") != "none":
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.22), prs.slide_height)
            bar.fill.solid()
            bar.fill.fore_color.rgb = theme["accent"]
            bar.line.fill.background()

        # Sarlavha
        tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.55), Inches(11.5), Inches(1.0))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = item["title"]
        p.font.name = font_name
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = theme["text"]

        # Kontent kartochkasi
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.8), Inches(11.7), Inches(4.7)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = theme["card"]
        card.line.color.rgb = theme["accent"]
        card.line.width = Pt(1.25)

        ctf = card.text_frame
        ctf.word_wrap = True
        ctf.margin_left = Inches(0.45)
        ctf.margin_top = Inches(0.35)
        for i, bullet in enumerate(item.get("bullets", [])[:5]):
            bp = ctf.paragraphs[0] if i == 0 else ctf.add_paragraph()
            bp.text = f"▪  {bullet}"
            bp.font.name = font_name
            bp.font.size = Pt(20)
            bp.font.color.rgb = theme["text"]
            bp.space_after = Pt(14)

        # Raqam
        ft = slide.shapes.add_textbox(Inches(11.6), Inches(6.8), Inches(1.1), Inches(0.4))
        fp = ft.text_frame.paragraphs[0]
        fp.text = f"{idx} / {len(slides_data)}"
        fp.font.name = font_name
        fp.font.size = Pt(12)
        fp.font.color.rgb = theme["muted"]

    prs.save(out_path)
