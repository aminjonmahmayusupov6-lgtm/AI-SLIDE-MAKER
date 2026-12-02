import asyncio
import json
import logging
import os
import re
import threading
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify
from ddgs import DDGS
from google import genai
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from telegram import Update
from telegram.constants import ChatAction
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("ai-slide-maker")

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
GEMINI_KEY = os.getenv("GEMINI_API_KEY", "").strip()
MODEL = os.getenv("GEMINI_MODEL", "gemini-2.0-flash")
web = Flask(__name__)

@web.get("/")
@web.get("/health")
def health():
    return jsonify({"status": "ok", "service": "AI-SLIDE-MAKER"})

def research(topic):
    found = []
    try:
        with DDGS() as search:
            for item in search.text(topic, max_results=7):
                url = item.get("href", "")
                if url:
                    found.append({
                        "title": item.get("title", "Manba"),
                        "snippet": item.get("body", ""),
                        "url": url
                    })
    except Exception:
        log.exception("Web search failed")
    return found

def generate_outline(topic, sources):
    if not GEMINI_KEY:
        raise RuntimeError("GEMINI_API_KEY sozlanmagan. Render Environment bo‘limiga Gemini API kalitini kiriting.")
    source_text = "\n".join(
        f"- {s['title']}: {s['snippet']} URL: {s['url']}" for s in sources
    ) or "Qidiruvdan manba olinmadi."
    prompt = f"""
Mavzu: {topic}
Internet qidiruvidan topilgan ma'lumotlar:
{source_text}

Mavzuni o'zbek tilida chuqur o'rganib, PowerPoint taqdimoti tuz.
Faqat valid JSON qaytar:
{{
 "title":"Taqdimot nomi",
 "subtitle":"Qisqa izoh",
 "slides":[
  {{"title":"Slayd nomi","bullets":["fakt 1","fakt 2","fakt 3"],"notes":"Taqdimotchi uchun izoh"}}
 ],
 "conclusion":"Yakuniy xulosa"
}}
Slaydlar sonini o'zing tanla (odatda 7-12). Har slaydda 3-5 lo'nda band.
Manbalar cheklangan bo'lsa, taxminlarni fakt sifatida ko'rsatma. JSONdan tashqari izoh yozma.
"""
    client = genai.Client(api_key=GEMINI_KEY)
    response = client.models.generate_content(model=MODEL, contents=prompt)
    raw = (response.text or "").strip()
    raw = re.sub(r"^\s*```(?:json)?\s*|\s*```\s*$", "", raw, flags=re.I)
    data = json.loads(raw)
    if not data.get("slides"):
        raise ValueError("AI slaydlar rejasini yaratolmadi.")
    return data

def textbox(slide, text, x, y, w, h, size=20, color=(40,50,65), bold=False):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = shape.text_frame
    frame.word_wrap = True
    p = frame.paragraphs[0]
    p.text = str(text)
    p.font.name = "Aptos"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor(*color)
    return shape

def make_presentation(data, topic, sources):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    cover.background.fill.solid()
    cover.background.fill.fore_color.rgb = RGBColor(18, 38, 70)
    textbox(cover, data.get("title", topic), .8, 1.7, 11.7, 1.5, 34, (255,255,255), True)
    textbox(cover, data.get("subtitle", "AI yordamida tayyorlangan taqdimot"), .85, 3.5, 11.4, .8, 19, (210,225,245))
    textbox(cover, "AI-SLIDE-MAKER", .85, 6.7, 6, .3, 12, (170,195,225), True)

    for number, item in enumerate(data["slides"], 1):
        slide = prs.slides.add_slide(blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(248,250,253)
        textbox(slide, item.get("title", f"{number}-slayd"), .65, .45, 12, .8, 27, (20,55,100), True)
        y = 1.55
        for bullet in item.get("bullets", [])[:6]:
            textbox(slide, "• " + str(bullet), .95, y, 11.3, .7, 19)
            y += .86
        textbox(slide, f"{number:02d}", 12, 6.85, .6, .3, 11, (110,125,145))
        notes = item.get("notes", "")
        if notes:
            try:
                slide.notes_slide.notes_text_frame.text = str(notes)
            except Exception:
                pass

    end = prs.slides.add_slide(blank)
    end.background.fill.solid()
    end.background.fill.fore_color.rgb = RGBColor(18,38,70)
    textbox(end, "Xulosa", .8, 1.2, 11.5, .9, 32, (255,255,255), True)
    textbox(end, data.get("conclusion", "E'tiboringiz uchun rahmat!"), .9, 2.4, 11.3, 2.8, 22, (230,240,250))

    if sources:
        src = prs.slides.add_slide(blank)
        textbox(src, "Foydalanilgan manbalar", .65, .45, 12, .8, 26, (20,55,100), True)
        y = 1.45
        for item in sources[:9]:
            textbox(src, f"• {item['title']}\n{item['url']}", .85, y, 11.6, .55, 12)
            y += .62

    path = Path("/tmp") / f"taqdimot_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.pptx"
    prs.save(path)
    return path

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Assalomu alaykum! Men AI-SLIDE-MAKER.\n\n"
        "Taqdimot mavzusini yuboring. Men internetdan manbalarni qidirib, "
        "slaydlar sonini avtomatik tanlayman va PowerPoint (.pptx) tayyorlayman.\n\n"
        "Masalan: O‘zbekistonning tarixiy obidalari"
    )

async def handle_topic(update: Update, context: ContextTypes.DEFAULT_TYPE):
    topic = (update.message.text or "").strip()
    if len(topic) < 3 or len(topic) > 500:
        await update.message.reply_text("Mavzu 3-500 belgi oralig‘ida bo‘lsin.")
        return
    status = await update.message.reply_text("🔎 Internetdan ma'lumot va manbalarni qidiryapman...")
    await context.bot.send_chat_action(update.effective_chat.id, ChatAction.TYPING)
    try:
        sources = await asyncio.to_thread(research, topic)
        await status.edit_text("🧠 Ma'lumotlarni tahlil qilib, slaydlarni tayyorlayapman...")
        data = await asyncio.to_thread(generate_outline, topic, sources)
        file_path = await asyncio.to_thread(make_presentation, data, topic, sources)
        count = len(data["slides"]) + 2 + (1 if sources else 0)
        with file_path.open("rb") as stream:
            await update.message.reply_document(
                document=stream,
                filename=file_path.name,
                caption=f"✅ Taqdimot tayyor!\nMavzu: {topic}\nJami slayd: {count}"
            )
        await status.delete()
        file_path.unlink(missing_ok=True)
    except Exception as error:
        log.exception("Generation failed")
        await status.edit_text(f"Xatolik yuz berdi: {str(error)[:650]}")

def main():
    if not TOKEN:
        raise RuntimeError("TELEGRAM_BOT_TOKEN Render Environment bo‘limida sozlanmagan.")
    threading.Thread(
        target=lambda: web.run(host="0.0.0.0", port=int(os.getenv("PORT", "10000"))),
        daemon=True
    ).start()
    bot = Application.builder().token(TOKEN).build()
    bot.add_handler(CommandHandler("start", start))
    bot.add_handler(CommandHandler("help", start))
    bot.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_topic))
    log.info("AI-SLIDE-MAKER bot is starting")
    bot.run_polling(drop_pending_updates=True)

if __name__ == "__main__":
    main()
