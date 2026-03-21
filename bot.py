import os
import logging
import signal
import sys
import fcntl
import base64
import re
import json
import io
from datetime import datetime

import google.generativeai as genai
from telegram import Update
from telegram.ext import Application, MessageHandler, filters, ContextTypes
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from rapidfuzz import fuzz, process
from apscheduler.schedulers.asyncio import AsyncIOScheduler

# ─── Single Instance Lock ───────────────────────────────────────────────────
try:
    lock_file = open('/tmp/fuel_bot.lock', 'w')
    fcntl.flock(lock_file, fcntl.LOCK_EX | fcntl.LOCK_NB)
except IOError:
    print("Another instance is already running. Exiting.")
    sys.exit(0)

# ─── Logging ─────────────────────────────────────────────────────────────────
logging.basicConfig(
    format='%(asctime)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# ─── Config ──────────────────────────────────────────────────────────────────
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")
GEMINI_API_KEY     = os.environ.get("GEMINI_API_KEY", "")
GROUP_CHAT_ID      = os.environ.get("GROUP_CHAT_ID", None)

if not TELEGRAM_BOT_TOKEN:
    logger.error("TELEGRAM_BOT_TOKEN is missing!")
    sys.exit(1)

if not GEMINI_API_KEY:
    logger.error("GEMINI_API_KEY is missing!")
    sys.exit(1)

# ─── Gemini Setup ────────────────────────────────────────────────────────────
import google.generativeai as genai
genai.configure(api_key=GEMINI_API_KEY)

# Auto-select best available model
def get_model():
    try:
        available = [m.name for m in genai.list_models() 
                    if 'generateContent' in m.supported_generation_methods]
        logger.info(f"Available models: {available}")
        
        # Prefer these models in order
        preferred = [
            'gemini-2.5-flash',
            'gemini-1.5-flash',
            'gemini-1.0-pro-vision',
        ]
        for pref in preferred:
            for av in available:
                if pref in av:
                    logger.info(f"Selected model: {av}")
                    return genai.GenerativeModel(av)
        
        # Use first available
        if available:
            logger.info(f"Using first available: {available[0]}")
            return genai.GenerativeModel(available[0])
            
    except Exception as e:
        logger.error(f"Model error: {e}")
    
    return genai.GenerativeModel('gemini-1.5-flash')

model = get_model()

# ─── Data Files ──────────────────────────────────────────────────────────────
DATA_FILE         = "/tmp/slips_data.json"
NAME_MAPPING_FILE = "/tmp/name_mappings.json"

# ─── Data Helpers ────────────────────────────────────────────────────────────
def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []

def save_data(data):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def load_name_mappings():
    if os.path.exists(NAME_MAPPING_FILE):
        with open(NAME_MAPPING_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

def save_name_mappings(mappings):
    with open(NAME_MAPPING_FILE, 'w', encoding='utf-8') as f:
        json.dump(mappings, f, ensure_ascii=False, indent=2)

def normalize_name(raw_name, mappings):
    if not raw_name or raw_name.lower() in ('none', 'unknown', ''):
        return "Unknown"
    raw_name = raw_name.strip()
    if raw_name in mappings:
        return mappings[raw_name]
    canonical_names = list(set(mappings.values()))
    if canonical_names:
        match = process.extractOne(
            raw_name, canonical_names, scorer=fuzz.token_sort_ratio
        )
        if match and match[1] >= 80:
            mappings[raw_name] = match[0]
            save_name_mappings(mappings)
            return match[0]
    mappings[raw_name] = raw_name
    save_name_mappings(mappings)
    return raw_name

# ─── Gemini Image Reader ─────────────────────────────────────────────────────
async def read_slip_with_gemini(image_bytes: bytes):
    try:
        # Enhance image
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        if img.width < 800:
            ratio = 800 / img.width
            img = img.resize(
                (800, int(img.height * ratio)), Image.LANCZOS
            )
        buf = io.BytesIO()
        img.save(buf, format='JPEG', quality=95)
        image_data = base64.standard_b64encode(buf.getvalue()).decode('utf-8')

        prompt = """You are an AI reading a fuel station slip.
The slip may be handwritten, printed, or a photo of a note.
It may be in Hindi, English, or mixed.

Read ALL text in the image carefully and extract:
1. NAME     - customer name (ignore address/village)
2. AMOUNT   - money amount in rupees (numbers only)
3. VOLUME   - fuel in litres (numbers only)
4. DATE     - any date found
5. TYPE     - CREDIT if customer took fuel on credit (उधार)
              DEBIT if customer is paying back (जमा/payment)

Reply ONLY in this exact format, nothing else:
NAME: <value>
AMOUNT: <value>
VOLUME: <value>
DATE: <value>
TYPE: <CREDIT or DEBIT>"""

        response = model.generate_content([
            prompt,
            {"mime_type": "image/jpeg", "data": image_data}
        ])
        logger.info(f"Gemini raw response:\n{response.text}")
        # Try to check if response is empty
        if not response.text or len(response.text.strip()) == 0:
            logger.error("Gemini returned empty response!")
            return None
        return response.text
    except Exception as e:
        logger.error(f"Gemini error: {e}")
        return None

# ─── Parse Gemini Response ───────────────────────────────────────────────────
def parse_gemini_response(text):
    result = {
        "name": None, "amount": None,
        "volume": None, "date": None, "type": None
    }
    if not text:
        return result
    for line in text.strip().split('\n'):
        if ':' not in line:
            continue
        key, _, value = line.partition(':')
        key   = key.strip().upper()
        value = value.strip()
        if 'NAME'   in key:
            result['name'] = value
        elif 'AMOUNT' in key:
            nums = re.findall(r'[\d.]+', value)
            result['amount'] = float(nums[0]) if nums else None
        elif 'VOLUME' in key:
            nums = re.findall(r'[\d.]+', value)
            result['volume'] = float(nums[0]) if nums else None
        elif 'DATE'  in key:
            result['date'] = value
        elif 'TYPE'  in key:
            result['type'] = (
                'CREDIT' if 'CREDIT' in value.upper() else 'DEBIT'
            )
    return result

# ─── Photo Handler ───────────────────────────────────────────────────────────
async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    sender  = update.effective_user.first_name or "Unknown"
    logger.info(f"Photo from {sender} in chat {chat_id}")

    if not GROUP_CHAT_ID:
        await update.message.reply_text(
            f"ℹ️ Add this to Railway Variables:\n"
            f"GROUP_CHAT_ID = {chat_id}"
        )

    try:
        photo     = update.message.photo[-1]
        photo_file = await context.bot.get_file(photo.file_id)
        img_bytes  = await photo_file.download_as_bytearray()

        await update.message.reply_text("📖 Reading slip... please wait!")

        gemini_text = await read_slip_with_gemini(bytes(img_bytes))
        parsed      = parse_gemini_response(gemini_text)

        mappings        = load_name_mappings()
        normalized_name = normalize_name(parsed['name'], mappings)

        entry = {
            "timestamp":       datetime.now().isoformat(),
            "sender":          sender,
            "chat_id":         chat_id,
            "raw_name":        parsed['name'],
            "normalized_name": normalized_name,
            "amount":          parsed['amount'],
            "volume":          parsed['volume'],
            "date":            parsed['date'],
            "type":            parsed['type'],
        }
        data = load_data()
        data.append(entry)
        save_data(data)

        type_label = "🔴 CREDIT" if parsed['type'] == 'CREDIT' else "🟢 PAYMENT"
        await update.message.reply_text(
            f"✅ Slip recorded!\n\n"
            f"👤 Name: {normalized_name}\n"
            f"💰 Amount: ₹{parsed['amount']}\n"
            f"⛽ Volume: {parsed['volume']} L\n"
            f"📅 Date: {parsed['date']}\n"
            f"📊 Type: {type_label}"
        )

    except Exception as e:
        logger.error(f"Photo handler error: {e}")
        await update.message.reply_text(
            "❌ Error reading slip. Please send a clearer photo."
        )

# ─── Excel Generator ─────────────────────────────────────────────────────────
async def generate_daily_excel(bot, chat_id):
    try:
        data = load_data()
        if not data:
            await bot.send_message(
                chat_id=chat_id,
                text="📊 No slips recorded today."
            )
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Daily Report"

        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(color="FFFFFF", bold=True, size=12)
        ctr      = Alignment(horizontal='center')

        headers = [
            "#", "Customer Name", "Raw Name",
            "Amount (₹)", "Volume (L)", "Date",
            "Type", "Recorded By", "Time"
        ]
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.fill, c.font, c.alignment = hdr_fill, hdr_font, ctr

        # Customer summary
        summary = {}
        for e in data:
            n = e.get('normalized_name', 'Unknown')
            summary.setdefault(n, {'credit': 0, 'debit': 0})
            amt = e.get('amount') or 0
            if e.get('type') == 'CREDIT':
                summary[n]['credit'] += amt
            else:
                summary[n]['debit'] += amt

        # Data rows
        for i, e in enumerate(data, 2):
            color = "FFE6E6" if e.get('type') == 'CREDIT' else "E6FFE6"
            fill  = PatternFill("solid", fgColor=color)
            for col, val in enumerate([
                i - 1,
                e.get('normalized_name', ''),
                e.get('raw_name', ''),
                e.get('amount', ''),
                e.get('volume', ''),
                e.get('date', ''),
                e.get('type', ''),
                e.get('sender', ''),
                (e.get('timestamp') or '')[:16],
            ], 1):
                c = ws.cell(row=i, column=col, value=val)
                c.fill      = fill
                c.alignment = ctr

        # Summary sheet
        ws2 = wb.create_sheet("Customer Summary")
        for col, h in enumerate(
            ["Customer", "Total Credit ₹", "Total Payment ₹", "Outstanding ₹"], 1
        ):
            ws2.cell(row=1, column=col, value=h).font = Font(bold=True)

        for i, (name, amt) in enumerate(summary.items(), 2):
            outstanding = amt['credit'] - amt['debit']
            ws2.cell(row=i, column=1, value=name)
            ws2.cell(row=i, column=2, value=amt['credit'])
            ws2.cell(row=i, column=3, value=amt['debit'])
            c = ws2.cell(row=i, column=4, value=outstanding)
            if outstanding > 0:
                c.fill = PatternFill("solid", fgColor="FFE6E6")

        # Auto column width
        for sheet in [ws, ws2]:
            for col in sheet.columns:
                w = max((len(str(c.value or '')) for c in col), default=10)
                sheet.column_dimensions[
                    col[0].column_letter
                ].width = min(w + 4, 40)

        filename = f"RCHPC_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(f"/tmp/{filename}")

        with open(f"/tmp/{filename}", 'rb') as f:
            await bot.send_document(
                chat_id=chat_id,
                document=f,
                filename=filename,
                caption=(
                    f"📊 RCHPC Daily Report\n"
                    f"📅 {datetime.now().strftime('%d %b %Y')}\n"
                    f"✅ {len(data)} slips processed"
                )
            )
        save_data([])
        logger.info("Daily report sent and data cleared.")

    except Exception as e:
        logger.error(f"Excel error: {e}")

# ─── Text Handler ─────────────────────────────────────────────────────────────
async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    text    = (update.message.text or '').lower().strip()

    if text == '/report':
        await generate_daily_excel(context.bot, chat_id)
    elif text == '/status':
        data = load_data()
        await update.message.reply_text(
            f"📊 Bot Status\n"
            f"✅ Running fine\n"
            f"📝 Slips today: {len(data)}\n"
            f"🕕 Daily report at: 6:00 PM\n"
            f"💬 Chat ID: {chat_id}"
        )

# ─── Main ─────────────────────────────────────────────────────────────────────
def main():
    logger.info("🚀 Starting RCHPC Bot...")

    app = (
        Application.builder()
        .token(TELEGRAM_BOT_TOKEN)
        .connect_timeout(30)
        .read_timeout(30)
        .write_timeout(30)
        .pool_timeout(30)
        .build()
    )

    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.TEXT, handle_text))

    scheduler = AsyncIOScheduler()
    if GROUP_CHAT_ID:
        scheduler.add_job(
            generate_daily_excel,
            'cron',
            hour=18,
            minute=0,
            args=[app.bot, int(GROUP_CHAT_ID)]
        )
    scheduler.start()

    import asyncio
    async def run():
        async with app:
            await app.bot.delete_webhook(drop_pending_updates=True)
            await app.start()
            await app.updater.start_polling(
                drop_pending_updates=True,
                allowed_updates=Update.ALL_TYPES
            )
            await asyncio.Event().wait()

    asyncio.run(run())

if __name__ == '__main__':
    asyncio.run(run())
