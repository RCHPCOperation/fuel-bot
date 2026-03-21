import os
import logging
import google.generativeai as genai
from telegram import Update
from telegram.ext import Application, MessageHandler, filters, ContextTypes
from PIL import Image
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from rapidfuzz import fuzz, process
from datetime import datetime
from apscheduler.schedulers.asyncio import AsyncIOScheduler
import json
import re

# Logging
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Config
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
GROUP_CHAT_ID = os.environ.get("GROUP_CHAT_ID", None)

# Gemini setup
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel('gemini-1.5-flash')

# Data storage
DATA_FILE = "slips_data.json"
NAME_MAPPING_FILE = "name_mappings.json"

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
    if not raw_name:
        return raw_name
    raw_name = raw_name.strip()
    # Check exact match first
    if raw_name in mappings:
        return mappings[raw_name]
    # Fuzzy match against known canonical names
    canonical_names = list(set(mappings.values()))
    if canonical_names:
        match = process.extractOne(raw_name, canonical_names, scorer=fuzz.token_sort_ratio)
        if match and match[1] >= 80:
            mappings[raw_name] = match[0]
            save_name_mappings(mappings)
            return match[0]
    # New name - add as canonical
    mappings[raw_name] = raw_name
    save_name_mappings(mappings)
    return raw_name

async def read_slip_with_gemini(image_bytes):
    try:
        # Convert image to base64 for Gemini
        import base64
        image_data = base64.standard_b64encode(image_bytes).decode('utf-8')
        
        prompt = """You are reading a fuel station slip. This could be:
- A handwritten paper slip
- A screenshot of text
- A typed or printed receipt
- A photo of a note

Extract these 5 fields from whatever is visible in the image:
1. Customer Name (in Hindi or English, ignore village/address if added)
2. Fuel Amount in Rupees (just the number)
3. Fuel Volume in Litres (just the number)
4. Date (in any format you see)
5. Transaction Type - CREDIT means customer took fuel on credit, DEBIT or PAYMENT means customer is paying back

If a field is not clearly visible, make your best guess from context.

Reply ONLY in this exact format with no extra text:
NAME: <name>
AMOUNT: <number only>
VOLUME: <number only>
DATE: <date>
TYPE: <CREDIT or DEBIT>"""

        response = model.generate_content([
            prompt,
            {
                "mime_type": "image/jpeg",
                "data": image_data
            }
        ])
        logger.info(f"Gemini response: {response.text}")
        return response.text
    except Exception as e:
        logger.error(f"Gemini error: {e}")
        return None

def parse_gemini_response(text):
    result = {
        "name": None,
        "amount": None,
        "volume": None,
        "date": None,
        "type": None
    }
    if not text:
        return result
    lines = text.strip().split('\n')
    for line in lines:
        if ':' in line:
            key, _, value = line.partition(':')
            key = key.strip().upper()
            value = value.strip()
            if 'NAME' in key:
                result['name'] = value
            elif 'AMOUNT' in key:
                numbers = re.findall(r'[\d.]+', value)
                result['amount'] = float(numbers[0]) if numbers else None
            elif 'VOLUME' in key:
                numbers = re.findall(r'[\d.]+', value)
                result['volume'] = float(numbers[0]) if numbers else None
            elif 'DATE' in key:
                result['date'] = value
            elif 'TYPE' in key:
                result['type'] = 'CREDIT' if 'CREDIT' in value.upper() else 'DEBIT'
    return result

async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    chat_title = update.effective_chat.title or "Private"
    sender = update.effective_user.first_name or "Unknown"
    logger.info(f"Photo received from {sender} in chat {chat_id} ({chat_title})")

    # Print chat ID for first time setup
    if not GROUP_CHAT_ID:
        await update.message.reply_text(
            f"📋 GROUP CHAT ID: {chat_id}\n"
            f"Add this to Railway Variables as GROUP_CHAT_ID"
        )

    try:
        # Get highest quality photo
        photo = update.message.photo[-1]
        photo_file = await context.bot.get_file(photo.file_id)
        image_bytes = await photo_file.download_as_bytearray()

        await update.message.reply_text("📖 Reading slip... please wait!")

        # Extract text with Gemini
        gemini_response = await read_slip_with_gemini(bytes(image_bytes))
        parsed = parse_gemini_response(gemini_response)

        # Normalize name
        mappings = load_name_mappings()
        normalized_name = normalize_name(parsed['name'], mappings)

        # Save to data
        slip_entry = {
            "timestamp": datetime.now().isoformat(),
            "sender": sender,
            "chat_id": chat_id,
            "raw_name": parsed['name'],
            "normalized_name": normalized_name,
            "amount": parsed['amount'],
            "volume": parsed['volume'],
            "date": parsed['date'],
            "type": parsed['type']
        }

        data = load_data()
        data.append(slip_entry)
        save_data(data)

        # Reply with confirmation
        type_emoji = "🔴 CREDIT" if parsed['type'] == 'CREDIT' else "🟢 PAYMENT"
        reply = (
            f"✅ Slip recorded!\n\n"
            f"👤 Name: {normalized_name}\n"
            f"💰 Amount: ₹{parsed['amount']}\n"
            f"⛽ Volume: {parsed['volume']} L\n"
            f"📅 Date: {parsed['date']}\n"
            f"📊 Type: {type_emoji}"
        )
        await update.message.reply_text(reply)

    except Exception as e:
        logger.error(f"Error processing photo: {e}")
        await update.message.reply_text("❌ Error reading slip. Please try again.")

async def generate_daily_excel(bot, chat_id):
    try:
        data = load_data()
        if not data:
            await bot.send_message(chat_id=chat_id, text="📊 No slips recorded today.")
            return

        # Create Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Daily Report"

        # Header style
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=12)

        headers = ["#", "Customer Name", "Raw Name", "Amount (₹)",
                  "Volume (L)", "Date", "Type", "Recorded By", "Time"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')

        # Summary by customer
        customer_summary = {}
        for entry in data:
            name = entry.get('normalized_name', 'Unknown')
            if name not in customer_summary:
                customer_summary[name] = {'credit': 0, 'debit': 0}
            amount = entry.get('amount', 0) or 0
            if entry.get('type') == 'CREDIT':
                customer_summary[name]['credit'] += amount
            else:
                customer_summary[name]['debit'] += amount

        # Data rows
        for row_idx, entry in enumerate(data, 2):
            t = entry.get('type', '')
            row_fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid") \
                if t == 'CREDIT' else \
                PatternFill(start_color="E6FFE6", end_color="E6FFE6", fill_type="solid")

            values = [
                row_idx - 1,
                entry.get('normalized_name', ''),
                entry.get('raw_name', ''),
                entry.get('amount', ''),
                entry.get('volume', ''),
                entry.get('date', ''),
                entry.get('type', ''),
                entry.get('sender', ''),
                entry.get('timestamp', '')[:16]
            ]
            for col, val in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col, value=val)
                cell.fill = row_fill
                cell.alignment = Alignment(horizontal='center')

        # Summary sheet
        ws2 = wb.create_sheet("Customer Summary")
        ws2.cell(row=1, column=1, value="Customer Name").font = Font(bold=True)
        ws2.cell(row=1, column=2, value="Total Credit (₹)").font = Font(bold=True)
        ws2.cell(row=1, column=3, value="Total Payment (₹)").font = Font(bold=True)
        ws2.cell(row=1, column=4, value="Outstanding (₹)").font = Font(bold=True)

        for row_idx, (name, amounts) in enumerate(customer_summary.items(), 2):
            outstanding = amounts['credit'] - amounts['debit']
            ws2.cell(row=row_idx, column=1, value=name)
            ws2.cell(row=row_idx, column=2, value=amounts['credit'])
            ws2.cell(row=row_idx, column=3, value=amounts['debit'])
            cell = ws2.cell(row=row_idx, column=4, value=outstanding)
            if outstanding > 0:
                cell.fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")

        # Auto width
        for ws_obj in [ws, ws2]:
            for col in ws_obj.columns:
                max_len = max((len(str(c.value or '')) for c in col), default=10)
                ws_obj.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

        # Save and send
        filename = f"RCHPC_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(filename)

        with open(filename, 'rb') as f:
            await bot.send_document(
                chat_id=chat_id,
                document=f,
                filename=filename,
                caption=f"📊 RCHPC Daily Report\n📅 {datetime.now().strftime('%d %b %Y')}\n✅ {len(data)} slips processed"
            )

        # Clear today's data
        save_data([])
        logger.info("Daily report sent and data cleared.")

    except Exception as e:
        logger.error(f"Excel generation error: {e}")

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    text = update.message.text.lower()
    if text == '/report':
        if GROUP_CHAT_ID and str(chat_id) == str(GROUP_CHAT_ID):
            await generate_daily_excel(context.bot, chat_id)
        else:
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

def main():
    app = Application.builder().token(TELEGRAM_BOT_TOKEN).connect_timeout(30).read_timeout(30).build()
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.TEXT, handle_text))

    # Scheduler for 6 PM daily report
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

    logger.info("🚀 RCHPC Bot started!")
    app.run_polling(
    drop_pending_updates=True,
    allowed_updates=["message"],
    close_loop=False
)

if __name__ == '__main__':
    main()
