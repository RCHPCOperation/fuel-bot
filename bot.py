import os
import logging
import sys
import fcntl
import base64
import re
import json
import io
import asyncio
from datetime import datetime, timedelta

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
genai.configure(api_key=GEMINI_API_KEY)

def get_model():
    try:
        available = [
            m.name for m in genai.list_models()
            if 'generateContent' in m.supported_generation_methods
        ]
        logger.info(f"Available models: {available}")
        preferred = ['gemini-2.5-flash', 'gemini-1.5-flash', 'gemini-1.0-pro-vision']
        for pref in preferred:
            for av in available:
                if pref in av:
                    logger.info(f"Selected model: {av}")
                    return genai.GenerativeModel(av)
        if available:
            logger.info(f"Using first available: {available[0]}")
            return genai.GenerativeModel(available[0])
    except Exception as e:
        logger.error(f"Model error: {e}")
    return genai.GenerativeModel('gemini-1.5-flash')

model = get_model()

# ─── Data Files ──────────────────────────────────────────────────────────────
# NOTE: All data kept permanently — never deleted, only filtered by date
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

def filter_data_by_date(data, from_date: datetime, to_date: datetime):
    """Filter slips between from_date and to_date (inclusive) by timestamp."""
    filtered = []
    for e in data:
        try:
            ts = datetime.fromisoformat(e.get('timestamp', ''))
            if from_date <= ts <= to_date:
                filtered.append(e)
        except Exception:
            continue
    return filtered

def transliterate_hindi_name(name: str) -> str:
    hindi_to_roman = {
        'अ': 'a', 'आ': 'aa', 'इ': 'i', 'ई': 'ee', 'उ': 'u', 'ऊ': 'oo',
        'ए': 'e', 'ऐ': 'ai', 'ओ': 'o', 'औ': 'au',
        'क': 'k', 'ख': 'kh', 'ग': 'g', 'घ': 'gh', 'ङ': 'ng',
        'च': 'ch', 'छ': 'chh', 'ज': 'j', 'झ': 'jh', 'ञ': 'ny',
        'ट': 't', 'ठ': 'th', 'ड': 'd', 'ढ': 'dh', 'ण': 'n',
        'त': 't', 'थ': 'th', 'द': 'd', 'ध': 'dh', 'न': 'n',
        'प': 'p', 'फ': 'ph', 'ब': 'b', 'भ': 'bh', 'म': 'm',
        'य': 'y', 'र': 'r', 'ल': 'l', 'व': 'v', 'श': 'sh',
        'ष': 'sh', 'स': 's', 'ह': 'h',
        'क्ष': 'ksh', 'त्र': 'tr', 'ज्ञ': 'gya',
        'ा': 'a', 'ि': 'i', 'ी': 'ee', 'ु': 'u', 'ू': 'oo',
        'े': 'e', 'ै': 'ai', 'ो': 'o', 'ौ': 'au',
        'ं': 'n', 'ः': 'h', '्': '', 'ँ': 'n', 'ृ': 'ri',
        '०': '0', '१': '1', '२': '2', '३': '3', '४': '4',
        '५': '5', '६': '6', '७': '7', '८': '8', '९': '9',
    }
    result = name
    for hindi, roman in hindi_to_roman.items():
        result = result.replace(hindi, roman)
    return result.strip()

def normalize_date(date_str: str) -> str:
    if not date_str:
        return datetime.now().strftime('%d-%m-%Y')
    today = datetime.now().strftime('%d-%m-%Y')
    today_words = ['आज', 'aaj', 'today', 'TODAY', 'Today', 'N/A', 'na', 'NA']
    if date_str.strip() in today_words:
        return today
    formats = [
        '%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d',
        '%d-%m-%y', '%d/%m/%y',
        '%d %m %Y', '%d %b %Y', '%d %B %Y',
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str.strip(), fmt).strftime('%d-%m-%Y')
        except ValueError:
            continue
    return date_str

def normalize_name(raw_name, mappings):
    if not raw_name or raw_name.strip().lower() in ('none', 'unknown', 'n/a', ''):
        return "N/A"
    raw_name = raw_name.strip()
    noise_words = [
        'village', 'gram', 'nagar', 'mohalla', 'ward',
        'gali', 'road', 'near', 'wala', 'wali',
        'वाला', 'वाली', 'गाँव', 'ग्राम', 'नगर',
        'मोहल्ला', 'रोड', 'गली', 'निवासी', 'पुत्र',
        's/o', 'w/o', 'r/o', 'son', 'wife', 'husband',
    ]
    clean_name = raw_name
    for word in noise_words:
        clean_name = re.sub(
            r'\b' + re.escape(word) + r'\b',
            '', clean_name, flags=re.IGNORECASE
        ).strip()
    clean_name = ' '.join(clean_name.split())
    is_hindi = any('\u0900' <= c <= '\u097F' for c in clean_name)
    if is_hindi:
        clean_name = transliterate_hindi_name(clean_name)
    clean_name = clean_name.title().strip()
    if not clean_name:
        return "N/A"
    logger.info(f"Normalizing: '{raw_name}' → '{clean_name}'")
    if clean_name in mappings:
        return mappings[clean_name]
    for existing in mappings:
        if existing.lower() == clean_name.lower():
            mappings[clean_name] = mappings[existing]
            save_name_mappings(mappings)
            return mappings[existing]
    canonical_names = list(set(mappings.values()))
    if canonical_names:
        match1 = process.extractOne(
            clean_name, canonical_names, scorer=fuzz.token_sort_ratio
        )
        match2 = process.extractOne(
            clean_name, canonical_names, scorer=fuzz.partial_ratio
        )
        best_match, best_score = None, 0
        if match1 and match1[1] > best_score:
            best_match, best_score = match1[0], match1[1]
        if match2 and match2[1] > best_score:
            best_match, best_score = match2[0], match2[1]
        if best_match and best_score >= 75:
            logger.info(f"Fuzzy matched '{clean_name}' → '{best_match}' ({best_score}%)")
            mappings[raw_name]   = best_match
            mappings[clean_name] = best_match
            save_name_mappings(mappings)
            return best_match
    mappings[clean_name] = clean_name
    save_name_mappings(mappings)
    return clean_name

# ─── Gemini Image Reader ─────────────────────────────────────────────────────
async def read_slip_with_gemini(image_bytes: bytes):
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        if img.width < 800:
            ratio = 800 / img.width
            img = img.resize((800, int(img.height * ratio)), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, format='JPEG', quality=95)
        image_data = base64.standard_b64encode(buf.getvalue()).decode('utf-8')
        today = datetime.now().strftime('%d-%m-%Y')
        prompt = f"""You are an AI reading a fuel station slip from India.
The slip may be handwritten, printed, or a photo of a note.
It may be in Hindi, English, or mixed language.
Today's date is {today}.

Read ALL text in the image carefully and extract these 7 fields:

1. NAME      - Customer name ONLY in English (romanized).
               If name is in Hindi script, transliterate it to English.
               Remove address, village, s/o, w/o, r/o, relationship words.
               Example: राम → Ram, सोहन → Sohan
               If not found write: N/A

2. AMOUNT    - Money amount in rupees, numbers only, no symbols.
               If not found write: N/A

3. VOLUME    - Fuel volume in litres, numbers only.
               If this is a payment slip (no fuel given), write: N/A
               If not found write: N/A

4. DATE      - Date of transaction in DD-MM-YYYY format.
               If slip says today/aaj/आज, write: {today}
               If not found write: {today}

5. TYPE      - Write CREDIT if customer took fuel on credit (उधार/loan)
               Write DEBIT if customer is paying back (जमा/payment/paid)

6. ISLAND    - Island or pump number (1/2/3/4).
               If not visible write: N/A

7. EMPLOYEE  - Employee name in English who wrote the slip.
               If not visible write: N/A

Reply STRICTLY in this exact format only:
NAME: <value>
AMOUNT: <value>
VOLUME: <value>
DATE: <value>
TYPE: <CREDIT or DEBIT>
ISLAND: <value>
EMPLOYEE: <value>"""

        response = model.generate_content([
            prompt,
            {"mime_type": "image/jpeg", "data": image_data}
        ])
        logger.info(f"Gemini raw response:\n{response.text}")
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
        "name": "N/A", "amount": "N/A", "volume": "N/A",
        "date": datetime.now().strftime('%d-%m-%Y'),
        "type": "CREDIT", "island": "N/A", "employee": "N/A"
    }
    if not text:
        return result
    for line in text.strip().split('\n'):
        if ':' not in line:
            continue
        key, _, value = line.partition(':')
        key, value = key.strip().upper(), value.strip()
        if not value or value.upper() in ('NONE', 'NULL', ''):
            continue
        if 'NAME'     in key:
            result['name'] = value if value.upper() != 'N/A' else 'N/A'
        elif 'AMOUNT' in key:
            nums = re.findall(r'[\d.]+', value)
            result['amount'] = float(nums[0]) if nums else 'N/A'
        elif 'VOLUME' in key:
            if value.upper() == 'N/A':
                result['volume'] = 'N/A'
            else:
                nums = re.findall(r'[\d.]+', value)
                result['volume'] = float(nums[0]) if nums else 'N/A'
        elif 'DATE'     in key:
            result['date'] = normalize_date(value)
        elif 'TYPE'     in key:
            result['type'] = 'CREDIT' if 'CREDIT' in value.upper() else 'DEBIT'
        elif 'ISLAND'   in key:
            nums = re.findall(r'\d+', value)
            result['island'] = nums[0] if nums else 'N/A'
        elif 'EMPLOYEE' in key:
            result['employee'] = value if value.upper() != 'N/A' else 'N/A'
    return result

# ─── Photo Handler ───────────────────────────────────────────────────────────
async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    sender  = update.effective_user.first_name or "N/A"
    logger.info(f"Photo from {sender} in chat {chat_id}")
    if not GROUP_CHAT_ID:
        await update.message.reply_text(
            f"ℹ️ Add this to Railway Variables:\nGROUP_CHAT_ID = {chat_id}"
        )
    try:
        photo      = update.message.photo[-1]
        photo_file = await context.bot.get_file(photo.file_id)
        img_bytes  = await photo_file.download_as_bytearray()
        await update.message.reply_text("📖 Reading slip... please wait!")
        gemini_text     = await read_slip_with_gemini(bytes(img_bytes))
        parsed          = parse_gemini_response(gemini_text)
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
            "island":          parsed['island'],
            "employee":        parsed['employee'],
        }
        data = load_data()
        data.append(entry)
        save_data(data)
        type_label   = "🔴 LOANED" if parsed['type'] == 'CREDIT' else "🟢 PAID"
        volume_label = "N/A" if parsed['volume'] == 'N/A' else f"{parsed['volume']} L"
        amount_label = f"Rs {parsed['amount']}" if parsed['amount'] != 'N/A' else 'N/A'
        await update.message.reply_text(
            f"✅ Slip recorded!\n\n"
            f"👤 Name: {normalized_name}\n"
            f"💰 Amount: {amount_label}\n"
            f"⛽ Volume: {volume_label}\n"
            f"📅 Date: {parsed['date']}\n"
            f"📊 Type: {type_label}\n"
            f"🏝️ Island: {parsed['island']}\n"
            f"👷 Employee: {parsed['employee']}\n"
            f"🕐 Recorded at: {datetime.now().strftime('%d-%m-%Y %H:%M')}"
        )
    except Exception as e:
        logger.error(f"Photo handler error: {e}")
        await update.message.reply_text(
            "❌ Error reading slip. Please send a clearer photo."
        )

# ─── Excel Generator ─────────────────────────────────────────────────────────
async def generate_excel(bot, chat_id, data, title, period_label):
    """Generate and send Excel report for given data slice."""
    try:
        if not data:
            await bot.send_message(
                chat_id=chat_id,
                text=f"📊 No slips found for {period_label}."
            )
            return

        wb  = openpyxl.Workbook()
        ws  = wb.active
        ws.title = "Slip Details"

        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(color="FFFFFF", bold=True, size=11)
        ctr      = Alignment(horizontal='center', wrap_text=True)

        headers = [
            "#", "Customer Name", "Raw Name",
            "Amount (Rs)", "Volume (L)", "Slip Date",
            "Transaction", "Island", "Employee",
            "Recorded By", "Recorded At"
        ]
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.fill, c.font, c.alignment = hdr_fill, hdr_font, ctr

        # Build summary
        summary = {}
        for e in data:
            n = e.get('normalized_name', 'N/A')
            summary.setdefault(n, {'loaned': 0, 'paid': 0})
            amt = e.get('amount')
            if isinstance(amt, (int, float)):
                if e.get('type') == 'CREDIT':
                    summary[n]['loaned'] += amt
                else:
                    summary[n]['paid'] += amt

        # Data rows
        for i, e in enumerate(data, 2):
            t           = e.get('type', 'CREDIT')
            color       = "FFE6E6" if t == 'CREDIT' else "E6FFE6"
            fill        = PatternFill("solid", fgColor=color)
            trans_label = 'LOANED' if t == 'CREDIT' else 'PAID'
            volume_val  = 'N/A' if t == 'DEBIT' else e.get('volume', 'N/A')
            ts          = (e.get('timestamp') or '')[:16].replace('T', ' ')

            for col, val in enumerate([
                i - 1,
                e.get('normalized_name', 'N/A'),
                e.get('raw_name', 'N/A'),
                e.get('amount', 'N/A'),
                volume_val,
                e.get('date', 'N/A'),
                trans_label,
                e.get('island', 'N/A'),
                e.get('employee', 'N/A'),
                e.get('sender', 'N/A'),
                ts,
            ], 1):
                c           = ws.cell(row=i, column=col, value=val)
                c.fill      = fill
                c.alignment = ctr

        # ── Customer Summary Sheet ──────────────────────────────────────────
        ws2 = wb.create_sheet("Customer Summary")
        sum_headers = [
            "Customer Name", "Total Loaned (Rs)",
            "Total Paid (Rs)", "Outstanding (Rs)", "Status"
        ]
        for col, h in enumerate(sum_headers, 1):
            c           = ws2.cell(row=1, column=col, value=h)
            c.font      = Font(bold=True, color="FFFFFF")
            c.fill      = PatternFill("solid", fgColor="1F4E79")
            c.alignment = ctr

        for i, (name, amt) in enumerate(summary.items(), 2):
            outstanding = amt['loaned'] - amt['paid']
            status      = "CLEARED" if outstanding == 0 else f"DUE Rs {outstanding:.0f}"
            ws2.cell(row=i, column=1, value=name).alignment          = ctr
            ws2.cell(row=i, column=2, value=amt['loaned']).alignment  = ctr
            ws2.cell(row=i, column=3, value=amt['paid']).alignment    = ctr
            c_out           = ws2.cell(row=i, column=4, value=outstanding)
            c_out.alignment = ctr
            c_out.fill      = PatternFill(
                "solid", fgColor="FFE6E6" if outstanding > 0 else "E6FFE6"
            )
            c_st            = ws2.cell(row=i, column=5, value=status)
            c_st.alignment  = ctr
            c_st.font       = Font(
                bold=True,
                color="CC0000" if outstanding > 0 else "006600"
            )

        # Auto width
        for sheet in [ws, ws2]:
            for col in sheet.columns:
                w = max((len(str(c.value or '')) for c in col), default=10)
                sheet.column_dimensions[
                    col[0].column_letter
                ].width = min(w + 4, 40)

        filename = (
            f"RCHPC_{title}_{datetime.now().strftime('%d%m%Y_%H%M')}.xlsx"
        )
        wb.save(f"/tmp/{filename}")

        with open(f"/tmp/{filename}", 'rb') as f:
            await bot.send_document(
                chat_id=chat_id,
                document=f,
                filename=filename,
                caption=(
                    f"📊 RCHPC Report — {period_label}\n"
                    f"🕐 Generated: {datetime.now().strftime('%d-%m-%Y %H:%M')}\n"
                    f"✅ {len(data)} slips\n"
                    f"👥 {len(summary)} unique customers"
                )
            )
        logger.info(f"Report sent: {filename}")

    except Exception as e:
        logger.error(f"Excel error: {e}")
        await bot.send_message(chat_id=chat_id, text="❌ Error generating report.")

# ─── Text Handler ─────────────────────────────────────────────────────────────
async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    text    = (update.message.text or '').strip()
    cmd     = text.lower()

    # /status
    if cmd == '/status':
        data = load_data()
        today_start = datetime.now().replace(hour=0, minute=0, second=0)
        today_end   = datetime.now().replace(hour=23, minute=59, second=59)
        today_data  = filter_data_by_date(data, today_start, today_end)
        await update.message.reply_text(
            f"📊 RCHPC Bot Status\n"
            f"✅ Running fine\n"
            f"📝 Slips today: {len(today_data)}\n"
            f"📦 Total slips stored: {len(data)}\n"
            f"🕕 Auto report at: 6:00 PM\n"
            f"📅 Today: {datetime.now().strftime('%d-%m-%Y')}\n"
            f"🕐 Time: {datetime.now().strftime('%H:%M')}\n"
            f"💬 Chat ID: {chat_id}"
        )
        return

    # /report — today
    if cmd == '/report':
        data        = load_data()
        today_start = datetime.now().replace(hour=0, minute=0, second=0)
        today_end   = datetime.now().replace(hour=23, minute=59, second=59)
        today_data  = filter_data_by_date(data, today_start, today_end)
        period      = f"Today {datetime.now().strftime('%d-%m-%Y')}"
        await generate_excel(context.bot, chat_id, today_data, "Today", period)
        return

    # /report7 — last 7 days
    if cmd == '/report7':
        data       = load_data()
        end        = datetime.now()
        start      = end - timedelta(days=7)
        slices     = filter_data_by_date(data, start, end)
        period     = (
            f"{start.strftime('%d-%m-%Y')} to {end.strftime('%d-%m-%Y')}"
        )
        await generate_excel(context.bot, chat_id, slices, "Last7Days", period)
        return

    # /report DD-MM-YYYY  or  /report DD-MM-YYYY DD-MM-YYYY
    if cmd.startswith('/report '):
        parts = text.split()
        try:
            if len(parts) == 2:
                # Single date
                date_from = datetime.strptime(parts[1], '%d-%m-%Y')
                date_to   = date_from.replace(hour=23, minute=59, second=59)
                period    = f"{parts[1]}"
                title     = parts[1].replace('-', '')
            elif len(parts) == 3:
                # Date range
                date_from = datetime.strptime(parts[1], '%d-%m-%Y')
                date_to   = datetime.strptime(parts[2], '%d-%m-%Y').replace(
                    hour=23, minute=59, second=59
                )
                period    = f"{parts[1]} to {parts[2]}"
                title     = f"{parts[1].replace('-','')}_{parts[2].replace('-','')}"
            else:
                raise ValueError("Wrong format")

            data   = load_data()
            slices = filter_data_by_date(data, date_from, date_to)
            await generate_excel(context.bot, chat_id, slices, title, period)

        except ValueError:
            await update.message.reply_text(
                "❌ Wrong format. Use:\n"
                "/report → today\n"
                "/report7 → last 7 days\n"
                "/report 21-03-2026 → specific date\n"
                "/report 21-03-2026 25-03-2026 → date range"
            )
        return

async def daily_auto_report(bot, chat_id):
    """Called automatically at 6 PM every day."""
    data        = load_data()
    today_start = datetime.now().replace(hour=0, minute=0, second=0)
    today_end   = datetime.now().replace(hour=23, minute=59, second=59)
    today_data  = filter_data_by_date(data, today_start, today_end)
    period      = f"Today {datetime.now().strftime('%d-%m-%Y')}"
    await generate_excel(bot, chat_id, today_data, "AutoReport", period)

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
            daily_auto_report,
            'cron',
            hour=18,
            minute=0,
            args=[app.bot, int(GROUP_CHAT_ID)]
        )
    scheduler.start()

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
    main()
