from name_learner import (
    handle_mapname, handle_names,
    handle_forgetname, handle_mapping_excel,
    handle_exportnames
)

# bot_handlers.py — Telegram message and command handlers
# ⭐ EDIT THIS FILE to add new commands or change bot responses
import logging
from datetime import datetime, timedelta
from telegram import Update
from telegram.ext import ContextTypes

from config import GROUP_CHAT_ID
from data_store import load_data, save_data, load_name_mappings, filter_data_by_date
from name_utils import normalize_name
from image_reader import read_slips_from_image, parse_slips
from excel_writer import generate_excel

logger = logging.getLogger(__name__)

# ─── Photo Handler ────────────────────────────────────────────────────────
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

        await update.message.reply_text("📖 Reading slip(s)... please wait!")

        gemini_text = await read_slips_from_image(bytes(img_bytes))
        if not gemini_text:
            await update.message.reply_text(
                "❌ Could not read image. Please try again."
            )
            return

        slips = parse_slips(gemini_text)
        if not slips:
            logger.error(f"No slips parsed. Raw: {gemini_text}")
            await update.message.reply_text(
                "⚠️ Could not extract slip data. Please send a clearer photo."
            )
            return

        data     = load_data()
        mappings = load_name_mappings()
        replies  = []

        for idx, parsed in enumerate(slips, 1):
            normalized_name = normalize_name(parsed.get('customer_name', 'N/A'), mappings)

            # Determine total volume (diesel or petrol, whichever is filled)
            total_vol = parsed.get('diesel_vol', 0.0) or parsed.get('petrol_vol', 0.0)

            entry = {
                "timestamp":       datetime.now().isoformat(),
                "sender":          sender,
                "chat_id":         chat_id,
                "slip_no":         parsed['slip_no'],
                "raw_name":        parsed.get('customer_name', 'N/A'),
                "normalized_name": normalized_name,
                "total_amount":    parsed.get('total_amount', 0.0),
                "diesel_amount":   parsed.get('diesel_amount', 0.0),
                "petrol_amount":   parsed.get('petrol_amount', 0.0),
                "diesel_vol":      parsed.get('diesel_vol', 0.0),
                "petrol_vol":      parsed.get('petrol_vol', 0.0),
                "date":            parsed['date'],
                "type":            parsed['type'],
                "product":         parsed.get('product', 'N/A'),
                "nozzle_no":       parsed.get('nozzle_no', 'N/A'),
                "employee_name":   parsed.get('employee_name', 'N/A'),
            }
            data.append(entry)

            type_label   = "🔴 LOANED" if parsed['type'] == 'CREDIT' else "🟢 PAID"
            volume_label = f"{total_vol} L" if total_vol else "N/A"
            total_amt    = parsed.get('total_amount', 0.0)
            amount_label = f"Rs {total_amt}" if total_amt else 'N/A'
            header       = f"📋 Slip {idx}/{len(slips)}" if len(slips) > 1 else "📋 Slip"

            replies.append(
                f"{header}\n"
                f"🔢 Slip No: {parsed['slip_no']}\n"
                f"👤 Name: {normalized_name}\n"
                f"💰 Amount: {amount_label}\n"
                f"⛽ Volume: {volume_label}\n"
                f"🛢️ Product: {parsed.get('product', 'N/A')}\n"
                f"📅 Date: {parsed['date']}\n"
                f"📊 Type: {type_label}\n"
                f"🔧 Nozzle: {parsed.get('nozzle_no', 'N/A')}\n"
                f"👷 Employee: {parsed.get('employee_name', 'N/A')}"
            )

        save_data(data)

        full_msg = (
            f"✅ {len(slips)} slip(s) recorded!\n\n" +
            "\n─────────────────\n".join(replies) +
            f"\n\n🕐 {datetime.now().strftime('%d-%m-%Y %H:%M')}"
        )
        if len(full_msg) > 4000:
            for i in range(0, len(replies), 2):
                chunk = "\n─────────────────\n".join(replies[i:i+2])
                await update.message.reply_text(f"✅ Slips recorded:\n\n{chunk}")
        else:
            await update.message.reply_text(full_msg)

    except Exception as e:
        logger.error(f"Photo handler error: {e}")
        await update.message.reply_text("❌ Error reading slip. Please try again.")

# ─── Text / Command Handler ───────────────────────────────────────────────
async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    text    = (update.message.text or '').strip()
    cmd     = text.lower()

    # ⭐ ADD NEW COMMANDS HERE
    if cmd == '/status':
        data        = load_data()
        today_start = datetime.now().replace(hour=0,  minute=0,  second=0)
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

    elif cmd == '/report':
        data        = load_data()
        today_start = datetime.now().replace(hour=0,  minute=0,  second=0)
        today_end   = datetime.now().replace(hour=23, minute=59, second=59)
        today_data  = filter_data_by_date(data, today_start, today_end)
        await generate_excel(
            context.bot, chat_id, today_data,
            "Today", f"Today {datetime.now().strftime('%d-%m-%Y')}"
        )

    elif cmd == '/report7':
        data   = load_data()
        end    = datetime.now()
        start  = end - timedelta(days=7)
        slices = filter_data_by_date(data, start, end)
        await generate_excel(
            context.bot, chat_id, slices, "Last7Days",
            f"{start.strftime('%d-%m-%Y')} to {end.strftime('%d-%m-%Y')}"
        )

    elif cmd.startswith('/report '):
        parts = text.split()
        try:
            if len(parts) == 2:
                from datetime import datetime as dt
                date_from = dt.strptime(parts[1], '%d-%m-%Y')
                date_to   = date_from.replace(hour=23, minute=59, second=59)
                period, title = parts[1], parts[1].replace('-', '')
            elif len(parts) == 3:
                from datetime import datetime as dt
                date_from = dt.strptime(parts[1], '%d-%m-%Y')
                date_to   = dt.strptime(parts[2], '%d-%m-%Y').replace(
                    hour=23, minute=59, second=59
                )
                period = f"{parts[1]} to {parts[2]}"
                title  = f"{parts[1].replace('-','')}_{parts[2].replace('-','')}"
            else:
                raise ValueError()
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

    elif cmd == '/help':
        await update.message.reply_text(
            "📋 RCHPC Bot Commands\n\n"
            "📸 Send a photo → reads all slips\n\n"
            "─── Reports ───\n"
            "/report → today Excel report\n"
            "/report7 → last 7 days\n"
            "/report 21-03-2026 → specific date\n"
            "/report 21-03-2026 25-03-2026 → date range\n\n"
            "─── Name Learning ───\n"
            "/mapname Gurpeet → Gurpreet Panchvari\n"
            "/names → see all learned names\n"
            "/forgetname Gurpeet → remove a mapping\n"
            "/exportnames → download all mappings as Excel\n"
            "📎 Upload Excel → bulk import name mappings\n\n"
            "─── Info ───\n"
            "/status → bot status\n"
            "/help → this help"
        )
        
    elif cmd.startswith('/mapname'):
        await handle_mapname(update, context)

    elif cmd == '/names':
        await handle_names(update, context)

    elif cmd.startswith('/forgetname'):
        await handle_forgetname(update, context)

    elif cmd == '/exportnames':
        await handle_exportnames(update, context)

# ─── Auto Daily Report ────────────────────────────────────────────────────
async def daily_auto_report(bot, chat_id):
    data        = load_data()
    today_start = datetime.now().replace(hour=0,  minute=0,  second=0)
    today_end   = datetime.now().replace(hour=23, minute=59, second=59)
    today_data  = filter_data_by_date(data, today_start, today_end)
    await generate_excel(
        bot, chat_id, today_data,
        "AutoReport", f"Today {datetime.now().strftime('%d-%m-%Y')}"
    )
