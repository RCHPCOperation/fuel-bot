# name_learner.py — Manager name mapping commands
# ⭐ EDIT THIS FILE to change how manager teaches the bot name mappings

import logging
import io
import openpyxl
from telegram import Update
from telegram.ext import ContextTypes
from data_store import load_name_mappings, save_name_mappings

logger = logging.getLogger(__name__)

# ─── /mapname command ─────────────────────────────────────────────────────────
# Usage: /mapname wrong_name → correct_name
# Example: /mapname Gurpeet → Gurpreet Panchvari
async def handle_mapname(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (update.message.text or '').strip()

    # Parse: /mapname Gurpeet → Gurpreet Panchvari
    parts = text.split(None, 1)  # split off /mapname
    if len(parts) < 2 or '→' not in parts[1]:
        await update.message.reply_text(
            "❌ Wrong format.\n\n"
            "Use: /mapname wrong_name → correct_name\n\n"
            "Example:\n"
            "/mapname Gurpeet → Gurpreet Panchvari\n"
            "/mapname गुरपीत → Gurpreet Panchvari\n"
            "/mapname Sohan → Sohan Kumar Verma"
        )
        return

    mapping_part  = parts[1]
    arrow_parts   = mapping_part.split('→', 1)
    wrong_name    = arrow_parts[0].strip()
    correct_name  = arrow_parts[1].strip()

    if not wrong_name or not correct_name:
        await update.message.reply_text("❌ Both names must be provided.")
        return

    mappings = load_name_mappings()

    # Find all existing keys that fuzzy match wrong_name and update them too
    updated_keys = []
    for existing_key in list(mappings.keys()):
        if existing_key.lower() == wrong_name.lower():
            mappings[existing_key] = correct_name
            updated_keys.append(existing_key)

    # Always add the exact wrong_name mapping
    mappings[wrong_name] = correct_name
    if wrong_name not in updated_keys:
        updated_keys.append(wrong_name)

    save_name_mappings(mappings)

    logger.info(f"Manager mapped: '{wrong_name}' → '{correct_name}'")
    await update.message.reply_text(
        f"✅ Name mapping saved!\n\n"
        f"❌ Wrong: {wrong_name}\n"
        f"✅ Correct: {correct_name}\n\n"
        f"🔄 Updated {len(updated_keys)} mapping(s)\n"
        f"All future slips with '{wrong_name}' will show as '{correct_name}'"
    )

# ─── /names command ───────────────────────────────────────────────────────────
# Usage: /names → show all learned name mappings
async def handle_names(update: Update, context: ContextTypes.DEFAULT_TYPE):
    mappings = load_name_mappings()

    if not mappings:
        await update.message.reply_text(
            "📋 No name mappings learned yet.\n\n"
            "Use /mapname to teach the bot:\n"
            "/mapname Gurpeet → Gurpreet Panchvari"
        )
        return

    # Group by canonical name
    canonical_map = {}
    for wrong, correct in mappings.items():
        canonical_map.setdefault(correct, []).append(wrong)

    lines = ["📋 Learned Name Mappings\n"]
    for correct, wrongs in sorted(canonical_map.items()):
        # Only show variants that are actually different from canonical
        variants = [w for w in wrongs if w.lower() != correct.lower()]
        if variants:
            lines.append(f"✅ {correct}")
            for v in variants:
                lines.append(f"   ↩️ {v}")
            lines.append("")

    if len(lines) == 1:
        await update.message.reply_text(
            "📋 No variant mappings yet — all names map to themselves."
        )
        return

    msg = "\n".join(lines)

    # Split if too long
    if len(msg) > 4000:
        chunks = []
        current = ""
        for line in lines:
            if len(current) + len(line) > 3800:
                chunks.append(current)
                current = line + "\n"
            else:
                current += line + "\n"
        if current:
            chunks.append(current)
        for chunk in chunks:
            await update.message.reply_text(chunk)
    else:
        await update.message.reply_text(msg)

# ─── /forgetname command ──────────────────────────────────────────────────────
# Usage: /forgetname wrong_name → remove a mapping
async def handle_forgetname(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text  = (update.message.text or '').strip()
    parts = text.split(None, 1)

    if len(parts) < 2:
        await update.message.reply_text(
            "❌ Wrong format.\n\n"
            "Use: /forgetname name_to_remove\n\n"
            "Example:\n"
            "/forgetname Gurpeet"
        )
        return

    name_to_remove = parts[1].strip()
    mappings       = load_name_mappings()
    removed        = []

    # Remove exact match
    if name_to_remove in mappings:
        del mappings[name_to_remove]
        removed.append(name_to_remove)

    # Also remove case-insensitive matches
    for key in list(mappings.keys()):
        if key.lower() == name_to_remove.lower() and key not in removed:
            del mappings[key]
            removed.append(key)

    if removed:
        save_name_mappings(mappings)
        await update.message.reply_text(
            f"✅ Removed {len(removed)} mapping(s) for '{name_to_remove}'"
        )
    else:
        await update.message.reply_text(
            f"⚠️ No mapping found for '{name_to_remove}'\n\n"
            f"Use /names to see all mappings."
        )

# ─── Excel file upload handler ────────────────────────────────────────────────
# Manager uploads Excel with two columns: Wrong Name | Correct Name
async def handle_mapping_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """
    Manager uploads an Excel file with name mappings.
    Excel must have 2 columns:
    Column A: Wrong/variant name
    Column B: Correct canonical name
    First row = header (skipped)
    """
    try:
        file      = await context.bot.get_file(update.message.document.file_id)
        file_bytes = await file.download_as_bytearray()

        wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
        ws = wb.active

        mappings  = load_name_mappings()
        count     = 0
        errors    = []

        # Skip header row (row 1)
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 2:
                continue
            wrong   = str(row[0]).strip() if row[0] else ''
            correct = str(row[1]).strip() if row[1] else ''

            if not wrong or not correct:
                continue
            if wrong.lower() in ('none', 'n/a', ''):
                continue

            mappings[wrong]   = correct
            mappings[correct] = correct  # canonical maps to itself
            count += 1
            logger.info(f"Excel mapping: '{wrong}' → '{correct}'")

        save_name_mappings(mappings)

        await update.message.reply_text(
            f"✅ Name mappings loaded from Excel!\n\n"
            f"📊 {count} mappings imported\n"
            f"📋 Total mappings now: {len(mappings)}\n\n"
            f"Use /names to see all mappings."
        )

    except Exception as e:
        logger.error(f"Excel mapping error: {e}")
        await update.message.reply_text(
            "❌ Error reading Excel file.\n\n"
            "Please make sure:\n"
            "• File is .xlsx format\n"
            "• Column A = Wrong name\n"
            "• Column B = Correct name\n"
            "• First row is header"
        )

# ─── /exportnames command ─────────────────────────────────────────────────────
# Export all name mappings as Excel for manager to review/edit
async def handle_exportnames(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        mappings = load_name_mappings()

        if not mappings:
            await update.message.reply_text("📋 No mappings to export yet.")
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Name Mappings"

        from openpyxl.styles import Font, PatternFill, Alignment
        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(color="FFFFFF", bold=True)
        ctr      = Alignment(horizontal='center')

        # Headers
        for col, h in enumerate(["Variant Name", "Canonical Name"], 1):
            c           = ws.cell(row=1, column=col, value=h)
            c.fill      = hdr_fill
            c.font      = hdr_font
            c.alignment = ctr

        # Data
        for i, (wrong, correct) in enumerate(sorted(mappings.items()), 2):
            ws.cell(row=i, column=1, value=wrong).alignment   = ctr
            ws.cell(row=i, column=2, value=correct).alignment = ctr

        # Auto width
        for col in ws.columns:
            w = max((len(str(c.value or '')) for c in col), default=15)
            ws.column_dimensions[col[0].column_letter].width = min(w + 4, 50)

        filename = "RCHPC_Name_Mappings.xlsx"
        wb.save(f"/tmp/{filename}")

        with open(f"/tmp/{filename}", 'rb') as f:
            await context.bot.send_document(
                chat_id=update.effective_chat.id,
                document=f,
                filename=filename,
                caption=(
                    f"📋 RCHPC Name Mappings Export\n"
                    f"📊 {len(mappings)} total mappings\n\n"
                    f"To update:\n"
                    f"1. Edit Column A (variants) and Column B (correct names)\n"
                    f"2. Send the file back to the bot\n"
                    f"Bot will learn all mappings automatically!"
                )
            )
    except Exception as e:
        logger.error(f"Export names error: {e}")
        await update.message.reply_text("❌ Error exporting name mappings.")
