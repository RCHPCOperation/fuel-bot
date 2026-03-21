# excel_writer.py — Excel report generation
# ⭐ EDIT THIS FILE to change Excel columns, formatting, sheets
import logging
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

logger = logging.getLogger(__name__)

async def generate_excel(bot, chat_id, data, title, period_label):
    """Generate Excel report and send to Telegram chat."""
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

        # ⭐ ADD OR REMOVE COLUMNS HERE
        headers = [
            "#", "Slip No", "Customer Name", "Raw Name",
            "Amount (Rs)", "Volume (L)", "Product",
            "Slip Date", "Transaction", "Island",
            "Employee", "Recorded By", "Recorded At"
        ]
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.fill, c.font, c.alignment = hdr_fill, hdr_font, ctr

        # Build customer summary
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

        # ⭐ ADD OR REMOVE DATA ROW FIELDS HERE
        for i, e in enumerate(data, 2):
            t           = e.get('type', 'CREDIT')
            color       = "FFE6E6" if t == 'CREDIT' else "E6FFE6"
            fill        = PatternFill("solid", fgColor=color)
            trans_label = 'LOANED' if t == 'CREDIT' else 'PAID'
            volume_val  = 'N/A'    if t == 'DEBIT'  else e.get('volume', 'N/A')
            ts          = (e.get('timestamp') or '')[:16].replace('T', ' ')

            for col, val in enumerate([
                i - 1,
                e.get('slip_no',         'N/A'),
                e.get('normalized_name', 'N/A'),
                e.get('raw_name',        'N/A'),
                e.get('amount',          'N/A'),
                volume_val,
                e.get('product',         'PETROL'),
                e.get('date',            'N/A'),
                trans_label,
                e.get('island',          'N/A'),
                e.get('employee',        'N/A'),
                e.get('sender',          'N/A'),
                ts,
            ], 1):
                c           = ws.cell(row=i, column=col, value=val)
                c.fill      = fill
                c.alignment = ctr

        # ⭐ CUSTOMER SUMMARY SHEET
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

        # Auto column width
        for sheet in [ws, ws2]:
            for col in sheet.columns:
                w = max((len(str(c.value or '')) for c in col), default=10)
                sheet.column_dimensions[
                    col[0].column_letter
                ].width = min(w + 4, 40)

        filename = f"RCHPC_{title}_{datetime.now().strftime('%d%m%Y_%H%M')}.xlsx"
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
