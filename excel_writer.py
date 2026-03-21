# excel_writer.py — Excel report generation
# ⭐ EDIT THIS FILE to change Excel columns, formatting, sheets

import logging
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

logger = logging.getLogger(__name__)

def _fmt(v, default='N/A'):
    """Format number, return default if zero or None."""
    if v is None or v == '' or v == 0 or v == 0.0:
        return default
    try:
        f = float(v)
        return round(f, 2) if f != 0 else default
    except:
        return v if v else default

async def generate_excel(bot, chat_id, data, title, period_label):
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

        ctr = Alignment(horizontal='center', wrap_text=True)

        # ── Row 1: Group Headers ─────────────────────────────────────────
        groups = [
            (1,  2,  "SLIP INFO",      "1F4E79"),
            (3,  3,  "CUSTOMER",       "1F4E79"),
            (4,  4,  "NOZZLE",         "4472C4"),
            (5,  7,  "DIESEL",         "833C00"),
            (8,  10, "PETROL",         "375623"),
            (11, 11, "TOTAL",          "1F4E79"),
            (12, 12, "TOKEN",          "4472C4"),
            (13, 13, "COMMENTS",       "595959"),
        ]
        for start, end, label, color in groups:
            ws.merge_cells(
                start_row=1, start_column=start,
                end_row=1,   end_column=end
            )
            c           = ws.cell(row=1, column=start, value=label)
            c.fill      = PatternFill("solid", fgColor=color)
            c.font      = Font(name='Arial', color="FFFFFF", bold=True, size=11)
            c.alignment = ctr

        # ── Row 2: Column Headers ────────────────────────────────────────
        col_headers = [
            # SLIP INFO (1-2)
            "Slip No",
            "Date",
            # CUSTOMER (3)
            "Customer Name",
            # NOZZLE (4)
            "Nozzle No",
            # DIESEL (5-7)
            "Diesel Vol (L)",
            "Diesel Rate (Rs/L)",
            "Diesel Amt (Rs)",
            # PETROL (8-10)
            "Petrol Vol (L)",
            "Petrol Rate (Rs/L)",
            "Petrol Amt (Rs)",
            # TOTAL (11)
            "Total Amt (Rs)",
            # TOKEN (12)
            "Token No",
            # COMMENTS (13)
            "Comments",
        ]
        for col, h in enumerate(col_headers, 1):
            c           = ws.cell(row=2, column=col, value=h)
            c.fill      = PatternFill("solid", fgColor="2E75B6")
            c.font      = Font(name='Arial', color="FFFFFF", bold=True, size=10)
            c.alignment = ctr

        ws.freeze_panes = "A3"

        # ── Customer Summary dict ────────────────────────────────────────
        summary = {}
        for e in data:
            n = e.get('normalized_name', e.get('customer_name', 'N/A'))
            summary.setdefault(n, {
                'credit_count': 0,
                'debit_count':  0,
                'total_loaned': 0.0,
                'total_paid':   0.0,
                'diesel_vol':   0.0,
                'petrol_vol':   0.0,
                'diesel_amt':   0.0,
                'petrol_amt':   0.0,
            })
            amt = e.get('total_amount', 0) or 0
            try:
                amt = float(amt)
            except:
                amt = 0
            if e.get('type') == 'CREDIT':
                summary[n]['credit_count'] += 1
                summary[n]['total_loaned'] += amt
                summary[n]['diesel_vol']   += float(e.get('diesel_vol',    0) or 0)
                summary[n]['petrol_vol']   += float(e.get('petrol_vol',    0) or 0)
                summary[n]['diesel_amt']   += float(e.get('diesel_amount', 0) or 0)
                summary[n]['petrol_amt']   += float(e.get('petrol_amount', 0) or 0)
            else:
                summary[n]['debit_count']  += 1
                summary[n]['total_paid']   += amt

        # ── Data Rows (start from row 3) ─────────────────────────────────
        for i, e in enumerate(data, 3):
            t           = e.get('type', 'CREDIT')
            base_color  = "FFF2CC" if t == 'CREDIT' else "E2EFDA"
            base_fill   = PatternFill("solid", fgColor=base_color)

            # Build comments — everything else goes here
            comments_parts = []
            if e.get('vehicle_info',   'N/A') != 'N/A':
                comments_parts.append(f"Vehicle: {e['vehicle_info']}")
            if e.get('diesel_vivrn',   'N/A') != 'N/A':
                comments_parts.append(
                    f"D-Vivrn: {e['diesel_vivrn']} ({e.get('diesel_vivrn_type','')}) "
                )
            if e.get('petrol_vivrn',   'N/A') != 'N/A':
                comments_parts.append(
                    f"P-Vivrn: {e['petrol_vivrn']} ({e.get('petrol_vivrn_type','')})"
                )
            if e.get('employee_name',  'N/A') != 'N/A':
                comments_parts.append(f"Employee: {e['employee_name']}")
            if e.get('payment_method', 'N/A') not in ('N/A', 'CREDIT'):
                comments_parts.append(f"Payment: {e['payment_method']}")
            if e.get('row1_commodity', 'N/A') != 'N/A':
                comments_parts.append(f"Row1: {e['row1_commodity']}")
            if e.get('row2_commodity', 'N/A') != 'N/A':
                comments_parts.append(f"Row2: {e['row2_commodity']}")
            if e.get('sender',         'N/A') != 'N/A':
                comments_parts.append(f"By: {e['sender']}")
            ts = (e.get('timestamp') or '')[:16].replace('T', ' ')
            if ts:
                comments_parts.append(f"At: {ts}")

            comments = " | ".join(comments_parts) if comments_parts else 'N/A'

            row_values = [
                # SLIP INFO
                e.get('slip_no',        'N/A'),
                e.get('date',           'N/A'),
                # CUSTOMER
                e.get('normalized_name',
                      e.get('customer_name', 'N/A')),
                # NOZZLE
                e.get('nozzle_no',      'N/A'),
                # DIESEL
                _fmt(e.get('diesel_vol',    0)),
                _fmt(e.get('diesel_rate',   0)),
                _fmt(e.get('diesel_amount', 0)),
                # PETROL
                _fmt(e.get('petrol_vol',    0)),
                _fmt(e.get('petrol_rate',   0)),
                _fmt(e.get('petrol_amount', 0)),
                # TOTAL
                _fmt(e.get('total_amount',  0)),
                # TOKEN
                e.get('token_no',       'N/A'),
                # COMMENTS
                comments,
            ]

            for col, val in enumerate(row_values, 1):
                c           = ws.cell(row=i, column=col, value=val)
                c.font      = Font(name='Arial', size=10)
                c.alignment = ctr
                # Diesel columns — light brown
                if 5 <= col <= 7:
                    c.fill = PatternFill("solid", fgColor="FCE4D6")
                # Petrol columns — light green
                elif 8 <= col <= 10:
                    c.fill = PatternFill("solid", fgColor="E2EFDA")
                # Comments — light grey
                elif col == 13:
                    c.fill = PatternFill("solid", fgColor="F2F2F2")
                    c.alignment = Alignment(
                        horizontal='left', wrap_text=True
                    )
                else:
                    c.fill = base_fill

        # ── Sheet 2: Customer Summary ────────────────────────────────────
        ws2 = wb.create_sheet("Customer Summary")
        s2_headers = [
            "Customer Name",
            "Credit Slips",
            "Payment Slips",
            "Total Loaned (Rs)",
            "Total Paid (Rs)",
            "Outstanding (Rs)",
            "Status",
            "Total Diesel Vol (L)",
            "Total Petrol Vol (L)",
            "Total Diesel Amt (Rs)",
            "Total Petrol Amt (Rs)",
        ]
        for col, h in enumerate(s2_headers, 1):
            c           = ws2.cell(row=1, column=col, value=h)
            c.font      = Font(name='Arial', bold=True, color="FFFFFF")
            c.fill      = PatternFill("solid", fgColor="1F4E79")
            c.alignment = ctr

        ws2.freeze_panes = "A2"

        for i, (name, s) in enumerate(summary.items(), 2):
            outstanding = round(s['total_loaned'] - s['total_paid'], 2)
            status      = "CLEARED" if outstanding == 0 \
                          else f"DUE Rs {outstanding:.0f}"
            row = [
                name,
                s['credit_count'],
                s['debit_count'],
                round(s['total_loaned'], 2),
                round(s['total_paid'],   2),
                outstanding,
                status,
                round(s['diesel_vol'],   2),
                round(s['petrol_vol'],   2),
                round(s['diesel_amt'],   2),
                round(s['petrol_amt'],   2),
            ]
            for col, val in enumerate(row, 1):
                c           = ws2.cell(row=i, column=col, value=val)
                c.font      = Font(name='Arial', size=10)
                c.alignment = ctr

            ws2.cell(row=i, column=6).fill = PatternFill(
                "solid",
                fgColor="FFE6E6" if outstanding > 0 else "E6FFE6"
            )
            ws2.cell(row=i, column=7).font = Font(
                name='Arial', bold=True,
                color="CC0000" if outstanding > 0 else "006600"
            )

        # ── Sheet 3: Daily Fuel Summary ──────────────────────────────────
        ws3 = wb.create_sheet("Daily Summary")
        s3_headers = [
            "Date",
            "Total Slips",
            "Credit Slips",
            "Payment Slips",
            "Diesel Vol (L)",
            "Petrol Vol (L)",
            "Diesel Amt (Rs)",
            "Petrol Amt (Rs)",
            "Total Fuel Amt (Rs)",
            "Total Payments Recd (Rs)",
        ]
        for col, h in enumerate(s3_headers, 1):
            c           = ws3.cell(row=1, column=col, value=h)
            c.font      = Font(name='Arial', bold=True, color="FFFFFF")
            c.fill      = PatternFill("solid", fgColor="1F4E79")
            c.alignment = ctr

        ws3.freeze_panes = "A2"

        date_data = {}
        for e in data:
            d = e.get('date', 'N/A')
            date_data.setdefault(d, {
                'total': 0, 'credit': 0, 'debit': 0,
                'diesel_vol': 0, 'petrol_vol': 0,
                'diesel_amt': 0, 'petrol_amt': 0,
                'payments':   0,
            })
            date_data[d]['total'] += 1
            if e.get('type') == 'CREDIT':
                date_data[d]['credit']     += 1
                date_data[d]['diesel_vol'] += float(e.get('diesel_vol',    0) or 0)
                date_data[d]['petrol_vol'] += float(e.get('petrol_vol',    0) or 0)
                date_data[d]['diesel_amt'] += float(e.get('diesel_amount', 0) or 0)
                date_data[d]['petrol_amt'] += float(e.get('petrol_amount', 0) or 0)
            else:
                date_data[d]['debit']    += 1
                date_data[d]['payments'] += float(e.get('total_amount', 0) or 0)

        for i, (date, ds) in enumerate(sorted(date_data.items()), 2):
            row = [
                date,
                ds['total'],
                ds['credit'],
                ds['debit'],
                round(ds['diesel_vol'], 2),
                round(ds['petrol_vol'], 2),
                round(ds['diesel_amt'], 2),
                round(ds['petrol_amt'], 2),
                round(ds['diesel_amt'] + ds['petrol_amt'], 2),
                round(ds['payments'],   2),
            ]
            for col, val in enumerate(row, 1):
                c           = ws3.cell(row=i, column=col, value=val)
                c.font      = Font(name='Arial', size=10)
                c.alignment = ctr

        # ── Sheet 4: Raw Slip Data (debug) ───────────────────────────────
        ws4 = wb.create_sheet("Raw Slip Data")
        raw_headers = [
            "Slip No", "Date", "Nozzle", "Token", "Comments",
            "Customer (Raw)", "Customer (Normalized)", "Employee",
            "Row1 Vivrn", "Row1 Type", "Row1 Vol",
            "Row1 Rate रु", "Row1 Rate पै", "Row1 Rate",
            "Row1 Amt रु", "Row1 Amt पै", "Row1 Amt",
            "Row1 Commodity",
            "Row2 Vivrn", "Row2 Type", "Row2 Vol",
            "Row2 Rate रु", "Row2 Rate पै", "Row2 Rate",
            "Row2 Amt रु", "Row2 Amt पै", "Row2 Amt",
            "Row2 Commodity",
            "Total रु", "Total पै", "Total Amt",
            "Product", "Payment", "Type",
            "Recorded By", "Recorded At",
        ]
        for col, h in enumerate(raw_headers, 1):
            c           = ws4.cell(row=1, column=col, value=h)
            c.font      = Font(name='Arial', bold=True, color="FFFFFF")
            c.fill      = PatternFill("solid", fgColor="404040")
            c.alignment = ctr

        ws4.freeze_panes = "A2"

        for i, e in enumerate(data, 2):
            ts = (e.get('timestamp') or '')[:16].replace('T', ' ')
            raw_row = [
                e.get('slip_no',           'N/A'),
                e.get('date',              'N/A'),
                e.get('nozzle_no',         'N/A'),
                e.get('token_no',          'N/A'),
                e.get('comments',          'N/A'),
                e.get('customer_name',     'N/A'),
                e.get('normalized_name',   'N/A'),
                e.get('employee_name',     'N/A'),
                e.get('row1_vivrn',        'N/A'),
                e.get('row1_vivrn_type',   'N/A'),
                _fmt(e.get('row1_vol',     0)),
                _fmt(e.get('row1_rate_ru', 0)),
                _fmt(e.get('row1_rate_pai',0)),
                _fmt(e.get('row1_rate',    0)),
                _fmt(e.get('row1_amt_ru',  0)),
                _fmt(e.get('row1_amt_pai', 0)),
                _fmt(e.get('row1_amount',  0)),
                e.get('row1_commodity',    'N/A'),
                e.get('row2_vivrn',        'N/A'),
                e.get('row2_vivrn_type',   'N/A'),
                _fmt(e.get('row2_vol',     0)),
                _fmt(e.get('row2_rate_ru', 0)),
                _fmt(e.get('row2_rate_pai',0)),
                _fmt(e.get('row2_rate',    0)),
                _fmt(e.get('row2_amt_ru',  0)),
                _fmt(e.get('row2_amt_pai', 0)),
                _fmt(e.get('row2_amount',  0)),
                e.get('row2_commodity',    'N/A'),
                _fmt(e.get('total_ru',     0)),
                _fmt(e.get('total_pai',    0)),
                _fmt(e.get('total_amount', 0)),
                e.get('product',           'N/A'),
                e.get('payment_method',    'N/A'),
                e.get('type',              'N/A'),
                e.get('sender',            'N/A'),
                ts,
            ]
            for col, val in enumerate(raw_row, 1):
                c           = ws4.cell(row=i, column=col, value=val)
                c.font      = Font(name='Arial', size=10)
                c.alignment = ctr

        # ── Auto column width for all sheets ─────────────────────────────
        for sheet in [ws, ws2, ws3, ws4]:
            for col in sheet.columns:
                # Skip merged cells — they don't have column_letter
                real_cells = [c for c in col if hasattr(c, 'column_letter')]
                if not real_cells:
                    continue
                w = max(
                    (len(str(c.value or '')) for c in real_cells),
                    default=10
                )
                sheet.column_dimensions[
                    real_cells[0].column_letter
                ].width = min(w + 4, 35)

        # Make comments column wider
        ws.column_dimensions['M'].width = 60

        # ── Save and Send ─────────────────────────────────────────────────
        filename = (
            f"RCHPC_{title}_{datetime.now().strftime('%d%m%Y_%H%M')}.xlsx"
        )
        wb.save(f"/tmp/{filename}")

        credit_count = sum(1 for e in data if e.get('type') == 'CREDIT')
        debit_count  = sum(1 for e in data if e.get('type') == 'DEBIT')
        total_diesel = sum(float(e.get('diesel_vol',    0) or 0) for e in data)
        total_petrol = sum(float(e.get('petrol_vol',    0) or 0) for e in data)
        total_loaned = sum(
            float(e.get('total_amount', 0) or 0)
            for e in data if e.get('type') == 'CREDIT'
        )
        total_paid = sum(
            float(e.get('total_amount', 0) or 0)
            for e in data if e.get('type') == 'DEBIT'
        )

        with open(f"/tmp/{filename}", 'rb') as f:
            await bot.send_document(
                chat_id=chat_id,
                document=f,
                filename=filename,
                caption=(
                    f"📊 RCHPC Report — {period_label}\n"
                    f"🕐 {datetime.now().strftime('%d-%m-%Y %H:%M')}\n"
                    f"─────────────────────\n"
                    f"📋 Total slips: {len(data)}\n"
                    f"🔴 Loaned: {credit_count} = Rs {total_loaned:.0f}\n"
                    f"🟢 Paid: {debit_count} = Rs {total_paid:.0f}\n"
                    f"🛢️ Diesel: {round(total_diesel, 2)} L\n"
                    f"⛽ Petrol: {round(total_petrol, 2)} L\n"
                    f"👥 Customers: {len(summary)}\n"
                    f"─────────────────────\n"
                    f"📑 4 sheets: Slip Details,\n"
                    f"   Customer Summary,\n"
                    f"   Daily Summary, Raw Data"
                )
            )
        logger.info(f"Report sent: {filename}")

    except Exception as e:
        logger.error(f"Excel error: {e}")
        await bot.send_message(
            chat_id=chat_id,
            text="❌ Error generating report."
        )
