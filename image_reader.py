# image_reader.py — Gemini prompt + slip parsing
# ⭐ EDIT THIS FILE to improve slip reading accuracy

import re
import io
import base64
import logging
from datetime import datetime
from PIL import Image
from config import model

logger = logging.getLogger(__name__)

# ─── Pump Constants ───────────────────────────────────────────────────────────
PUMP_NAME    = "Shri Ramchandra HP Centre"
PUMP_ADDRESS = "Lakhimpur Road, Bhira-Kheri 262901 UP"

# ─── Commodity Rate Ranges (Rs per litre) ────────────────────────────────────
# Update these if fuel prices change significantly
DIESEL_RATE_MIN = 80.0
DIESEL_RATE_MAX = 95.0
PETROL_RATE_MIN = 95.0
PETROL_RATE_MAX = 120.0

def identify_commodity_by_rate(rate: float) -> str:
    """Identify fuel type purely from rate per litre."""
    if rate == 0:
        return 'NONE'
    if DIESEL_RATE_MIN <= rate <= DIESEL_RATE_MAX:
        return 'DIESEL'
    if PETROL_RATE_MIN <= rate <= PETROL_RATE_MAX:
        return 'PETROL'
    return 'UNKNOWN'

# ─── Date Normalizer ──────────────────────────────────────────────────────────
def normalize_date(date_str: str) -> str:
    if not date_str:
        return datetime.now().strftime('%d-%m-%Y')
    today = datetime.now().strftime('%d-%m-%Y')
    if date_str.strip() in ['आज', 'aaj', 'today', 'TODAY', 'Today', 'N/A']:
        return today
    formats = [
        '%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d',
        '%d-%m-%y', '%d/%m/%y',
        '%d %m %Y', '%d %b %Y', '%d %B %Y',
        '%d/%m/%y %H:%M:%S', '%d/%m/%Y %H:%M:%S',
        '%d %b %Y, %I:%M:%S %p', '%d %b %Y, %H:%M:%S',
        '%d.%m.%y', '%d.%m.%Y',
    ]
    clean = date_str.strip()
    for fmt in formats:
        try:
            return datetime.strptime(clean, fmt).strftime('%d-%m-%Y')
        except ValueError:
            continue
    match = re.search(r'(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})', date_str)
    if match:
        return normalize_date(match.group(1))
    return date_str

# ─── Parse रु/पै Number Format ────────────────────────────────────────────────
def parse_ru_pai(ru_val, pai_val=0) -> float:
    """
    Parse Indian rupee/paise notation:
    ru=88, pai=42  → 88.42
    ru=2000, pai=0 → 2000.0
    ru=88/42       → 88.42 (slash notation, single field)
    """
    try:
        ru_str  = str(ru_val  or '0').strip().replace(',', '')
        pai_str = str(pai_val or '0').strip().replace(',', '')

        # Slash notation in ru field: 88/42 → 88.42
        if '/' in ru_str:
            parts = ru_str.split('/')
            return float(f"{parts[0].strip()}.{parts[1].strip()}")

        ru  = float(ru_str)  if ru_str  else 0.0
        pai = float(pai_str) if pai_str else 0.0
        if pai > 0:
            return round(ru + pai / 100, 2)
        return ru
    except (ValueError, ZeroDivisionError):
        return 0.0

def parse_indian_number(value) -> float:
    """
    Parse any number in Indian slip format:
    22/62 → 22.62, 88/42 → 88.42, 2000 → 2000.0
    """
    if not value or str(value).strip() in ('N/A', 'n/a', '0', ''):
        return 0.0
    value = str(value).strip().replace(',', '').replace(
        '₹', '').replace('Rs', '').strip()
    if '/' in value:
        parts = value.split('/')
        if len(parts) == 2:
            try:
                return float(f"{parts[0].strip()}.{parts[1].strip()}")
            except ValueError:
                pass
    try:
        return float(value)
    except ValueError:
        return 0.0

# ─── Gemini Image Reader ──────────────────────────────────────────────────────
async def read_slips_from_image(image_bytes: bytes):
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        if img.width < 1200:
            ratio = 1200 / img.width
            img = img.resize((1200, int(img.height * ratio)), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, format='JPEG', quality=95)
        image_data = base64.standard_b64encode(
            buf.getvalue()).decode('utf-8')
        today = datetime.now().strftime('%d-%m-%Y')

        prompt = f"""You are reading handwritten fuel credit slips from
Shri Ramchandra HP Centre, India. Today is {today}.

This image may have ONE or MULTIPLE slips. Read ALL of them carefully.
Output one ---SLIP--- block per physical slip found.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
SLIP TYPE 1: HANDWRITTEN HP FUEL CREDIT SLIP
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

SLIP LAYOUT:
┌─────────────────────────────────────────────┐
│  [NOZZLE NO - circled number at very top]   │
│  Tin/GSTIN/Phone (ignore - always same)     │
│  श्री रामचन्द्र एच पी सेन्टर (ignore)     │
│                                             │
│  नं० [SLIP_NO]    दिनांक [DATE]            │
│  श्री [CUSTOMER NAME]                       │
│                                             │
│  ┌──────────┬────────┬──────┬──────────┐   │
│  │ विवरण   │ मात्रा │  दर  │  मूल्य   │   │
│  │(template)│ (qty) │रु|पै │  रु | पै │   │
│  ├──────────┼────────┼──────┼──────────┤   │
│  │ डीजल    │        │      │          │   │
│  │ [info]  │[litres]│[rate]│ [amount] │   │
│  ├──────────┼────────┼──────┼──────────┤   │
│  │ पेट्रोल │        │      │          │   │
│  │ [info]  │[litres]│[rate]│ [amount] │   │
│  └──────────┴────────┴──────┴──────────┘   │
│                                             │
│  टोकन [TOKEN]      टोटल [TOTAL रु | पै]   │
│  हस्ताक्षर [EMPLOYEE SIGNATURE]            │
└─────────────────────────────────────────────┘

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
⭐ CRITICAL READING RULES:
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

RULE 1 — COMMODITY IS DETERMINED BY दर (RATE), NOT ROW LABEL:
  The printed row labels डीजल and पेट्रोल are just a template.
  The ACTUAL commodity is identified by the rate written in दर column:
  • Rate Rs 80-95/litre  → DIESEL
  • Rate Rs 95-120/litre → PETROL
  • Rate cell BLANK      → No fuel dispensed in that row (ignore that row)
  
  Example: If employee writes rate 88.42 under पेट्रोल row → it's DIESEL
  Example: If डीजल row has no rate written → no diesel dispensed

RULE 2 — दर COLUMN HAS TWO SUB-COLUMNS: रु० AND पै०:
  Rate is written ONCE per row (for whichever fuel was dispensed).
  Read as: दर रु=88, पै=42 → Rate = Rs 88.42 per litre
  Diesel rate today ≈ Rs 88.42/L
  Petrol rate today ≈ Rs 93-105/L (always higher than diesel)

RULE 3 — मात्रा (QUANTITY) USES रु/पै DECIMAL NOTATION:
  22/62 means 22.62 litres — this is NOT division
  40    means 40.0  litres
  NEVER round or split — preserve exact decimal

RULE 4 — मूल्य (AMOUNT) HAS TWO SUB-COLUMNS रु AND पै PER ROW:
  Each fuel row has its own amount in रु and पै
  Example: मूल्य रु=2000, पै=00 → Rs 2000.00
  Only fill amount for rows where rate is also written

RULE 5 — VIVRN (विवरण) COLUMN — WHAT CAN BE WRITTEN:
  Only record विवरण text for rows where rate IS also written.
  If rate is blank → that row is unused → विवरण = N/A
  
  Types of text in विवरण:
  a) Last 4 digits of vehicle number → VEHICLE_DIGITS  (e.g. 0433)
  b) Full vehicle registration       → VEHICLE_REG     (e.g. UP32-D-Gr-6674)
  c) Meter/odometer reading          → METER_READING   (near word "reading")
  d) Customer's internal vehicle ref → VEHICLE_REF     (e.g. 605.01, 2+2r)
  e) Nothing written                 → N/A

RULE 6 — CUSTOMER NAME (श्री FIELD):
  Could be person name, business name, OR vehicle registration
  If vehicle registration written in श्री field → treat it as customer name
  Always transliterate Hindi to English
  Example: अचल ट्रेडिंग → Achal Trading
  Example: UP32-D-Gr-6674 → keep as-is (already English)

RULE 7 — TOKEN (टोकन):
  ONLY record if a NUMBER is written
  If a PERSON'S NAME is written in token area → put it in COMMENTS field
  Token field = N/A if no number present

RULE 8 — EMPLOYEE (हस्ताक्षर):
  Name written in signature area = employee name
  Transliterate Hindi to English
  Example: अनीस → Anees, राजेंद्र → Rajendra

RULE 9 — NOZZLE NUMBER:
  Circled or isolated number at the very TOP of slip
  Example: ④ or (4) = Nozzle 4
  This is the pump nozzle number, separate from slip number

RULE 10 — TOTAL (टोटल):
  Final amount in रु/पै format
  = sum of all fuel row amounts

━━━━━━━━━━━━━━━━━━━━━━━━━━━
REAL SLIP EXAMPLES FOR REFERENCE:
━━━━━━━━━━━━━━━━━━━━━━━━━━━

Slip 9224: Customer=Achal Trading, Nozzle=4, Token=2683
  डीजल row: vivrn=0433(VEHICLE_DIGITS), vol=22.62L, rate=88.42, amt=2000
  पेट्रोल row: BLANK (no rate) → ignore completely
  Total=Rs 2000, Product=DIESEL

Slip 9225: Customer=Pindi Babu, Nozzle=4, No token
  डीजल row: vivrn=N/A, vol=22.62L, rate=88.42, amt=2000
  पेट्रोल row: BLANK (no rate) → ignore completely
  Total=Rs 2000, Product=DIESEL
  Employee=Rajendra (written in हस्ताक्षर area)

Slip 9226: Customer=Gurpreet Panchvari, Nozzle=4, No token
  डीजल row: vivrn=N/A, vol=20.36L, rate=88.42, amt=1800
  पेट्रोल row: vivrn=605.01(VEHICLE_REF), NO rate written → ignore amounts
  Total=Rs 1800, Product=DIESEL
  Employee=Anees

Slip 9231: Customer=UP32-D-Gr-6674 (vehicle reg as name), Nozzle=4
  टोकन area: Munnelal written → goes to COMMENTS (not a number)
  डीजल row: vivrn=meter reading(METER_READING), vol=40L, rate=88.42
  पेट्रोल row: vol=60L, rate=higher petrol rate → confirm by rate
  Total=Rs 3536.80

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
PAYMENT RECEIPT TYPES (Non-fuel slips):
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

PAYTM/UPI RECEIPT:
  "Payment Successful" text + large bold amount
  Customer name handwritten in Hindi at TOP of receipt
  TYPE=DEBIT, PAYMENT_METHOD=PAYTM
  All fuel fields = 0

HPCL DRIVETRACK PRINTED RECEIPT:
  NAME ON CARD = customer name
  DATE/TIME, PRODUCT, AMOUNT, VOLUME fields printed
  TYPE=DEBIT, PAYMENT_METHOD=DRIVETRACK

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
OUTPUT FORMAT — one block per slip:
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

---SLIP---
SLIP_NO: [नं० stamped number]
DATE: [DD-MM-YYYY from दिनांक]
NOZZLE_NO: [circled number at top, N/A if not visible]
CUSTOMER_NAME: [श्री field in English, person/business/vehicle reg]
TOKEN_NO: [numeric token number only, N/A if none or name written]
COMMENTS: [any name/text written in token area that is not a number, N/A if none]
ROW1_VIVRN: [text in विवरण under first filled row, N/A if empty]
ROW1_VIVRN_TYPE: [VEHICLE_DIGITS/VEHICLE_REG/METER_READING/VEHICLE_REF/N/A]
ROW1_VOL: [मात्रा in litres as decimal e.g. 22.62, 0 if row blank]
ROW1_RATE_RU: [दर रु० value, 0 if row blank]
ROW1_RATE_PAI: [दर पै० value, 0 if row blank]
ROW1_AMT_RU: [मूल्य रु० value, 0 if row blank]
ROW1_AMT_PAI: [मूल्य पै० value, 0 if row blank]
ROW2_VIVRN: [text in विवरण under second filled row, N/A if empty or row blank]
ROW2_VIVRN_TYPE: [VEHICLE_DIGITS/VEHICLE_REG/METER_READING/VEHICLE_REF/N/A]
ROW2_VOL: [मात्रा for second row, 0 if row blank]
ROW2_RATE_RU: [दर रु० for second row, 0 if row blank]
ROW2_RATE_PAI: [दर पै० for second row, 0 if row blank]
ROW2_AMT_RU: [मूल्य रु० for second row, 0 if row blank]
ROW2_AMT_PAI: [मूल्य पै० for second row, 0 if row blank]
TOTAL_RU: [टोटल रु० value]
TOTAL_PAI: [टोटल पै० value]
EMPLOYEE_NAME: [हस्ताक्षर in English, N/A if not visible]
PAYMENT_METHOD: [CREDIT/CASH/PAYTM/UPI/CARD/DRIVETRACK]
TYPE: [CREDIT for fuel slips, DEBIT for payment receipts]
---END---

NOTE: Use ROW1/ROW2 instead of DIESEL/PETROL.
The actual commodity for each row will be determined from
the rate value after extraction.
Do NOT pre-label rows as diesel or petrol."""

        response = model.generate_content([
            prompt,
            {"mime_type": "image/jpeg", "data": image_data}
        ])
        logger.info(f"Gemini response:\n{response.text}")
        if not response.text or len(response.text.strip()) == 0:
            logger.error("Gemini returned empty response!")
            return None
        return response.text

    except Exception as e:
        logger.error(f"Gemini error: {e}")
        return None

# ─── Parse Gemini Response ────────────────────────────────────────────────────
def parse_slips(text: str) -> list:
    if not text:
        return []

    logger.info(f"Parsing response ({len(text)} chars)")

    # Primary markers
    blocks = re.findall(r'---SLIP---(.*?)---END---', text, re.DOTALL)
    if not blocks:
        blocks = re.findall(r'SLIP_START(.*?)SLIP_END', text, re.DOTALL)
    if not blocks:
        blocks = re.split(
            r'(?:Slip\s*\d+[:\.]|\*\*Slip\s*\d+\*\*)',
            text, flags=re.IGNORECASE
        )
        blocks = [b for b in blocks if any(
            f in b.upper() for f in
            ['CUSTOMER_NAME:', 'TOTAL_RU:', 'SLIP_NO:']
        )]
    if not blocks:
        if any(f in text.upper() for f in ['SLIP_NO:', 'CUSTOMER_NAME:']):
            blocks = [text]
        else:
            logger.error("No parseable blocks found")
            return []

    slips = []
    for block in blocks:
        r = {
            "slip_no":       "N/A",
            "date":          datetime.now().strftime('%d-%m-%Y'),
            "nozzle_no":     "N/A",
            "customer_name": "N/A",
            "token_no":      "N/A",
            "comments":      "N/A",
            # Row 1 (first fuel row with rate filled)
            "row1_vivrn":      "N/A",
            "row1_vivrn_type": "N/A",
            "row1_vol":        0.0,
            "row1_rate_ru":    0,
            "row1_rate_pai":   0,
            "row1_rate":       0.0,
            "row1_amt_ru":     0,
            "row1_amt_pai":    0,
            "row1_amount":     0.0,
            "row1_commodity":  "N/A",
            # Row 2 (second fuel row with rate filled)
            "row2_vivrn":      "N/A",
            "row2_vivrn_type": "N/A",
            "row2_vol":        0.0,
            "row2_rate_ru":    0,
            "row2_rate_pai":   0,
            "row2_rate":       0.0,
            "row2_amt_ru":     0,
            "row2_amt_pai":    0,
            "row2_amount":     0.0,
            "row2_commodity":  "N/A",
            # Summary
            "total_ru":        0,
            "total_pai":       0,
            "total_amount":    0.0,
            "employee_name":   "N/A",
            "payment_method":  "CREDIT",
            "type":            "CREDIT",
        }

        for line in block.strip().split('\n'):
            if ':' not in line:
                continue
            key, _, value = line.partition(':')
            key   = key.strip().upper().replace('*','').replace('-','').strip()
            value = value.strip()
            if not value or value.upper() in ('NONE', 'NULL', ''):
                continue

            if   key == 'SLIP_NO':
                r['slip_no']         = value
            elif key == 'DATE':
                r['date']            = normalize_date(value)
            elif key == 'NOZZLE_NO':
                r['nozzle_no']       = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'CUSTOMER_NAME':
                r['customer_name']   = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'TOKEN_NO':
                nums = re.findall(r'\d+', value)
                r['token_no']        = nums[0] if nums and value.upper() != 'N/A' else 'N/A'
            elif key == 'COMMENTS':
                r['comments']        = value if value.upper() != 'N/A' else 'N/A'
            # Row 1
            elif key == 'ROW1_VIVRN':
                r['row1_vivrn']      = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'ROW1_VIVRN_TYPE':
                r['row1_vivrn_type'] = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'ROW1_VOL':
                r['row1_vol']        = parse_indian_number(value)
            elif key == 'ROW1_RATE_RU':
                r['row1_rate_ru']    = parse_indian_number(value)
            elif key == 'ROW1_RATE_PAI':
                r['row1_rate_pai']   = parse_indian_number(value)
            elif key == 'ROW1_AMT_RU':
                r['row1_amt_ru']     = parse_indian_number(value)
            elif key == 'ROW1_AMT_PAI':
                r['row1_amt_pai']    = parse_indian_number(value)
            # Row 2
            elif key == 'ROW2_VIVRN':
                r['row2_vivrn']      = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'ROW2_VIVRN_TYPE':
                r['row2_vivrn_type'] = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'ROW2_VOL':
                r['row2_vol']        = parse_indian_number(value)
            elif key == 'ROW2_RATE_RU':
                r['row2_rate_ru']    = parse_indian_number(value)
            elif key == 'ROW2_RATE_PAI':
                r['row2_rate_pai']   = parse_indian_number(value)
            elif key == 'ROW2_AMT_RU':
                r['row2_amt_ru']     = parse_indian_number(value)
            elif key == 'ROW2_AMT_PAI':
                r['row2_amt_pai']    = parse_indian_number(value)
            # Total
            elif key == 'TOTAL_RU':
                r['total_ru']        = parse_indian_number(value)
            elif key == 'TOTAL_PAI':
                r['total_pai']       = parse_indian_number(value)
            elif key == 'EMPLOYEE_NAME':
                r['employee_name']   = value if value.upper() != 'N/A' else 'N/A'
            elif key == 'PAYMENT_METHOD':
                r['payment_method']  = value.upper()
            elif key == 'TYPE':
                r['type']            = 'CREDIT' if 'CREDIT' in value.upper() else 'DEBIT'

        # ── Compute rates from रु/पै ──────────────────────────────────────
        r['row1_rate']   = parse_ru_pai(r['row1_rate_ru'],  r['row1_rate_pai'])
        r['row1_amount'] = parse_ru_pai(r['row1_amt_ru'],   r['row1_amt_pai'])
        r['row2_rate']   = parse_ru_pai(r['row2_rate_ru'],  r['row2_rate_pai'])
        r['row2_amount'] = parse_ru_pai(r['row2_amt_ru'],   r['row2_amt_pai'])
        r['total_amount']= parse_ru_pai(r['total_ru'],      r['total_pai'])

        # ── Identify commodity from RATE ──────────────────────────────────
        r['row1_commodity'] = identify_commodity_by_rate(r['row1_rate'])
        r['row2_commodity'] = identify_commodity_by_rate(r['row2_rate'])

        # ── Auto-calculate missing amounts ────────────────────────────────
        if r['row1_amount'] == 0 and r['row1_vol'] > 0 and r['row1_rate'] > 0:
            r['row1_amount'] = round(r['row1_vol'] * r['row1_rate'], 2)
        if r['row2_amount'] == 0 and r['row2_vol'] > 0 and r['row2_rate'] > 0:
            r['row2_amount'] = round(r['row2_vol'] * r['row2_rate'], 2)
        if r['total_amount'] == 0:
            r['total_amount'] = round(r['row1_amount'] + r['row2_amount'], 2)

        # ── Map to diesel/petrol based on identified commodity ────────────
        r['diesel_vivrn']      = 'N/A'
        r['diesel_vivrn_type'] = 'N/A'
        r['diesel_vol']        = 0.0
        r['diesel_rate']       = 0.0
        r['diesel_amount']     = 0.0
        r['petrol_vivrn']      = 'N/A'
        r['petrol_vivrn_type'] = 'N/A'
        r['petrol_vol']        = 0.0
        r['petrol_rate']       = 0.0
        r['petrol_amount']     = 0.0

        for row_key in ['row1', 'row2']:
            commodity = r[f'{row_key}_commodity']
            vol       = r[f'{row_key}_vol']
            rate      = r[f'{row_key}_rate']
            amount    = r[f'{row_key}_amount']
            vivrn     = r[f'{row_key}_vivrn']
            vivrn_t   = r[f'{row_key}_vivrn_type']

            if commodity == 'DIESEL' and vol > 0:
                r['diesel_vivrn']      = vivrn
                r['diesel_vivrn_type'] = vivrn_t
                r['diesel_vol']        = vol
                r['diesel_rate']       = rate
                r['diesel_amount']     = amount
            elif commodity == 'PETROL' and vol > 0:
                r['petrol_vivrn']      = vivrn
                r['petrol_vivrn_type'] = vivrn_t
                r['petrol_vol']        = vol
                r['petrol_rate']       = rate
                r['petrol_amount']     = amount

        # ── Determine overall product ─────────────────────────────────────
        has_d = r['diesel_vol'] > 0
        has_p = r['petrol_vol'] > 0
        r['product'] = (
            'BOTH'   if has_d and has_p else
            'DIESEL' if has_d else
            'PETROL' if has_p else
            'N/A'
        )

        # ── Combined vehicle info for display ─────────────────────────────
        parts = []
        if r['diesel_vivrn'] != 'N/A':
            parts.append(
                f"D:{r['diesel_vivrn']}({r['diesel_vivrn_type']})"
            )
        if r['petrol_vivrn'] != 'N/A':
            parts.append(
                f"P:{r['petrol_vivrn']}({r['petrol_vivrn_type']})"
            )
        r['vehicle_info'] = ' | '.join(parts) if parts else 'N/A'

        # Accept if meaningful data found
        if (r['customer_name'] != 'N/A' or
                r['total_amount'] > 0 or
                r['slip_no'] != 'N/A'):
            slips.append(r)
            logger.info(f"Parsed slip {r['slip_no']}: "
                       f"D={r['diesel_vol']}L@{r['diesel_rate']} "
                       f"P={r['petrol_vol']}L@{r['petrol_rate']} "
                       f"Total={r['total_amount']}")

    logger.info(f"Total parsed: {len(slips)}")
    return slips
