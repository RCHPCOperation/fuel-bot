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

# ─── Date Normalizer ──────────────────────────────────────────────────────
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
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str.strip(), fmt).strftime('%d-%m-%Y')
        except ValueError:
            continue
    match = re.search(r'(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})', date_str)
    if match:
        return normalize_date(match.group(1))
    return date_str

# ─── Gemini Image Reader ──────────────────────────────────────────────────
async def read_slips_from_image(image_bytes: bytes):
    """Send image to Gemini and return raw text response."""
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert('RGB')
        if img.width < 1200:
            ratio = 1200 / img.width
            img = img.resize((1200, int(img.height * ratio)), Image.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, format='JPEG', quality=95)
        image_data = base64.standard_b64encode(buf.getvalue()).decode('utf-8')
        today = datetime.now().strftime('%d-%m-%Y')

        # ⭐ EDIT THIS PROMPT to improve reading accuracy
        prompt = f"""You are reading fuel station slips from India. Today is {today}.

This image may have ONE or MORE slips. Read ALL of them carefully.

SLIP TYPES:
- Handwritten HP slip (Hindi): नं=slip no, दिनांक=date, श्री=name, टोटल=total
- Paytm receipt: "Payment Successful", large amount, name handwritten in Hindi at top
- HPCL DriveTrack: printed, has DATE/TIME, NAME ON CARD, PRODUCT, AMOUNT, VOLUME

For EACH slip output one block using exactly this format:
---SLIP---
NAME: [English name, transliterate Hindi, remove address/s.o/w.o]
SLIP_NO: [slip/token/batch number, N/A if not found]
AMOUNT: [number only, no Rs or comma]
VOLUME: [litres number only, N/A for Paytm]
DATE: [DD-MM-YYYY]
TYPE: [CREDIT for fuel slips, DEBIT for Paytm/payment]
PRODUCT: [PETROL or DIESEL or BOTH or N/A]
ISLAND: [1/2/3/4 if visible, else N/A]
EMPLOYEE: [employee name if visible, else N/A]
---END---

RULES:
- Paytm: TYPE=DEBIT, VOLUME=N/A, PRODUCT=N/A, name from handwriting at top
- DriveTrack: TYPE=DEBIT, name from NAME ON CARD field
- Handwritten fuel slips: TYPE=CREDIT
- Date 17.3.26 = 17-03-2026
- Output one block per slip, do not skip any slip"""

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

# ─── Parse Gemini Response ────────────────────────────────────────────────
def parse_slips(text: str) -> list:
    """Parse Gemini response into list of slip dicts."""
    if not text:
        return []

    logger.info(f"Parsing Gemini response ({len(text)} chars)")
    blocks = re.findall(r'---SLIP---(.*?)---END---', text, re.DOTALL)

    # Fallback parsers
    if not blocks:
        blocks = re.findall(r'SLIP_START(.*?)SLIP_END', text, re.DOTALL)
    if not blocks:
        blocks = re.split(
            r'(?:Slip\s*\d+[:\.]|\*\*Slip\s*\d+\*\*)',
            text, flags=re.IGNORECASE
        )
        blocks = [b for b in blocks if any(
            f in b.upper() for f in ['NAME:', 'AMOUNT:', 'TYPE:']
        )]
    if not blocks:
        if any(f in text.upper() for f in ['NAME:', 'AMOUNT:', 'TYPE:']):
            blocks = [text]
        else:
            logger.error("No parseable blocks found")
            return []

    slips = []
    for block in blocks:
        result = {
            "name":     "N/A",
            "slip_no":  "N/A",
            "amount":   "N/A",
            "volume":   "N/A",
            "date":     datetime.now().strftime('%d-%m-%Y'),
            "type":     "CREDIT",
            "product":  "PETROL",
            "island":   "N/A",
            "employee": "N/A",
        }
        for line in block.strip().split('\n'):
            if ':' not in line:
                continue
            key, _, value = line.partition(':')
            key   = key.strip().upper().replace('*','').replace('-','').strip()
            value = value.strip()
            if not value or value.upper() in ('NONE', 'NULL', ''):
                continue
            if   key == 'NAME':
                result['name']    = value if value.upper() != 'N/A' else 'N/A'
            elif key in ('SLIP_NO', 'SLIP NO', 'SLIPNO'):
                result['slip_no'] = value
            elif key == 'AMOUNT':
                nums = re.findall(r'[\d.]+', value.replace(',', ''))
                result['amount'] = float(nums[0]) if nums else 'N/A'
            elif key == 'VOLUME':
                if value.upper() == 'N/A':
                    result['volume'] = 'N/A'
                else:
                    nums = re.findall(r'[\d.]+', value)
                    result['volume'] = float(nums[0]) if nums else 'N/A'
            elif key == 'DATE':
                result['date'] = normalize_date(value)
            elif key == 'TYPE':
                result['type'] = 'CREDIT' if 'CREDIT' in value.upper() else 'DEBIT'
            elif key == 'PRODUCT':
                v = value.upper()
                result['product'] = (
                    'BOTH'   if 'BOTH'   in v else
                    'DIESEL' if 'DIESEL' in v else
                    'N/A'    if 'N/A'    in v else
                    'PETROL'
                )
            elif key == 'ISLAND':
                nums = re.findall(r'\d+', value)
                result['island'] = nums[0] if nums else 'N/A'
            elif key == 'EMPLOYEE':
                result['employee'] = value if value.upper() != 'N/A' else 'N/A'

        if result['name'] != 'N/A' or result['amount'] != 'N/A':
            slips.append(result)
            logger.info(f"Parsed: {result}")

    logger.info(f"Total slips parsed: {len(slips)}")
    return slips
