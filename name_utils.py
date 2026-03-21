# name_utils.py — Name normalization, fuzzy matching, Hindi transliteration
import re
import logging
from rapidfuzz import fuzz, process
from data_store import load_name_mappings, save_name_mappings

logger = logging.getLogger(__name__)

HINDI_TO_ROMAN = {
    'अ': 'a',   'आ': 'aa',  'इ': 'i',   'ई': 'ee',  'उ': 'u',   'ऊ': 'oo',
    'ए': 'e',   'ऐ': 'ai',  'ओ': 'o',   'औ': 'au',
    'क': 'k',   'ख': 'kh',  'ग': 'g',   'घ': 'gh',
    'च': 'ch',  'छ': 'chh', 'ज': 'j',   'झ': 'jh',
    'ट': 't',   'ठ': 'th',  'ड': 'd',   'ढ': 'dh',  'ण': 'n',
    'त': 't',   'थ': 'th',  'द': 'd',   'ध': 'dh',  'न': 'n',
    'प': 'p',   'फ': 'ph',  'ब': 'b',   'भ': 'bh',  'म': 'm',
    'य': 'y',   'र': 'r',   'ल': 'l',   'व': 'v',   'श': 'sh',
    'ष': 'sh',  'स': 's',   'ह': 'h',
    'क्ष': 'ksh', 'त्र': 'tr', 'ज्ञ': 'gya',
    'ा': 'a',   'ि': 'i',   'ी': 'ee',  'ु': 'u',   'ू': 'oo',
    'े': 'e',   'ै': 'ai',  'ो': 'o',   'ौ': 'au',
    'ं': 'n',   'ः': 'h',   '्': '',    'ँ': 'n',   'ृ': 'ri',
    '०': '0',   '१': '1',   '२': '2',   '३': '3',   '४': '4',
    '५': '5',   '६': '6',   '७': '7',   '८': '8',   '९': '9',
}

NOISE_WORDS = [
    'village', 'gram', 'nagar', 'mohalla', 'ward', 'gali', 'road',
    'near', 'wala', 'wali', 'वाला', 'वाली', 'गाँव', 'ग्राम', 'नगर',
    'मोहल्ला', 'रोड', 'गली', 'निवासी', 'पुत्र',
    's/o', 'w/o', 'r/o', 'son', 'wife', 'husband',
]

def transliterate_hindi(name: str) -> str:
    result = name
    for hindi, roman in HINDI_TO_ROMAN.items():
        result = result.replace(hindi, roman)
    return result.strip()

def normalize_name(raw_name: str, mappings: dict) -> str:
    if not raw_name or raw_name.strip().lower() in ('none', 'unknown', 'n/a', ''):
        return "N/A"

    raw_name = raw_name.strip()

    # Remove noise words
    clean = raw_name
    for word in NOISE_WORDS:
        clean = re.sub(
            r'\b' + re.escape(word) + r'\b',
            '', clean, flags=re.IGNORECASE
        ).strip()
    clean = ' '.join(clean.split())

    # Transliterate Hindi → English
    is_hindi = any('\u0900' <= c <= '\u097F' for c in clean)
    if is_hindi:
        clean = transliterate_hindi(clean)

    clean = clean.title().strip()
    if not clean:
        return "N/A"

    logger.info(f"Normalizing: '{raw_name}' → '{clean}'")

    # Exact match
    if clean in mappings:
        return mappings[clean]

    # Case-insensitive exact match
    for existing in mappings:
        if existing.lower() == clean.lower():
            mappings[clean] = mappings[existing]
            save_name_mappings(mappings)
            return mappings[existing]

    # Fuzzy match
    canonical = list(set(mappings.values()))
    if canonical:
        m1 = process.extractOne(clean, canonical, scorer=fuzz.token_sort_ratio)
        m2 = process.extractOne(clean, canonical, scorer=fuzz.partial_ratio)
        best, score = None, 0
        if m1 and m1[1] > score: best, score = m1[0], m1[1]
        if m2 and m2[1] > score: best, score = m2[0], m2[1]
        if best and score >= 75:
            logger.info(f"Fuzzy matched '{clean}' → '{best}' ({score}%)")
            mappings[raw_name] = best
            mappings[clean]    = best
            save_name_mappings(mappings)
            return best

    # New name
    mappings[clean] = clean
    save_name_mappings(mappings)
    logger.info(f"New name: '{clean}'")
    return clean
