# data_store.py — Load/save JSON data, filter by date
import json
import os
from datetime import datetime

DATA_FILE         = "/tmp/slips_data.json"
NAME_MAPPING_FILE = "/tmp/name_mappings.json"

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
    """Return slips whose timestamp falls between from_date and to_date."""
    filtered = []
    for e in data:
        try:
            ts = datetime.fromisoformat(e.get('timestamp', ''))
            if from_date <= ts <= to_date:
                filtered.append(e)
        except Exception:
            continue
    return filtered
