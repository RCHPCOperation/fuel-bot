# config.py — Environment variables, Gemini setup, single instance lock
import os
import sys
import fcntl
import logging
import google.generativeai as genai

# ─── Single Instance Lock ──────────────────────────────────────────────────
try:
    lock_file = open('/tmp/fuel_bot.lock', 'w')
    fcntl.flock(lock_file, fcntl.LOCK_EX | fcntl.LOCK_NB)
except IOError:
    print("Another instance is already running. Exiting.")
    sys.exit(0)

# ─── Logging ──────────────────────────────────────────────────────────────
logging.basicConfig(
    format='%(asctime)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# ─── Environment Variables ─────────────────────────────────────────────────
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")
GEMINI_API_KEY     = os.environ.get("GEMINI_API_KEY", "")
GROUP_CHAT_ID      = os.environ.get("GROUP_CHAT_ID", None)

if not TELEGRAM_BOT_TOKEN:
    logger.error("TELEGRAM_BOT_TOKEN is missing!")
    sys.exit(1)
if not GEMINI_API_KEY:
    logger.error("GEMINI_API_KEY is missing!")
    sys.exit(1)

# ─── Gemini Setup ─────────────────────────────────────────────────────────
genai.configure(api_key=GEMINI_API_KEY)

def get_model():
    try:
        available = [
            m.name for m in genai.list_models()
            if 'generateContent' in m.supported_generation_methods
        ]
        logger.info(f"Available Gemini models: {available}")
        preferred = [
            'gemini-2.5-flash',
            'gemini-1.5-flash',
            'gemini-1.0-pro-vision',
        ]
        for pref in preferred:
            for av in available:
                if pref in av:
                    logger.info(f"Selected model: {av}")
                    return genai.GenerativeModel(av)
        if available:
            return genai.GenerativeModel(available[0])
    except Exception as e:
        logger.error(f"Model listing error: {e}")
    return genai.GenerativeModel('gemini-1.5-flash')

model = get_model()
