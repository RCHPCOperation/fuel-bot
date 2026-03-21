# main.py — Bot startup, scheduler, polling
# This file never needs to change
import asyncio
import logging
from telegram.ext import Application, MessageHandler, filters
from apscheduler.schedulers.asyncio import AsyncIOScheduler

from config import TELEGRAM_BOT_TOKEN, GROUP_CHAT_ID
from bot_handlers import handle_photo, handle_text, daily_auto_report

from telegram.ext import MessageHandler, filters
from name_learner import handle_mapping_excel

logger = logging.getLogger(__name__)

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
    app.add_handler(MessageHandler(filters.TEXT,  handle_text))
    app.add_handler(MessageHandler(
        filters.Document.MimeType(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        handle_mapping_excel
    ))

    scheduler = AsyncIOScheduler()
    if GROUP_CHAT_ID:
        scheduler.add_job(
            daily_auto_report, 'cron',
            hour=18, minute=0,
            args=[app.bot, int(GROUP_CHAT_ID)]
        )
    scheduler.start()

    async def run():
        async with app:
            await app.bot.delete_webhook(drop_pending_updates=True)
            await app.start()
            await app.updater.start_polling(
                drop_pending_updates=True,
                allowed_updates=["message"]
            )
            await asyncio.Event().wait()

    asyncio.run(run())

if __name__ == '__main__':
    main()
