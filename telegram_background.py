"""Run the configured bot without a console and keep a bounded diagnostic log."""
import logging
from logging.handlers import RotatingFileHandler
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
folder = ROOT / 'telegram_data'
folder.mkdir(parents=True, exist_ok=True)
log = logging.getLogger('ProcureAI')
log.setLevel(logging.INFO)
handler = RotatingFileHandler(folder / 'background.log', maxBytes=1024 * 1024, backupCount=2, encoding='utf-8')
handler.setFormatter(logging.Formatter('%(asctime)s %(message)s'))
log.addHandler(handler)


class LogStream:
    def write(self, text):
        if text.strip():
            log.info(text.strip())

    def flush(self):
        pass


if __name__ == '__main__':
    sys.stdout = sys.stderr = LogStream()
    if not (folder / 'config.json').is_file():
        log.info('Bot not configured. Use Start-TelegramBot.cmd first.')
        raise SystemExit(1)
    import telegram_bot
    while True:
        try:
            telegram_bot.main()
            break  # Another bot instance is already running.
        except KeyboardInterrupt:
            break
        except Exception:
            # Exceptions can contain API URLs with tokens. Never log their text.
            log.info('Bot startup/connection failed; retrying in 30 seconds.')
            time.sleep(30)
