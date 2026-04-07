import os
import asyncio
import sys

if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    try:
        import codecs
        sys.stdout = codecs.getwriter('utf-8')(sys.stdout.buffer, 'strict')
        sys.stderr = codecs.getwriter('utf-8')(sys.stderr.buffer, 'strict')
    except AttributeError:
        pass

import win32com.client
import pythoncom
import fitz
from PIL import Image, ImageDraw, ImageFont

from config import Config
from bot import TranslationBot

import logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('bot.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


async def main():
    try:
        for folder in [Config.UPLOAD_FOLDER, Config.OUTPUT_FOLDER, Config.TEMP_FOLDER, Config.AUTOSAVE_FOLDER]:
            os.makedirs(folder, exist_ok=True)
        
        print("🤖 Telegram бот-переводчик документов v12 (с превью)")
        print("=" * 60)
        
        bot = TranslationBot()
        await bot.run()
        
    except ImportError as e:
        print("❌ Не установлены библиотеки:")
        print("pip install aiogram python-docx requests pillow pywin32 pymupdf")
        input("\nНажмите Enter для выхода...")
    except Exception as e:
        logger.critical(f"Критическая ошибка: {e}", exc_info=True)
        print(f"❌ Критическая ошибка: {e}")
        input("\nНажмите Enter для выхода...")


if __name__ == "__main__":
    asyncio.run(main())
