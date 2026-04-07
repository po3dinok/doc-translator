import os
import asyncio
import logging

from aiogram import Bot
from aiogram.types import FSInputFile

from config import Config

logger = logging.getLogger(__name__)


class FileSender:
    @staticmethod
    async def send_file_with_retry(bot: Bot, chat_id: int, file_path: str, caption: str = "", 
                                   max_retries: int = Config.FILE_MAX_RETRIES) -> bool:
        if not os.path.exists(file_path):
            logger.error(f"Файл не найден: {file_path}")
            return False
        
        for attempt in range(1, max_retries + 1):
            try:
                logger.info(f"Попытка {attempt}/{max_retries} отправки файла {file_path}")
                file = FSInputFile(file_path)
                
                await asyncio.wait_for(
                    bot.send_document(
                        chat_id=chat_id,
                        document=file,
                        caption=caption
                    ),
                    timeout=Config.FILE_TIMEOUT
                )
                
                logger.info(f"Файл успешно отправлен с попытки {attempt}")
                return True
                
            except asyncio.TimeoutError:
                logger.warning(f"Таймаут при отправке файла (попытка {attempt}/{max_retries})")
                if attempt < max_retries:
                    await asyncio.sleep(Config.FILE_RETRY_DELAY)
            except Exception as e:
                logger.error(f"Ошибка при отправке файла (попытка {attempt}/{max_retries}): {e}")
                if attempt < max_retries:
                    await asyncio.sleep(Config.FILE_RETRY_DELAY)
        
        logger.error(f"Не удалось отправить файл после {max_retries} попыток: {file_path}")
        return False
