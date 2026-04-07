import logging
import os
import sys
import time
import asyncio
import threading
import queue
import html
import shutil
import random
from datetime import timedelta
from typing import Dict, Optional, List

if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    try:
        import codecs
        sys.stdout = codecs.getwriter('utf-8')(sys.stdout.buffer, 'strict')
        sys.stderr = codecs.getwriter('utf-8')(sys.stderr.buffer, 'strict')
    except AttributeError:
        pass

from aiogram import Bot, Dispatcher, types, F
from aiogram.types import Message, CallbackQuery, FSInputFile, ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup, InlineKeyboardButton
from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.client.default import DefaultBotProperties
import requests

from config import Config
from models import UserData, TranslationStates
from keyboards import Keyboards
from services.file_sender import FileSender
from services.document_processor import DocumentProcessor

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('bot.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class TranslationBot:
    def __init__(self):
        default = DefaultBotProperties(parse_mode='HTML')
        self.bot = Bot(token=Config.BOT_TOKEN, default=default)
        self.storage = MemoryStorage()
        self.dp = Dispatcher(storage=self.storage)
        
        self.users_data: Dict[int, UserData] = {}
        self.processors: Dict[int, DocumentProcessor] = {}
        self.available_models: List[str] = []
        
        self.register_handlers()
    
    def get_user_data(self, user_id: int) -> UserData:
        if user_id not in self.users_data:
            self.users_data[user_id] = UserData(user_id)
        return self.users_data[user_id]
    
    def cleanup_user_data(self, user_id: int):
        if user_id in self.users_data:
            user_data = self.users_data[user_id]
            
            if user_id in self.processors:
                self.processors[user_id].is_running = False
                del self.processors[user_id]
            
            saved_settings = user_data.settings.copy()
            
            user_data.current_file = None
            user_data.original_file = None
            user_data.translated_file = None
            user_data.corrected_file = None
            
            user_data.progress = {
                'current_block': 0,
                'total_blocks': 0,
                'is_processing': False,
                'is_paused': False,
                'start_time': None,
                'translated_blocks': 0,
                'corrected_blocks': 0,
                'last_progress_message_id': None,
                'last_menu_message_id': user_data.progress.get('last_menu_message_id'),
                'last_autosave_block': 0,
                'autosave_count': 0,
                'last_block_data': None,
            }
            
            user_data.text_blocks = []
            user_data.context_history = []
            user_data.translation_cache.clear()
            user_data.correction_cache.clear()
            
            while not user_data.message_queue.empty():
                try:
                    user_data.message_queue.get_nowait()
                    user_data.message_queue.task_done()
                except queue.Empty:
                    break
            
            user_data.performance_stats = {
                'total_chars_processed': 0,
                'total_translation_time': 0.0,
                'total_correction_time': 0.0,
                'avg_time_per_char': 0.0,
                'translation_speed': 0.0,
                'correction_speed': 0.0,
                'last_block_time': 0.0,
                'remaining_chars': 0,
                'estimated_remaining_time': 0.0,
                'performance_history': [],
            }
            
            user_data.settings = saved_settings
            
            logger.info(f"Память пользователя {user_id} очищена")
    
    def reset_processing_data(self, user_id: int):
        if user_id in self.users_data:
            user_data = self.users_data[user_id]
            
            if user_id in self.processors:
                self.processors[user_id].is_running = False
                del self.processors[user_id]
            
            saved_settings = user_data.settings.copy()
            saved_current_file = user_data.current_file
            saved_original_file = user_data.original_file
            
            user_data.progress = {
                'current_block': 0,
                'total_blocks': 0,
                'is_processing': False,
                'is_paused': False,
                'start_time': None,
                'translated_blocks': 0,
                'corrected_blocks': 0,
                'last_progress_message_id': None,
                'last_menu_message_id': user_data.progress.get('last_menu_message_id'),
                'last_autosave_block': 0,
                'autosave_count': 0,
                'last_block_data': None,
            }
            
            user_data.text_blocks = []
            user_data.context_history = []
            user_data.translation_cache.clear()
            user_data.correction_cache.clear()
            
            while not user_data.message_queue.empty():
                try:
                    user_data.message_queue.get_nowait()
                    user_data.message_queue.task_done()
                except queue.Empty:
                    break
            
            user_data.performance_stats = {
                'total_chars_processed': 0,
                'total_translation_time': 0.0,
                'total_correction_time': 0.0,
                'avg_time_per_char': 0.0,
                'translation_speed': 0.0,
                'correction_speed': 0.0,
                'last_block_time': 0.0,
                'remaining_chars': 0,
                'estimated_remaining_time': 0.0,
                'performance_history': [],
            }
            
            user_data.settings = saved_settings
            user_data.current_file = saved_current_file
            user_data.original_file = saved_original_file
            
            logger.info(f"Данные обработки пользователя {user_id} сброшены")
    
    def count_characters(self, file_path: str) -> int:
        try:
            from docx import Document
            doc = Document(file_path)
            total_chars = 0
            
            for para in doc.paragraphs:
                total_chars += len(para.text)
            
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            total_chars += len(para.text)
            
            return total_chars
        except Exception as e:
            logger.error(f"Ошибка подсчета символов: {e}")
            return 0
    
    def get_page_count(self, file_path: str) -> int:
        word = None
        try:
            import pythoncom
            import win32com.client
            
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = False
            
            doc = word.Documents.Open(os.path.abspath(file_path))
            page_count = doc.ComputeStatistics(2)
            doc.Close(False)
            word.Quit()
            word = None
            pythoncom.CoUninitialize()
            
            if page_count < 1:
                page_count = 1
            return page_count
            
        except Exception as e:
            logger.warning(f"Ошибка подсчета страниц: {e}")
            if word:
                try:
                    word.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()
            
            try:
                from docx import Document
                doc = Document(file_path)
                items = len(doc.paragraphs) + len(doc.tables)
                return max(1, (items + 25) // 26)
            except:
                return 1
    
    def format_last_block(self, block_data: Dict) -> str:
        if not block_data:
            return ""
        
        text = f"📋 Блок {block_data['block_number']}/{block_data['total_blocks']}\n"
        
        if 'is_corrected' in block_data and block_data['is_corrected']:
            text += "🔧 Текст был исправлен перед переводом\n\n"
        
        text += "📄 Оригинальный текст:\n"
        text += f"<pre>{html.escape(block_data.get('original_text', ''))}</pre>\n\n"
        
        text += "🌐 Перевод:\n"
        text += f"<pre>{html.escape(block_data.get('translated_text', ''))}</pre>\n\n"
        
        return text
    
    def create_progress_message(self, current: int, total: int, user_data: UserData) -> str:
        if total == 0:
            return "⏳ Подготовка..."
        
        percent = (current / total) * 100
        filled = int(percent // 5)
        empty = 20 - filled
        progress_bar = "█" * filled + "░" * empty
        
        elapsed = time.time() - user_data.progress['start_time']
        elapsed_str = str(timedelta(seconds=int(elapsed)))[:7]
        
        stats = user_data.performance_stats
        
        if stats['estimated_remaining_time'] > 0:
            remaining_str = str(timedelta(seconds=int(stats['estimated_remaining_time'])))[:7]
        else:
            if current > 0 and elapsed > 0:
                avg_time = elapsed / current
                remaining = total - current
                remaining_time = avg_time * remaining
                remaining_str = str(timedelta(seconds=int(remaining_time)))[:7]
            else:
                remaining_str = "расчет..."
        
        message = f"🔄 Перевод... {percent:.1f}%\n"
        message += f"{progress_bar}\n"
        message += f"Блоков: {current}/{total}\n"
        message += f"⏱️ Затрачено: {elapsed_str}\n"
        message += f"⏳ Осталось: ~{remaining_str}\n"
        
        if stats['total_chars_processed'] > 0:
            message += f"📈 Среднее: {stats['avg_time_per_char']*1000:.1f} мс/символ\n"
            
            if user_data.settings['auto_correction'] and stats['total_correction_time'] > 0:
                message += f"⚡ Исправление: {stats['correction_speed']:.1f} сим/сек\n"
            
            message += f"⚡ Скорость: {stats['translation_speed']:.1f} сим/сек\n"
        
        if user_data.progress.get('last_block_data'):
            block_info = self.format_last_block(user_data.progress['last_block_data'])
            if len(message + block_info) <= 4096:
                message += "\n" + block_info
            else:
                message += "\n📝 Текст предыдущего блока слишком длинный для отображения\n"
        
        return message
    
    def create_textboxes_progress_message(self, current: int, total: int, user_data: UserData, 
                                          is_start: bool = False, is_done: bool = False) -> str:
        elapsed = time.time() - user_data.progress['start_time']
        elapsed_str = str(timedelta(seconds=int(elapsed)))[:7]
        
        if is_start:
            message = f"📦 Перевод textboxes...\n"
            message += f"⏳ Подготовка...\n"
            message += f"⏱️ Затрачено: {elapsed_str}"
            return message
        
        if total == 0:
            message = f"📦 Перевод textboxes...\n"
            message += f"✅ Нет textboxes для перевода\n"
            message += f"⏱️ Затрачено: {elapsed_str}"
            return message
        
        percent = (current / total) * 100
        filled = int(percent // 5)
        empty = 20 - filled
        progress_bar = "█" * filled + "░" * empty
        
        message = f"📦 Перевод textboxes... {percent:.1f}%\n"
        message += f"{progress_bar}\n"
        message += f"textboxes: {current}/{total}\n"
        
        if is_done:
            message += f"✅ Перевод textboxes завершен\n"
        
        message += f"⏱️ Затрачено: {elapsed_str}"
        
        return message
    
    async def edit_or_send_message(self, message: Message, text: str, reply_markup=None, 
                                   parse_mode='HTML', user_data: UserData = None):
        try:
            if isinstance(message, CallbackQuery):
                await message.message.edit_text(text, reply_markup=reply_markup, parse_mode=parse_mode)
                return message.message
            
            elif user_data and user_data.progress.get('last_menu_message_id'):
                try:
                    msg = await self.bot.edit_message_text(
                        chat_id=message.chat.id,
                        message_id=user_data.progress['last_menu_message_id'],
                        text=text,
                        reply_markup=reply_markup,
                        parse_mode=parse_mode
                    )
                    return msg
                except Exception:
                    msg = await message.answer(text, reply_markup=reply_markup, parse_mode=parse_mode)
                    user_data.progress['last_menu_message_id'] = msg.message_id
                    return msg
            
            else:
                msg = await message.answer(text, reply_markup=reply_markup, parse_mode=parse_mode)
                if user_data:
                    user_data.progress['last_menu_message_id'] = msg.message_id
                return msg
                
        except Exception as e:
            logger.error(f"Ошибка при редактировании/отправке сообщения: {e}")
            msg = await message.answer(text, reply_markup=reply_markup, parse_mode=parse_mode)
            if user_data:
                user_data.progress['last_menu_message_id'] = msg.message_id
            return msg
    
    def register_handlers(self):
        
        @self.dp.message(Command("start"))
        async def cmd_start(message: Message, state: FSMContext):
            user_data = self.get_user_data(message.from_user.id)
            
            welcome_text = "👋 Отправьте .docx файл для перевода"
            
            msg = await message.answer(welcome_text, reply_markup=Keyboards.get_main_menu())
            user_data.progress['last_menu_message_id'] = msg.message_id
            await state.set_state(TranslationStates.waiting_for_file)
        
        @self.dp.message(Command("cancel"))
        async def cmd_cancel(message: Message):
            user_id = message.from_user.id
            user_data = self.get_user_data(user_id)
            
            self.cleanup_user_data(user_id)
            
            await self.edit_or_send_message(message, "❌ Отменено. Память очищена.", 
                                          reply_markup=Keyboards.get_main_menu(), 
                                          user_data=user_data)
        
        @self.dp.message(F.text == "❌ Отмена")
        async def cmd_cancel_text(message: Message):
            user_id = message.from_user.id
            user_data = self.get_user_data(user_id)
            
            self.cleanup_user_data(user_id)
            
            await self.edit_or_send_message(message, "❌ Отменено. Память очищена.", 
                                          reply_markup=Keyboards.get_main_menu(), 
                                          user_data=user_data)
        
        @self.dp.message(F.document)
        async def handle_document(message: Message, state: FSMContext):
            user_id = message.from_user.id
            user_data = self.get_user_data(user_id)
            
            if user_data.progress['is_processing']:
                await message.answer("⏳ Дождитесь завершения")
                return
            
            document = message.document
            
            if not document.file_name or not document.file_name.endswith('.docx'):
                await message.answer("❌ Только .docx файлы")
                return
            
            if document.file_size and document.file_size > Config.MAX_FILE_SIZE:
                await message.answer(f"❌ Файл слишком большой. Максимум: {Config.MAX_FILE_SIZE // 1024 // 1024}MB")
                return
            
            await message.answer("📥 Загрузка...")
            
            os.makedirs(Config.UPLOAD_FOLDER, exist_ok=True)
            os.makedirs(Config.OUTPUT_FOLDER, exist_ok=True)
            os.makedirs(Config.TEMP_FOLDER, exist_ok=True)
            os.makedirs(Config.AUTOSAVE_FOLDER, exist_ok=True)
            
            file_path = os.path.join(Config.UPLOAD_FOLDER, f"{user_id}_{int(time.time())}_{document.file_name}")
            
            try:
                file = await self.bot.get_file(document.file_id)
                
                file_url = f"https://api.telegram.org/file/bot{Config.BOT_TOKEN}/{file.file_path}"
                
                response = requests.get(file_url, stream=True, timeout=Config.FILE_TIMEOUT)
                response.raise_for_status()
                
                total_size = int(response.headers.get('content-length', 0))
                downloaded = 0
                last_update = 0
                
                progress_msg = await message.answer("📥 Загрузка: 0%")
                
                with open(file_path, 'wb') as f:
                    for chunk in response.iter_content(chunk_size=8192):
                        if chunk:
                            f.write(chunk)
                            downloaded += len(chunk)
                            
                            if total_size > 0:
                                percent = int((downloaded / total_size) * 100)
                                if percent - last_update >= 10:
                                    last_update = percent
                                    filled = percent // 5
                                    bar = "█" * filled + "░" * (20 - filled)
                                    await progress_msg.edit_text(f"📥 Загрузка: {percent}%\n{bar}")
                
                user_data.current_file = file_path
                user_data.original_file = file_path
                
                char_count = self.count_characters(file_path)
                
                await message.answer(
                    f"✅ Файл загружен\n📊 Символов: {char_count}\n\n"
                    "⚙️ Настройки | 📄 Имя | 🚀 Начать | 🖼️ Превью",
                    reply_markup=Keyboards.get_file_uploaded_menu()
                )
                
            except Exception as e:
                logger.error(f"Ошибка загрузки файла: {e}")
                await message.answer("❌ Ошибка загрузки файла")
                if os.path.exists(file_path):
                    try:
                        os.remove(file_path)
                    except:
                        pass
        
        @self.dp.message(F.text)
        async def handle_text(message: Message, state: FSMContext):
            text = message.text
            user_id = message.from_user.id
            user_data = self.get_user_data(user_id)
            
            current_state = await state.get_state()
            
            if current_state == TranslationStates.waiting_for_context_size.state:
                try:
                    value = float(message.text)
                    if 100 <= value <= 5000:
                        user_data.settings['context_size'] = value
                        await state.clear()
                        await self.show_settings(message, user_data)
                    else:
                        await message.answer("❌ Должно быть от 100 до 5000")
                except ValueError:
                    await message.answer("❌ Введите число")
            elif current_state == TranslationStates.waiting_for_temperature.state:
                try:
                    value = float(message.text)
                    if 0.1 <= value <= 1.0:
                        user_data.settings['temperature'] = value
                        await state.clear()
                        await self.show_settings(message, user_data)
                    else:
                        await message.answer("❌ Должно быть от 0.1 до 1.0")
                except ValueError:
                    await message.answer("❌ Введите число")
            elif current_state == TranslationStates.waiting_for_top_p.state:
                try:
                    value = float(message.text)
                    if 0.1 <= value <= 1.0:
                        user_data.settings['top_p'] = value
                        await state.clear()
                        await self.show_settings(message, user_data)
                    else:
                        await message.answer("❌ Должно быть от 0.1 до 1.0")
                except ValueError:
                    await message.answer("❌ Введите число")
            elif current_state == TranslationStates.waiting_for_autosave_interval.state:
                try:
                    value = float(message.text)
                    if 1 <= value <= 1000:
                        user_data.settings['autosave_interval'] = value
                        await state.clear()
                        await self.show_settings(message, user_data)
                    else:
                        await message.answer("❌ Должно быть от 1 до 1000")
                except ValueError:
                    await message.answer("❌ Введите число")
            elif current_state == TranslationStates.waiting_for_output_filename.state:
                filename = message.text.strip()
                if filename:
                    if not filename.endswith('.docx'):
                        filename += '.docx'
                    user_data.output_filename = filename
                    await state.clear()
                    await message.answer(f"✅ Имя файла: {filename}")
                    await self.show_settings(message, user_data)
                else:
                    await message.answer("❌ Введите имя файла")
            elif current_state == TranslationStates.waiting_for_translation_prompt.state:
                user_data.settings['translation_prompt'] = text
                await state.clear()
                await message.answer("✅ Промпт для перевода сохранен!")
                await self.show_settings(message, user_data)
            elif current_state == TranslationStates.waiting_for_correction_prompt.state:
                user_data.settings['correction_prompt'] = text
                await state.clear()
                await message.answer("✅ Промпт для исправления сохранен!")
                await self.show_settings(message, user_data)
            elif current_state == TranslationStates.waiting_for_preview_page.state:
                try:
                    page_num = int(text.strip())
                    if page_num < 1:
                        await message.answer("❌ Номер страницы должен быть ≥ 1")
                        return
                    if page_num > user_data.total_pages:
                        await message.answer(f"❌ В документе всего {user_data.total_pages} страниц")
                        return
                    await state.clear()
                    await self.process_preview(message, user_data, page_num)
                except ValueError:
                    await message.answer("❌ Введите номер страницы (число)")
            else:
                if text == "⚙️ Настройки":
                    await self.show_settings(message, user_data)
                elif text == "📄 Имя файла":
                    await message.answer("📄 Введите имя выходного файла (без расширения):")
                    await state.set_state(TranslationStates.waiting_for_output_filename)
                elif text == "⏸️ Пауза":
                    if user_data.progress['is_processing']:
                        user_data.progress['is_paused'] = True
                        await message.answer("⏸️ Пауза")
                elif text == "✅ Завершить":
                    if user_data.progress['is_processing']:
                        if user_id in self.processors:
                            self.processors[user_id].is_running = False
                        await message.answer("✅ Завершение...")
                elif text == "🚀 Начать":
                    if not user_data.current_file:
                        await message.answer("❌ Сначала загрузите файл")
                    elif not user_data.settings['model']:
                        await message.answer("❌ Выберите модель в настройках")
                    else:
                        await self.start_translation(message, user_data)
                elif text == "🖼️ Превью":
                    if not user_data.current_file:
                        await message.answer("❌ Сначала загрузите файл")
                    elif not user_data.settings['model']:
                        await message.answer("❌ Выберите модель в настройках")
                    else:
                        await self.start_preview(message, user_data, state)
        
        @self.dp.callback_query()
        async def handle_callback(callback: CallbackQuery, state: FSMContext):
            user_id = callback.from_user.id
            user_data = self.get_user_data(user_id)
            data = callback.data
            
            try:
                await callback.answer()
                
                if data.startswith("model_"):
                    model_name = data[6:]
                    user_data.settings['model'] = model_name
                    await callback.message.edit_text(f"✅ Модель: {model_name}")
                    await self.show_settings(callback.message, user_data)
                
                elif data == "refresh_models":
                    await self.show_models(callback.message)
                
                elif data == "back_to_settings":
                    await self.show_settings(callback.message, user_data)
                
                elif data == "select_model":
                    await self.show_models(callback.message)
                
                elif data == "toggle_correction":
                    user_data.settings['auto_correction'] = not user_data.settings['auto_correction']
                    await self.update_settings_message(callback.message, user_data)
                
                elif data == "toggle_context":
                    user_data.settings['use_context'] = not user_data.settings['use_context']
                    if user_data.settings['use_context']:
                        await self.show_context_size(callback.message, user_data)
                    else:
                        await self.update_settings_message(callback.message, user_data)
                
                elif data == "set_context_size":
                    await self.show_context_size(callback.message, user_data)
                
                elif data.startswith("ctxsize_"):
                    size = int(data.split("_")[1])
                    user_data.settings['context_size'] = size
                    await self.update_settings_message(callback.message, user_data)
                
                elif data == "set_temperature":
                    await callback.message.edit_text(
                        "🌡️ Введите температуру (0.1-1.0):"
                    )
                    await state.set_state(TranslationStates.waiting_for_temperature)
                
                elif data == "set_top_p":
                    await callback.message.edit_text(
                        "🔝 Введите Top-P (0.1-1.0):"
                    )
                    await state.set_state(TranslationStates.waiting_for_top_p)
                
                elif data == "set_autosave_interval":
                    await callback.message.edit_text(
                        "💾 Введите интервал автосохранения (1-1000 блоков):"
                    )
                    await state.set_state(TranslationStates.waiting_for_autosave_interval)
                
                elif data == "set_output_filename":
                    await callback.message.edit_text(
                        "📄 Введите имя выходного файла (без расширения):"
                    )
                    await state.set_state(TranslationStates.waiting_for_output_filename)
                
                elif data == "set_translation_prompt":
                    await callback.message.edit_text(
                        f"📝 Текущий промпт для перевода:\n\n{user_data.settings['translation_prompt']}\n\n"
                        "Введите новый промпт:"
                    )
                    await state.set_state(TranslationStates.waiting_for_translation_prompt)
                
                elif data == "set_correction_prompt":
                    await callback.message.edit_text(
                        f"✏️ Текущий промпт для исправления:\n\n{user_data.settings['correction_prompt']}\n\n"
                        "Введите новый промпт:"
                    )
                    await state.set_state(TranslationStates.waiting_for_correction_prompt)
                
                elif data == "start_translation":
                    if not user_data.settings['model']:
                        await callback.message.answer("❌ Сначала выберите модель!")
                        return
                    await self.start_translation(callback.message, user_data)
                
                elif data == "back_to_file_menu":
                    await callback.message.edit_text(
                        "✅ Файл загружен\n\n"
                        "⚙️ Настройки | 📄 Имя | 🚀 Начать | 🖼️ Превью",
                        reply_markup=Keyboards.get_file_uploaded_menu()
                    )
                
                elif data.startswith("preview_page_"):
                    page_num = int(data.split("_")[2])
                    await self.process_preview(callback.message, user_data, page_num)
                
                elif data == "ignore":
                    pass
                    
            except Exception as e:
                logger.error(f"Ошибка в callback: {e}")
    
    async def show_models(self, message: Message):
        user_id = message.from_user.id if isinstance(message, Message) else message.from_user.id
        user_data = self.get_user_data(user_id)
        
        try:
            response = requests.get(f"{Config.OLLAMA_URL}/api/tags", timeout=30)
            if response.status_code == 200:
                models_data = response.json()
                self.available_models = [model['name'] for model in models_data.get('models', [])]
                
                if self.available_models:
                    keyboard = Keyboards.get_models_keyboard(self.available_models)
                    
                    if isinstance(message, Message):
                        await self.edit_or_send_message(message,
                                                      "🤖 Выберите модель:",
                                                      reply_markup=keyboard,
                                                      user_data=user_data)
                    else:
                        await message.edit_text(
                            "🤖 Выберите модель:",
                            reply_markup=keyboard
                        )
                else:
                    text = "❌ Модели не найдены"
                    
                    if isinstance(message, Message):
                        await self.edit_or_send_message(message, text, 
                                                      reply_markup=Keyboards.get_main_menu(), 
                                                      user_data=user_data)
                    else:
                        await message.edit_text(text)
            else:
                text = "❌ Не удалось подключиться к Ollama"
                
                if isinstance(message, Message):
                    await self.edit_or_send_message(message, text, 
                                                  reply_markup=Keyboards.get_main_menu(), 
                                                  user_data=user_data)
                else:
                    await message.edit_text(text)
                    
        except Exception as e:
            logger.error(f"Ошибка получения моделей: {e}")
            text = "❌ Ошибка получения моделей"
            
            if isinstance(message, Message):
                await self.edit_or_send_message(message, text, 
                                              reply_markup=Keyboards.get_main_menu(), 
                                              user_data=user_data)
            else:
                await message.edit_text(text)
    
    async def show_context_size(self, message, user_data):
        keyboard = Keyboards.get_context_size_keyboard()
        current_size = user_data.settings['context_size']
        
        text = f"📏 Размер контекста: {current_size}\n\nВыберите размер:"
        
        if isinstance(message, Message):
            await self.edit_or_send_message(message, text, reply_markup=keyboard, user_data=user_data)
        else:
            await message.edit_text(text, reply_markup=keyboard)
    
    async def show_settings(self, message: Message, user_data: UserData):
        settings = user_data.settings
        
        model_text = f"{settings['model']}" if settings['model'] else "❌ Не выбрана"
        correction_text = "✅" if settings['auto_correction'] else "❌"
        context_text = "✅" if settings['use_context'] else "❌"
        
        output_filename = user_data.output_filename or "по умолчанию"
        
        prompt_preview = settings['translation_prompt'][:40] + "..." if len(settings['translation_prompt']) > 40 else settings['translation_prompt']
        
        settings_text = (
            f"⚙️ Настройки\n\n"
            f"🤖 Модель: {model_text}\n"
            f"✏️ Исправление: {correction_text}\n"
            f"📝 Контекст: {context_text} ({settings['context_size']})\n"
            f"🌡️ Температура: {settings['temperature']}\n"
            f"🔝 Top-P: {settings['top_p']}\n"
            f"📝 Промпт: {prompt_preview}\n"
            f"📄 Файл: {output_filename}"
        )
        
        keyboard = Keyboards.get_settings_keyboard(settings)
        
        if isinstance(message, Message):
            await self.edit_or_send_message(message, settings_text, 
                                          reply_markup=keyboard, 
                                          user_data=user_data)
        else:
            await message.edit_text(settings_text, reply_markup=keyboard)
    
    async def update_settings_message(self, message: Message, user_data: UserData):
        await self.show_settings(message, user_data)
    
    async def start_translation(self, message: Message, user_data: UserData):
        if not user_data.current_file:
            if isinstance(message, Message):
                await message.answer("❌ Сначала отправьте документ.")
            else:
                await message.edit_text("❌ Сначала отправьте документ.")
            return
        
        if not user_data.settings['model']:
            if isinstance(message, Message):
                await message.answer("❌ Выберите модель.")
            else:
                await message.edit_text("❌ Выберите модель.")
            return
        
        if user_data.progress['is_processing']:
            await message.answer("⚠️ Перевод уже запущен.")
            return
        
        self.reset_processing_data(user_data.user_id)
        
        processor = DocumentProcessor(self.bot, user_data)
        self.processors[user_data.user_id] = processor
        
        user_data.progress['is_processing'] = True
        user_data.progress['start_time'] = time.time()
        
        thread = threading.Thread(target=processor.process_document, daemon=True)
        thread.start()
        
        asyncio.create_task(self.process_user_messages(user_data.user_id))
        
        if isinstance(message, Message):
            await message.answer(
                "🚀 Перевод начат\n\n",
                reply_markup=Keyboards.get_processing_menu()
            )
        else:
            await message.edit_text("🚀 Перевод начат")
            await message.answer("Используйте меню для управления:", 
                               reply_markup=Keyboards.get_processing_menu())
    
    async def start_preview(self, message: Message, user_data: UserData, state: FSMContext = None):
        if not user_data.current_file:
            await message.answer("❌ Сначала загрузите файл")
            return
        
        if not user_data.settings['model']:
            await message.answer("❌ Выберите модель в настройках")
            return
        
        page_count = self.get_page_count(user_data.current_file)
        user_data.total_pages = page_count
        
        await message.answer(
            f"📄 Документ: {page_count} страниц\n"
            "Введите номер страницы для превью:"
        )
        
        if state:
            await state.set_state(TranslationStates.waiting_for_preview_page)
    
    async def process_preview(self, message: Message, user_data: UserData, page_num: int, test_mode: bool = False):
        from docx import Document
        import zipfile
        import re
        
        await message.answer(f"🔄 Превью страницы {page_num} - подготовка...")
        
        try:
            original_docx_path = os.path.join(Config.TEMP_FOLDER, f"preview_original_page_{page_num}_{int(time.time())}.docx")
            translated_docx_path = os.path.join(Config.TEMP_FOLDER, f"preview_translated_page_{page_num}_{int(time.time())}.docx")
            
            self.extract_page_to_docx(user_data.current_file, original_docx_path, page_num)
            
            doc = Document(original_docx_path)
            text_blocks = []
            
            for para_idx, paragraph in enumerate(doc.paragraphs):
                text = paragraph.text.strip()
                if text:
                    text_blocks.append({
                        'type': 'paragraph',
                        'index': para_idx,
                        'original_text': text,
                    })
            
            for table_idx, table in enumerate(doc.tables):
                for row_idx, row in enumerate(table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        cell_text = ' '.join(p.text.strip() for p in cell.paragraphs if p.text.strip())
                        if cell_text:
                            text_blocks.append({
                                'type': 'table_cell',
                                'table_idx': table_idx,
                                'row_idx': row_idx,
                                'cell_idx': cell_idx,
                                'original_text': cell_text,
                            })
            
            TXTBX_PATTERN = re.compile(r'(<w:txbxContent[^>]*>.*?</w:txbxContent>)', re.DOTALL)
            TEXT_PATTERN = re.compile(r'<w:t[^>]*>([^<]*)</w:t>')
            
            try:
                with zipfile.ZipFile(original_docx_path, 'r') as zf:
                    doc_xml = zf.read('word/document.xml').decode('utf-8')
                    
                    for match in TXTBX_PATTERN.finditer(doc_xml):
                        block = match.group(1)
                        texts = TEXT_PATTERN.findall(block)
                        full_text = ''.join(texts).strip()
                        
                        if full_text:
                            text_blocks.append({
                                'type': 'textbox',
                                'xml_block': block,
                                'original_text': full_text,
                            })
            except Exception as e:
                logger.error(f"Ошибка извлечения textboxes: {e}")
            
            textbox_blocks = [b for b in text_blocks if b.get('type') == 'textbox']
            regular_blocks = [b for b in text_blocks if b.get('type') != 'textbox']
            
            logger.info(f"Извлечено блоков: {len(regular_blocks)} абзацев/таблиц, {len(textbox_blocks)} textboxes")
            
            if not text_blocks:
                await message.answer("❌ На странице нет текста")
                return
            
            shutil.copy2(original_docx_path, translated_docx_path)
            translated_doc = Document(translated_docx_path)
            
            total_blocks = len(regular_blocks)
            
            if test_mode:
                for i, block in enumerate(regular_blocks):
                    block['translated_text'] = "Test translation " + str(random.randint(1, 100))
            else:
                from services.ollama_client import OllamaClient
                ollama_client = OllamaClient(
                    model=user_data.settings['model'],
                    temperature=user_data.settings['temperature'],
                    top_p=user_data.settings['top_p']
                )
                
                prompt = user_data.settings['translation_prompt']
                
                for i, block in enumerate(regular_blocks):
                    full_prompt = f"{prompt}\n\nТекст для перевода:\n{block['original_text']}"
                    translated = ollama_client.chat(block['original_text'], full_prompt, "translation")
                    
                    if translated:
                        block['translated_text'] = translated
                    else:
                        block['translated_text'] = block['original_text']
                
                if textbox_blocks:
                    def translate_textbox(text):
                        full_prompt = f"{prompt}\n\nТекст для перевода:\n{text}"
                        return ollama_client.chat(text, full_prompt, "translation")
                    
                    from services.advanced_xml import AdvancedXMLProcessor
                    xml_results = AdvancedXMLProcessor.translate_textboxes(
                        translated_docx_path,
                        translate_textbox,
                        translated_docx_path
                    )
                    logger.info(f"Textboxes переведено: {xml_results.get('textboxes', 0)}")
            
            for block in regular_blocks:
                try:
                    if block['type'] == 'paragraph':
                        para = translated_doc.paragraphs[block['index']]
                        para.clear()
                        para.add_run(block['translated_text'])
                    elif block['type'] == 'table_cell':
                        table = translated_doc.tables[block['table_idx']]
                        cell = table.rows[block['row_idx']].cells[block['cell_idx']]
                        cell.text = block['translated_text']
                except Exception as e:
                    logger.error(f"Ошибка замены блока: {e}")
            
            translated_doc.save(translated_docx_path)
            
            original_img = self.docx_to_image(original_docx_path, "original")
            translated_img = self.docx_to_image(translated_docx_path, "translated")
            
            combined_img = self.combine_images(original_img, translated_img)
            
            if combined_img and os.path.exists(combined_img):
                try:
                    await asyncio.wait_for(
                        message.answer_photo(photo=FSInputFile(combined_img), caption=f"🖼️ Превью страницы {page_num}\n📄 {len(regular_blocks)} блоков, 📦 {len(textbox_blocks)} textboxes"),
                        timeout=600
                    )
                except asyncio.TimeoutError:
                    await message.answer("⏳ Фото слишком большое, отправляю как файл...")
                    try:
                        await asyncio.wait_for(
                            message.answer_document(document=FSInputFile(combined_img), caption=f"Превью страницы {page_num}"),
                            timeout=600
                        )
                    except:
                        await message.answer("❌ Не удалось отправить файл. Попробуйте позже.")
            
            await message.answer("✅ Готово!")
            
            try:
                temp_files = [original_docx_path, translated_docx_path, original_img, translated_img, combined_img]
                for f in temp_files:
                    if f and os.path.exists(f):
                        os.remove(f)
            except:
                pass
            
            await message.answer(
                "✅ Файл загружен\n\n"
                "⚙️ Настройки | 📄 Имя | 🚀 Начать | 🖼️ Превью",
                reply_markup=Keyboards.get_file_uploaded_menu()
            )
            
        except Exception as e:
            logger.error(f"Ошибка создания превью: {e}")
            await message.answer(f"❌ Ошибка: {e}")
    
    def extract_page_to_docx(self, source_path: str, output_path: str, page_num: int):
        """Извлечение страницы через Word COM"""
        word = None
        try:
            import pythoncom
            import win32com.client
            import subprocess
            
            subprocess.run(['taskkill', '/F', '/IM', 'WINWORD.EXE'], 
                         capture_output=True, timeout=5)
            time.sleep(1)
            
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = False
            
            doc = word.Documents.Open(os.path.abspath(source_path))
            total_pages = doc.ComputeStatistics(2)
            logger.info(f"Всего страниц в документе: {total_pages}, запрошена: {page_num}")
            
            if page_num <= total_pages:
                wdGoToPage = 1
                wdGoToAbsolute = 1
                
                start = doc.GoTo(wdGoToPage, wdGoToAbsolute, page_num)
                start_pos = start.Start
                
                if page_num < total_pages:
                    end = doc.GoTo(wdGoToPage, wdGoToAbsolute, page_num + 1)
                    end_pos = end.Start
                else:
                    end_range = doc.Content
                    end_range.Start = end_range.End
                    end_pos = end_range.Start
                
                doc.Range(start_pos, end_pos).Select()
                word.Selection.Copy()
                
                new_doc = word.Documents.Add()
                word.Selection.Paste()
                new_doc.SaveAs(os.path.abspath(output_path))
                new_doc.Close()
                logger.info(f"Страница {page_num} сохранена в {output_path}")
            
            doc.Close()
            word.Quit()
            word = None
            pythoncom.CoUninitialize()
            
        except Exception as e:
            logger.error(f"Ошибка извлечения страницы: {e}")
            if word:
                try:
                    word.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()
            raise
    
    def extract_text_from_docx(self, docx_path: str) -> str:
        try:
            logger.info(f"Извлечение текста из: {docx_path}")
            logger.info(f"Файл существует: {os.path.exists(docx_path)}")
            
            doc = Document(docx_path)
            
            paragraphs_count = len(doc.paragraphs)
            tables_count = len(doc.tables)
            logger.info(f"Абзацев: {paragraphs_count}, Таблиц: {tables_count}")
            
            texts = []
            
            for para in doc.paragraphs:
                if para.text.strip():
                    texts.append(para.text.strip())
                    logger.info(f"Найден абзац: {para.text[:50]}...")
            
            for table in doc.tables:
                for row in table.rows:
                    row_text = []
                    for cell in row.cells:
                        if cell.text.strip():
                            row_text.append(cell.text.strip())
                    if row_text:
                        texts.append(' | '.join(row_text))
            
            result = '\n\n'.join(texts)
            logger.info(f"Извлечено текста: {len(result)} символов")
            return result
        except Exception as e:
            logger.error(f"Ошибка извлечения текста: {e}")
            return ""
    
    def replace_text_in_docx(self, source_path: str, output_path: str, original_text: str, translated_text: str):
        try:
            shutil.copy2(source_path, output_path)
            
            doc = Document(output_path)
            
            orig_paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            table_texts = []
            for table in doc.tables:
                for row in table.rows:
                    row_text = ' | '.join(cell.text.strip() for cell in row.cells if cell.text.strip())
                    if row_text:
                        table_texts.append(row_text)
            
            all_orig_texts = orig_paragraphs + table_texts
            
            trans_paragraphs = [p.strip() for p in translated_text.split('\n') if p.strip()]
            
            orig_idx = 0
            for para in doc.paragraphs:
                if para.text.strip() and orig_idx < len(trans_paragraphs):
                    para.clear()
                    para.add_run(trans_paragraphs[orig_idx])
                    orig_idx += 1
            
            table_idx = 0
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if cell.text.strip() and table_idx < len(trans_paragraphs):
                            cell_text = trans_paragraphs[table_idx]
                            cell.clear()
                            cell.add_paragraph(cell_text)
                            table_idx += 1
            
            doc.save(output_path)
            
        except Exception as e:
            logger.error(f"Ошибка замены текста: {e}")
            shutil.copy2(source_path, output_path)
    
    def docx_to_image(self, docx_path: str, prefix: str) -> str:
        word = None
        try:
            import fitz
            import pythoncom
            import win32com.client
            
            temp_pdf = os.path.join(Config.TEMP_FOLDER, f"temp_{prefix}_{int(time.time())}.pdf")
            
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = False
            
            doc = word.Documents.Open(os.path.abspath(docx_path))
            doc.SaveAs(os.path.abspath(temp_pdf), FileFormat=17)
            doc.Close(False)
            word.Quit()
            word = None
            pythoncom.CoUninitialize()
            
            if os.path.exists(temp_pdf):
                pdf_doc = fitz.open(temp_pdf)
                if len(pdf_doc) > 0:
                    page = pdf_doc[0]
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                    img_path = os.path.join(Config.TEMP_FOLDER, f"{prefix}_{int(time.time())}.png")
                    pix.save(img_path)
                    logger.info(f"Конвертировано в изображение: {img_path}")
                pdf_doc.close()
                os.remove(temp_pdf)
                return img_path
            
            return None
            
        except Exception as e:
            logger.error(f"Ошибка конвертации в изображение: {e}")
            if word:
                try:
                    word.Quit()
                except:
                    pass
            pythoncom.CoUninitialize()
            return None
    
    def combine_images(self, img1_path: str, img2_path: str) -> str:
        try:
            from PIL import Image
            import os
            
            if not img1_path or not img2_path:
                return None
            
            if not os.path.exists(img1_path) or not os.path.exists(img2_path):
                return None
            
            img1 = Image.open(img1_path)
            img2 = Image.open(img2_path)
            
            width = max(img1.width, img2.width)
            scale1 = width / img1.width
            scale2 = width / img2.width
            
            h1 = int(img1.height * scale1)
            h2 = int(img2.height * scale2)
            
            img1 = img1.resize((width, h1))
            img2 = img2.resize((width, h2))
            
            combined = Image.new('RGB', (width * 2, max(h1, h2)), color='white')
            
            combined.paste(img1, (0, 0))
            combined.paste(img2, (width, 0))
            
            from PIL import ImageDraw, ImageFont
            draw = ImageDraw.Draw(combined)
            try:
                font = ImageFont.truetype("arial.ttf", 40)
            except:
                font = ImageFont.load_default()
            
            draw.text((20, 20), "ОРИГИНАЛ", fill='blue', font=font)
            draw.text((width + 20, 20), "ПЕРЕВОД", fill='green', font=font)
            
            output_path = os.path.join(Config.TEMP_FOLDER, f"combined_{int(time.time())}.png")
            combined.save(output_path)
            
            return output_path
            
        except Exception as e:
            logger.error(f"Ошибка объединения изображений: {e}")
            return None
    
    async def process_user_messages(self, user_id: int):
        user_data = self.get_user_data(user_id)
        last_progress_message = None
        
        while user_data.progress['is_processing'] or not user_data.message_queue.empty():
            try:
                msg_type, data = user_data.message_queue.get(timeout=1)
                
                if msg_type == "message":
                    await self.bot.send_message(chat_id=user_id, text=data)
                
                elif msg_type == "progress":
                    current, total = data
                    
                    if total == 0:
                        continue
                    
                    message = self.create_progress_message(current, total, user_data)
                    
                    msg = await self.bot.send_message(
                        chat_id=user_id, 
                        text=message,
                        parse_mode='HTML'
                    )
                    user_data.progress['last_progress_message_id'] = msg.message_id
                    last_progress_message = msg.message_id
                
                elif msg_type == "progress_update":
                    current, total = data
                    
                    if total == 0:
                        continue
                    
                    message = self.create_progress_message(current, total, user_data)
                    
                    if last_progress_message:
                        try:
                            await self.bot.edit_message_text(
                                chat_id=user_id,
                                message_id=last_progress_message,
                                text=message,
                                parse_mode='HTML'
                            )
                        except Exception:
                            msg = await self.bot.send_message(
                                chat_id=user_id, 
                                text=message,
                                parse_mode='HTML'
                            )
                            user_data.progress['last_progress_message_id'] = msg.message_id
                            last_progress_message = msg.message_id
                    else:
                        msg = await self.bot.send_message(
                            chat_id=user_id, 
                            text=message,
                            parse_mode='HTML'
                        )
                        user_data.progress['last_progress_message_id'] = msg.message_id
                        last_progress_message = msg.message_id
                
                elif msg_type == "textboxes_start":
                    message = self.create_textboxes_progress_message(0, 0, user_data, is_start=True)
                    if last_progress_message:
                        try:
                            await self.bot.edit_message_text(
                                chat_id=user_id,
                                message_id=last_progress_message,
                                text=message,
                                parse_mode='HTML'
                            )
                        except Exception:
                            msg = await self.bot.send_message(
                                chat_id=user_id, 
                                text=message,
                                parse_mode='HTML'
                            )
                            user_data.progress['last_progress_message_id'] = msg.message_id
                            last_progress_message = msg.message_id
                    else:
                        msg = await self.bot.send_message(
                            chat_id=user_id, 
                            text=message,
                            parse_mode='HTML'
                        )
                        user_data.progress['last_progress_message_id'] = msg.message_id
                        last_progress_message = msg.message_id
                
                elif msg_type == "textboxes_progress":
                    current, total = data
                    message = self.create_textboxes_progress_message(current, total, user_data)
                    if last_progress_message:
                        try:
                            await self.bot.edit_message_text(
                                chat_id=user_id,
                                message_id=last_progress_message,
                                text=message,
                                parse_mode='HTML'
                            )
                        except Exception:
                            msg = await self.bot.send_message(
                                chat_id=user_id, 
                                text=message,
                                parse_mode='HTML'
                            )
                            user_data.progress['last_progress_message_id'] = msg.message_id
                            last_progress_message = msg.message_id
                
                elif msg_type == "textboxes_done":
                    translated_count = data
                    message = self.create_textboxes_progress_message(translated_count, translated_count, user_data, is_done=True)
                    if last_progress_message:
                        try:
                            await self.bot.edit_message_text(
                                chat_id=user_id,
                                message_id=last_progress_message,
                                text=message,
                                parse_mode='HTML'
                            )
                        except Exception:
                            msg = await self.bot.send_message(
                                chat_id=user_id, 
                                text=message,
                                parse_mode='HTML'
                            )
                            user_data.progress['last_progress_message_id'] = msg.message_id
                            last_progress_message = msg.message_id
                
                elif msg_type == "file":
                    try:
                        file_path = data
                        
                        filename = os.path.basename(file_path)
                        if "_частичный_перевод" in filename:
                            caption = "📄 Частичный перевод"
                        else:
                            caption = "📄 Перевод готов"
                        
                        success = await FileSender.send_file_with_retry(
                            self.bot,
                            user_id,
                            file_path,
                            caption
                        )
                        
                        if success:
                            self.cleanup_user_data(user_id)
                            
                            await self.bot.send_message(
                                chat_id=user_id,
                                text="✅ Файл отправлен. Память очищена. Можете загрузить новый файл.",
                                reply_markup=Keyboards.get_main_menu()
                            )
                            
                            user_data.progress['last_progress_message_id'] = None
                            last_progress_message = None
                        else:
                            await self.bot.send_message(
                                chat_id=user_id, 
                                text="❌ Не удалось отправить файл"
                            )
                        
                    except Exception as e:
                        logger.error(f"Ошибка отправки файла: {e}")
                        await self.bot.send_message(
                            chat_id=user_id, 
                            text=f"❌ Ошибка отправки файла"
                        )
                
                user_data.message_queue.task_done()
                
            except queue.Empty:
                continue
            except Exception as e:
                logger.error(f"Ошибка обработки сообщений: {e}")
                break
        
        if user_data.progress['is_processing']:
            self.cleanup_user_data(user_id)
    
    async def run(self):
        logger.info("🤖 Бот запущен")
        
        print("=" * 60)
        print("🤖 Переводчик документов")
        print("=" * 60)
        print("✨ Особенности:")
        print("• Автоматическая очистка памяти после обработки")
        print("• Предиктивный расчет времени")
        print("• Раздельная статистика исправления и перевода")
        print("=" * 60)
        print("Команды: /start, /cancel")
        print("Формат: .docx файлы")
        print("=" * 60)
        print(f"📁 Загрузки: {os.path.abspath(Config.UPLOAD_FOLDER)}")
        print(f"📁 Результаты: {os.path.abspath(Config.OUTPUT_FOLDER)}")
        print(f"💾 Автосохранение: {Config.AUTOSAVE_INTERVAL} блоков")
        print("=" * 60)
        print("⚙️ Убедитесь что Ollama запущен")
        print("=" * 60)
        
        await self.dp.start_polling(self.bot)
