from typing import Dict, List

from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup
from aiogram.utils.keyboard import InlineKeyboardBuilder


class Keyboards:
    @staticmethod
    def get_main_menu() -> ReplyKeyboardMarkup:
        keyboard = [
            [KeyboardButton(text="⚙️ Настройки")],
            [KeyboardButton(text="❌ Отмена")]
        ]
        return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)
    
    @staticmethod
    def get_processing_menu() -> ReplyKeyboardMarkup:
        keyboard = [
            [KeyboardButton(text="⏸️ Пауза"), KeyboardButton(text="✅ Завершить")]
        ]
        return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)
    
    @staticmethod
    def get_file_uploaded_menu() -> ReplyKeyboardMarkup:
        keyboard = [
            [KeyboardButton(text="⚙️ Настройки"), KeyboardButton(text="📄 Имя файла"), KeyboardButton(text="🚀 Начать"), KeyboardButton(text="🖼️ Превью")]
        ]
        return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)
    
    @staticmethod
    def get_settings_keyboard(settings: Dict) -> InlineKeyboardMarkup:
        builder = InlineKeyboardBuilder()
        
        model_text = settings['model'] or "❌ Не выбрана"
        builder.button(text=f"🤖 Модель: {model_text}", callback_data="select_model")
        
        correction_status = "✅" if settings['auto_correction'] else "❌"
        builder.button(text=f"✏️ Исправление: {correction_status}", callback_data="toggle_correction")
        
        context_status = "✅" if settings['use_context'] else "❌"
        builder.button(text=f"📝 Контекст: {context_status} ({settings['context_size']})", callback_data="toggle_context")
        
        builder.button(text=f"🌡️ {settings['temperature']}", callback_data="set_temperature")
        builder.button(text=f"🔝 Top-P: {settings['top_p']}", callback_data="set_top_p")
        
        builder.button(text="📝 Промпт перевода", callback_data="set_translation_prompt")
        
        builder.button(text="📄 Имя файла", callback_data="set_output_filename")
        
        builder.button(text="🚀 НАЧАТЬ", callback_data="start_translation")
        
        builder.adjust(1, 2, 2, 2, 1, 1, 1)
        return builder.as_markup()
    
    @staticmethod
    def get_models_keyboard(models: List[str]) -> InlineKeyboardMarkup:
        builder = InlineKeyboardBuilder()
        
        for model in models[:8]:
            builder.button(text=f"🤖 {model}", callback_data=f"model_{model}")
        
        builder.button(text="🔄 Обновить", callback_data="refresh_models")
        builder.button(text="◀️ Назад", callback_data="back_to_settings")
        builder.adjust(1)
        return builder.as_markup()
    
    @staticmethod
    def get_context_size_keyboard() -> InlineKeyboardMarkup:
        builder = InlineKeyboardBuilder()
        
        builder.button(text="300 символов", callback_data="ctxsize_300")
        builder.button(text="500 символов", callback_data="ctxsize_500")
        builder.button(text="1000 символов", callback_data="ctxsize_1000")
        builder.button(text="2000 символов", callback_data="ctxsize_2000")
        
        builder.button(text="◀️ Назад", callback_data="back_to_settings")
        builder.adjust(2, 2, 1)
        return builder.as_markup()
    
    @staticmethod
    def get_page_selection_keyboard(total_pages: int) -> InlineKeyboardMarkup:
        builder = InlineKeyboardBuilder()
        
        pages_per_row = 5
        for page in range(1, min(total_pages + 1, 21)):
            builder.button(text=str(page), callback_data=f"preview_page_{page}")
        
        builder.button(text="◀️ Назад", callback_data="back_to_file_menu")
        builder.adjust(pages_per_row, pages_per_row, pages_per_row, 2)
        return builder.as_markup()
