from typing import Dict, Optional, List
import queue

from aiogram.fsm.state import State, StatesGroup


class TranslationStates(StatesGroup):
    waiting_for_file = State()
    selecting_model = State()
    setting_options = State()
    processing = State()
    paused = State()
    
    waiting_for_context_size = State()
    waiting_for_temperature = State()
    waiting_for_top_p = State()
    waiting_for_autosave_interval = State()
    waiting_for_output_filename = State()
    
    waiting_for_translation_prompt = State()
    waiting_for_correction_prompt = State()
    
    waiting_for_preview_page = State()


class UserData:
    def __init__(self, user_id: int):
        self.user_id = user_id
        self.current_file: Optional[str] = None
        self.original_file: Optional[str] = None
        self.translated_file: Optional[str] = None
        self.corrected_file: Optional[str] = None
        self.output_filename: Optional[str] = None
        self.total_pages: int = 1
        
        self.settings: Dict = {
            'model': 'translategemma:27b',
            'auto_correction': False,
            'use_context': True,
            'context_size': 2000,
            'temperature': 0.2,
            'top_p': 0.9,
            'autosave_interval': 50,
            'translation_prompt': "Переведи текст на русский язык. Сохраняй стиль, терминологию и структуру оригинала. Не добавляй пояснений, комментариев и дубликатов. Выводи ТОЛЬКО переведённый текст БЕЗ ЛЮБЫХ меток, префиксов и пояснений (НЕ пиши \"Текст:\", \"Оригинал:\", \"Перевод:\", \"Вот перевод:\" и т.д.).\n\nВНИМАНИЕ: НЕ КОПИРУЙ текст как есть! Если это имя собственное, название или термин который нельзя перевести - переведи его transliteratsiey ili oceni po smyslu. No nikogda ne ostavlyai tekst bez izmeneniy!\n\nПример:\nОригинал: The glass facade is 10m high.\nПеревод: Стекллянный фасад имеет высоту 10 м.",
            'correction_prompt': "Исправь все ошибки в тексте: орфографические, пунктуационные, грамматические. Сохрани стиль и терминологию. Не меняй структуру."
        }
        
        self.progress: Dict = {
            'current_block': 0,
            'total_blocks': 0,
            'is_processing': False,
            'is_paused': False,
            'start_time': None,
            'translated_blocks': 0,
            'corrected_blocks': 0,
            'last_progress_message_id': None,
            'last_menu_message_id': None,
            'last_autosave_block': 0,
            'autosave_count': 0,
            'last_block_data': None,
        }
        
        self.performance_stats: Dict = {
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
        
        self.text_blocks: List[Dict] = []
        self.context_history: List[str] = []
        self.translation_cache: Dict[str, str] = {}
        self.correction_cache: Dict[str, str] = {}
        
        self.message_queue: queue.Queue = queue.Queue()
