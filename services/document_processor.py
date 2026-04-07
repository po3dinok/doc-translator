import time
import hashlib
import logging
import zipfile
import re
from typing import Dict, Optional
from datetime import timedelta

from docx import Document
from aiogram import Bot

from models import UserData
from config import Config
from services.autosave import AutosaveManager
from services.advanced_xml import AdvancedXMLProcessor
from services.ollama_client import OllamaClient

logger = logging.getLogger(__name__)


class DocumentProcessor:
    TEXTBOX_PATTERN = re.compile(r'(<w:txbxContent[^>]*>.*?</w:txbxContent>)', re.DOTALL)
    TEXT_PATTERN = re.compile(r'<w:t[^>]*>([^<]*)</w:t>')
    
    def __init__(self, bot: Bot, user_data: UserData):
        self.bot = bot
        self.user_data = user_data
        self.doc: Optional[Document] = None
        self.corrected_doc: Optional[Document] = None
        self.is_running = True
        self.ollama_client: Optional[OllamaClient] = None
        
        AutosaveManager.ensure_autosave_folder()
    
    def extract_text_from_textboxes(self, file_path: str) -> list:
        """Извлекает текст из textboxes через XML"""
        textboxes = []
        
        try:
            with zipfile.ZipFile(file_path, 'r') as zf:
                doc_xml = zf.read('word/document.xml').decode('utf-8')
                
                for match in self.TEXTBOX_PATTERN.finditer(doc_xml):
                    block = match.group(1)
                    texts = self.TEXT_PATTERN.findall(block)
                    full_text = ''.join(texts).strip()
                    
                    if full_text:
                        textboxes.append({
                            'type': 'textbox',
                            'xml_block': block,
                            'original_text': full_text,
                            'char_count': len(full_text),
                            'corrected_text': full_text,
                            'translated_text': '',
                            'is_corrected': False,
                            'is_translated': False,
                            'correction_time': 0.0,
                            'translation_time': 0.0,
                        })
        except Exception as e:
            logger.error(f"Ошибка извлечения textboxes: {e}")
        
        return textboxes
    
    def extract_text_blocks(self, file_path: str) -> bool:
        try:
            self.doc = Document(file_path)
            
            if self.user_data.settings['auto_correction']:
                corrected_path = file_path.replace('.docx', '_исправленный.docx')
                self.corrected_doc = Document(file_path)
                self.save_document(self.corrected_doc, corrected_path)
                self.user_data.corrected_file = corrected_path
            
            self.user_data.text_blocks = []
            total_chars = 0
            
            for para_idx, paragraph in enumerate(self.doc.paragraphs):
                text = paragraph.text.strip()
                if text:
                    char_count = len(text)
                    total_chars += char_count
                    self.user_data.text_blocks.append({
                        'type': 'paragraph',
                        'index': para_idx,
                        'original_text': text,
                        'char_count': char_count,
                        'corrected_text': text,
                        'translated_text': '',
                        'is_corrected': False,
                        'is_translated': False,
                        'correction_time': 0.0,
                        'translation_time': 0.0,
                    })
            
            for table_idx, table in enumerate(self.doc.tables):
                for row_idx, row in enumerate(table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        cell_text = ' '.join(p.text.strip() for p in cell.paragraphs if p.text.strip())
                        if cell_text:
                            char_count = len(cell_text)
                            total_chars += char_count
                            self.user_data.text_blocks.append({
                                'type': 'table_cell',
                                'table_idx': table_idx,
                                'row_idx': row_idx,
                                'cell_idx': cell_idx,
                                'original_text': cell_text,
                                'char_count': char_count,
                                'corrected_text': cell_text,
                                'translated_text': '',
                                'is_corrected': False,
                                'is_translated': False,
                                'correction_time': 0.0,
                                'translation_time': 0.0,
                            })
            
            textboxes = self.extract_text_from_textboxes(file_path)
            for tb in textboxes:
                total_chars += tb['char_count']
                self.user_data.text_blocks.append(tb)
            
            self.user_data.progress['total_blocks'] = len(self.user_data.text_blocks)
            self.user_data.performance_stats['remaining_chars'] = total_chars
            self.user_data.performance_stats['total_chars_processed'] = 0
            
            logger.info(f"Извлечено блоков: paragraphs={len([b for b in self.user_data.text_blocks if b['type']=='paragraph'])}, tables={len([b for b in self.user_data.text_blocks if b['type']=='table_cell'])}, textboxes={len(textboxes)}")
            
            if self.user_data.progress['total_blocks'] == 0:
                self.user_data.message_queue.put(("message", "❌ В документе не найден текст."))
                return False
            
            return True
            
        except Exception as e:
            logger.error(f"Ошибка загрузки документа: {e}")
            self.user_data.message_queue.put(("message", f"❌ Ошибка загрузки документа"))
            return False
    
    def save_document(self, doc: Document, path: str) -> bool:
        try:
            doc.save(path)
            return True
        except Exception as e:
            logger.error(f"Ошибка сохранения документа: {e}")
            return False
    
    def update_performance_stats(self, char_count: int, correction_time: float, translation_time: float):
        try:
            stats = self.user_data.performance_stats
            
            if correction_time > 0:
                stats['total_correction_time'] += correction_time
            
            if translation_time > 0:
                stats['total_translation_time'] += translation_time
            
            stats['total_chars_processed'] += char_count
            stats['remaining_chars'] = max(0, stats['remaining_chars'] - char_count)
            
            total_time = stats['total_correction_time'] + stats['total_translation_time']
            
            if stats['total_chars_processed'] > 0 and total_time > 0:
                stats['avg_time_per_char'] = total_time / stats['total_chars_processed']
            
            if translation_time > 0 and char_count > 0:
                alpha = 0.3
                current_speed = char_count / translation_time
                
                if stats['translation_speed'] == 0:
                    stats['translation_speed'] = current_speed
                else:
                    stats['translation_speed'] = (alpha * current_speed + 
                                                (1 - alpha) * stats['translation_speed'])
            
            if correction_time > 0 and char_count > 0:
                alpha = 0.3
                current_speed = char_count / correction_time
                
                if stats['correction_speed'] == 0:
                    stats['correction_speed'] = current_speed
                else:
                    stats['correction_speed'] = (alpha * current_speed + 
                                               (1 - alpha) * stats['correction_speed'])
            
            if stats['avg_time_per_char'] > 0 and stats['remaining_chars'] > 0:
                stats['estimated_remaining_time'] = stats['remaining_chars'] * stats['avg_time_per_char']
            else:
                stats['estimated_remaining_time'] = 0
            
            stats['performance_history'].append({
                'timestamp': time.time(),
                'char_count': char_count,
                'correction_time': correction_time,
                'translation_time': translation_time,
                'total_time': correction_time + translation_time,
                'speed_chars_per_sec': char_count / (correction_time + translation_time) if (correction_time + translation_time) > 0 else 0
            })
            
            if len(stats['performance_history']) > 100:
                stats['performance_history'] = stats['performance_history'][-50:]
            
            stats['last_block_time'] = correction_time + translation_time
            
        except Exception as e:
            logger.error(f"Ошибка обновления статистики производительности: {e}")
    
    def prepare_context(self) -> str:
        if not self.user_data.context_history:
            return ""
        
        max_chars = self.user_data.settings['context_size']
        
        context_parts = []
        total_chars = 0
        
        for translated_text in self.user_data.context_history:
            block_chars = len(translated_text)
            
            if total_chars + block_chars <= max_chars:
                context_parts.append(translated_text)
                total_chars += block_chars
            else:
                break
        
        if not context_parts:
            return ""
        
        context_lines = []
        for i, translation in enumerate(context_parts, 1):
            context_lines.append(f"[{i}] {translation}")
        
        return "Контекст предыдущих переводов:\n" + "\n\n".join(context_lines)
    
    def update_context_history(self, translated: str):
        if not translated or translated.strip() == "":
            return
        
        clean_translation = ' '.join(translated.strip().split())
        self.user_data.context_history.append(clean_translation)
        
        if len(self.user_data.context_history) > 20:
            self.user_data.context_history = self.user_data.context_history[-20:]
    
    def perform_autosave(self, block_idx: int):
        try:
            if not self.user_data.current_file:
                return
            
            autosave_interval = self.user_data.settings['autosave_interval']
            if autosave_interval <= 0:
                return
            
            autosave_num = self.user_data.progress['autosave_count'] + 1
            autosave_path = AutosaveManager.get_autosave_filename(
                self.user_data.user_id, 
                self.user_data.current_file, 
                autosave_num
            )
            
            if self.save_document(self.doc, autosave_path):
                self.user_data.progress['autosave_count'] = autosave_num
                self.user_data.progress['last_autosave_block'] = block_idx
                
                autosave_info = {
                    'user_id': self.user_data.user_id,
                    'original_file': self.user_data.current_file,
                    'autosave_file': autosave_path,
                    'block_number': block_idx,
                    'total_blocks': self.user_data.progress['total_blocks'],
                    'translated_blocks': self.user_data.progress['translated_blocks'],
                    'timestamp': time.time(),
                }
                
                AutosaveManager.save_autosave_info(
                    self.user_data.user_id,
                    self.user_data.current_file,
                    autosave_info
                )
                
                logger.info(f"Автосохранение #{autosave_num} выполнено на блоке {block_idx}")
            
        except Exception as e:
            logger.error(f"Ошибка при автосохранении: {e}")
    
    def process_document(self):
        try:
            if not self.user_data.current_file:
                self.user_data.message_queue.put(("message", "❌ Файл не найден."))
                return
            
            if not self.extract_text_blocks(self.user_data.current_file):
                return
            
            self.user_data.progress['start_time'] = time.time()
            total_blocks = self.user_data.progress['total_blocks']
            
            self.user_data.message_queue.put(("progress", (0, total_blocks)))
            
            while (self.user_data.progress['current_block'] < total_blocks and 
                   self.is_running):
                
                while self.user_data.progress['is_paused'] and self.is_running:
                    time.sleep(1)
                
                if not self.is_running:
                    break
                    
                block_idx = self.user_data.progress['current_block']
                block = self.user_data.text_blocks[block_idx]
                
                if (self.user_data.settings['auto_correction'] and 
                    not block.get('is_corrected', False)):
                    
                    if self.correct_block(block_idx):
                        self.user_data.progress['corrected_blocks'] += 1
                
                if not block.get('is_translated', False):
                    if self.translate_block(block_idx):
                        self.user_data.progress['translated_blocks'] += 1
                        
                        block_data = {
                            'block_number': block_idx + 1,
                            'total_blocks': total_blocks,
                            'original_text': block['original_text'],
                            'translated_text': block['translated_text'],
                            'is_corrected': block.get('is_corrected', False)
                        }
                        self.user_data.progress['last_block_data'] = block_data
                
                self.user_data.progress['current_block'] += 1
                
                autosave_interval = self.user_data.settings['autosave_interval']
                if (autosave_interval > 0 and 
                    self.user_data.progress['current_block'] % autosave_interval == 0 and
                    self.user_data.progress['current_block'] > self.user_data.progress['last_autosave_block']):
                    
                    self.perform_autosave(self.user_data.progress['current_block'])
                
                self.user_data.message_queue.put(("progress_update", (block_idx + 1, total_blocks)))
                time.sleep(0.1)
            
            if self.is_running:
                if self.user_data.progress['current_block'] > self.user_data.progress['last_autosave_block']:
                    self.perform_autosave(self.user_data.progress['current_block'])
                
                self.finish_processing(completed=True)
            else:
                self.finish_processing(completed=False)
                
        except Exception as e:
            logger.error(f"Критическая ошибка при обработке: {e}", exc_info=True)
            self.user_data.message_queue.put(("message", f"❌ Ошибка при обработке"))
    
    def correct_block(self, block_idx: int) -> bool:
        try:
            block = self.user_data.text_blocks[block_idx]
            original_text = block['original_text']
            
            if not original_text:
                return False
            
            text_hash = hashlib.md5(original_text.encode()).hexdigest()
            
            start_time = time.time()
            
            if text_hash in self.user_data.correction_cache:
                corrected_text = self.user_data.correction_cache[text_hash]
                correction_time = 0.1
            else:
                corrected_text = self.call_ai(
                    original_text,
                    self.user_data.settings['correction_prompt'],
                    "correction"
                )
                
                if not corrected_text or not corrected_text.strip():
                    return False
                
                self.user_data.correction_cache[text_hash] = corrected_text
            
            end_time = time.time()
            correction_time = end_time - start_time
            
            self.update_performance_stats(
                char_count=len(original_text),
                correction_time=correction_time,
                translation_time=0.0
            )
            
            block['correction_time'] = correction_time
            block['corrected_text'] = corrected_text
            block['is_corrected'] = True
            
            if self.corrected_doc:
                self.update_document(self.corrected_doc, block, corrected_text)
            
            return True
            
        except Exception as e:
            logger.error(f"Ошибка исправления блока: {e}")
            return False
    
    def translate_block(self, block_idx: int) -> bool:
        try:
            block = self.user_data.text_blocks[block_idx]
            
            if block.get('is_corrected', False):
                text_to_translate = block['corrected_text']
            else:
                text_to_translate = block['original_text']
            
            if not text_to_translate:
                return False
            
            text_hash = hashlib.md5(text_to_translate.encode()).hexdigest()
            
            start_time = time.time()
            
            if text_hash in self.user_data.translation_cache:
                translated_text = self.user_data.translation_cache[text_hash]
                translation_time = 0.1
            else:
                context = ""
                if self.user_data.settings['use_context']:
                    context = self.prepare_context()
                
                prompt = self.user_data.settings['translation_prompt']
                
                if context:
                    full_prompt = f"{prompt}\n\n{context}\n\nТекст для перевода:\n{text_to_translate}"
                else:
                    full_prompt = f"{prompt}\n\nТекст для перевода:\n{text_to_translate}"
                
                translated_text = self.call_ai(text_to_translate, full_prompt, "translation")
                
                if not translated_text or not translated_text.strip():
                    return False
                
                self.user_data.translation_cache[text_hash] = translated_text
                
                if self.user_data.settings['use_context']:
                    self.update_context_history(translated_text)
            
            end_time = time.time()
            translation_time = end_time - start_time
            
            self.update_performance_stats(
                char_count=block['char_count'],
                correction_time=block.get('correction_time', 0.0),
                translation_time=translation_time
            )
            
            block['translation_time'] = translation_time
            block['translated_text'] = translated_text
            block['is_translated'] = True
            
            self.update_document(self.doc, block, translated_text)
            
            return True
            
        except Exception as e:
            logger.error(f"Ошибка перевода блока: {e}")
            return False
    
    def call_ai(self, text: str, prompt: str, task_type: str) -> Optional[str]:
        model = self.user_data.settings['model']
        if not model:
            return None
        
        if not self.ollama_client or self.ollama_client.model != model:
            self.ollama_client = OllamaClient(
                model=model,
                temperature=self.user_data.settings['temperature'],
                top_p=self.user_data.settings['top_p']
            )
        
        return self.ollama_client.chat(text, prompt, task_type)
    
    def update_document(self, doc: Document, block: Dict, new_text: str):
        try:
            if block['type'] == 'paragraph':
                para = doc.paragraphs[block['index']]
                para.clear()
                para.add_run(new_text)
            elif block['type'] == 'table_cell':
                table = doc.tables[block['table_idx']]
                cell = table.rows[block['row_idx']].cells[block['cell_idx']]
                cell.text = new_text
        except Exception as e:
            logger.error(f"Ошибка обновления документа: {e}")
    
    def finish_processing(self, completed: bool = True):
        logger.info(f"=== ЗАВЕРШЕНИЕ ОБРАБОТКИ === (completed={completed})")
        logger.info(f"user_id={self.user_data.user_id}, current_file={self.user_data.current_file}")
        
        try:
            if not self.user_data.current_file:
                logger.error("Нет файла для сохранения!")
                self.user_data.message_queue.put(("message", "❌ Нет файла для сохранения"))
                self.user_data.progress['is_processing'] = False
                self.is_running = False
                return
            
            import os
            original_dir = os.path.dirname(self.user_data.current_file)
            original_name = os.path.basename(self.user_data.current_file)
            
            if self.user_data.output_filename:
                output_filename = self.user_data.output_filename
            else:
                base_name = os.path.splitext(original_name)[0]
                output_filename = f"{base_name}_перевод.docx"
            
            if not output_filename.endswith('.docx'):
                output_filename += '.docx'
            
            if completed:
                output_path = os.path.join(original_dir, output_filename)
                logger.info(f"Полный перевод, сохраняем в: {output_path}")
            else:
                base_name_no_ext = os.path.splitext(output_filename)[0]
                output_path = os.path.join(original_dir, f"{base_name_no_ext}_частичный.docx")
                logger.info(f"Частичный перевод, сохраняем в: {output_path}")
            
            if self.corrected_doc and self.user_data.corrected_file:
                logger.info(f"Сохраняем исправленный документ: {self.user_data.corrected_file}")
                self.save_document(self.corrected_doc, self.user_data.corrected_file)
            
            save_success = self.save_document(self.doc, output_path)
            logger.info(f"Сохранение переведенного документа: {'УСПЕХ' if save_success else 'ОШИБКА'}")
            
            if save_success and completed:
                
                try:
                    logger.info("Переводим textboxes...")
                    self.user_data.message_queue.put(("textboxes_start", None))
                    
                    def translate_wrapper(text):
                        return self.call_ai(text, self.user_data.settings['translation_prompt'], "translation")
                    
                    textboxes_info = AdvancedXMLProcessor.get_textboxes_info(output_path)
                    textboxes_count = textboxes_info.get('count', 0)
                    
                    if textboxes_count > 0:
                        self.user_data.message_queue.put(("textboxes_progress", (0, textboxes_count)))
                    
                    xml_results = AdvancedXMLProcessor.translate_textboxes(
                        output_path, 
                        translate_wrapper,
                        output_path
                    )
                    
                    if textboxes_count > 0:
                        self.user_data.message_queue.put(("textboxes_progress", (textboxes_count, textboxes_count)))
                    
                    self.user_data.message_queue.put(("textboxes_done", xml_results.get('textboxes', 0)))
                    
                    if xml_results.get('textboxes', 0) > 0:
                        logger.info(f"Переведено textboxes: {xml_results['textboxes']}")
                except Exception as e:
                    logger.error(f"Ошибка перевода XML элементов: {e}")
            
            if save_success:
                total = self.user_data.progress['total_blocks']
                current = self.user_data.progress['current_block']
                elapsed = time.time() - self.user_data.progress['start_time']
                elapsed_str = str(timedelta(seconds=int(elapsed)))[:7]
                
                stats = self.user_data.performance_stats
                
                logger.info(f"=== СТАТИСТИКА ОБРАБОТКИ ===")
                logger.info(f"Всего блоков: {total}, Обработано: {current}")
                logger.info(f"Время обработки: {elapsed_str}")
                logger.info(f"Символов обработано: {stats['total_chars_processed']}")
                logger.info(f"Переведено блоков: {self.user_data.progress['translated_blocks']}")
                logger.info(f"Исправлено блоков: {self.user_data.progress['corrected_blocks']}")
                
                speed_text = ""
                if stats['total_chars_processed'] > 0 and elapsed > 0:
                    avg_speed = stats['total_chars_processed'] / elapsed
                    speed_text = f"\n⚡ Средняя скорость: {avg_speed:.1f} сим/сек"
                    logger.info(f"Средняя скорость: {avg_speed:.1f} сим/сек")
                
                if completed:
                    message = f"✅ Перевод завершен\n\nБлоков: {current}/{total}\nВремя: {elapsed_str}{speed_text}"
                    logger.info("Перевод ЗАВЕРШЕН УСПЕШНО")
                else:
                    progress_percent = (current / total * 100) if total > 0 else 0
                    message = f"⏹️ Перевод завершен\n\nБлоков: {current}/{total} ({progress_percent:.1f}%)\nВремя: {elapsed_str}{speed_text}"
                    logger.info(f"Перевод завершен ЧАСТИЧНО: {progress_percent:.1f}%")
                
                self.user_data.message_queue.put(("message", message))
                self.user_data.message_queue.put(("file", output_path))
                
                if completed and self.user_data.current_file:
                    AutosaveManager.delete_autosaves(
                        self.user_data.user_id,
                        self.user_data.current_file
                    )
                
                logger.info(f"Файл готов: {output_path}")
            else:
                logger.error("Не удалось сохранить переведенный документ!")
                self.user_data.message_queue.put(("message", "❌ Ошибка сохранения документа"))
            
            self.user_data.progress['is_processing'] = False
            self.is_running = False
            
            logger.info(f"=== ОБРАБОТКА ЗАВЕРШЕНА ===")
            
        except Exception as e:
            logger.error(f"Ошибка при завершении обработки: {e}", exc_info=True)
            self.user_data.message_queue.put(("message", f"❌ Ошибка при завершении"))
            self.user_data.progress['is_processing'] = False
            self.is_running = False
