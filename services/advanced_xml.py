import zipfile
import re
import os
import shutil
from typing import Dict, List, Tuple, Optional, Callable


class AdvancedXMLProcessor:
    """Класс для продвинутой обработки XML в docx файлах"""
    
    TXBX_PATTERN = re.compile(r'(<w:txbxContent[^>]*>.*?</w:txbxContent>)', re.DOTALL)
    PICT_PATTERN = re.compile(r'(<w:pict[^>]*>.*?</w:pict>)', re.DOTALL)
    TEXT_PATTERN = re.compile(r'(<w:t[^>]*>)([^<]*)(</w:t>)', re.IGNORECASE)
    
    @staticmethod
    def translate_textboxes(doc_path: str, translate_func: Callable[[str], str], 
                           output_path: Optional[str] = None) -> Dict:
        """Переводит текст в textboxes документа"""
        
        results = {
            'textboxes': 0,
            'errors': 0,
            'total_chars': 0,
            'success': False
        }
        
        if output_path is None:
            output_path = doc_path
        
        temp_path = doc_path + '.tmp'
        shutil.copy2(doc_path, temp_path)
        
        try:
            with zipfile.ZipFile(temp_path, 'r') as zf_in:
                doc_xml = zf_in.read('word/document.xml').decode('utf-8')
                original_xml = doc_xml
                
                def replace_in_block(block_match):
                    full_block = block_match.group(1)
                    original_block = full_block
                    
                    # Находим все w:t элементы с их позициями
                    wt_matches = list(AdvancedXMLProcessor.TEXT_PATTERN.finditer(full_block))
                    
                    if not wt_matches:
                        return full_block
                    
                    # Собираем оригинальный текст
                    original_text = ''.join(m.group(2) for m in wt_matches)
                    
                    if not original_text.strip():
                        return full_block
                    
                    # Переводим
                    translated = translate_func(original_text)
                    
                    if translated is None:
                        logger.error("translate_func вернул None")
                        results['errors'] += 1
                        return full_block
                    
                    results['total_chars'] += len(original_text)
                    
                    if translated == original_text:
                        return full_block
                    
                    # Разбиваем переведенный текст на части
                    parts = AdvancedXMLProcessor._split_text_proportional(
                        translated, 
                        [m.group(2) for m in wt_matches]
                    )
                    
                    # Заменяем
                    new_block = full_block
                    for i, wt_match in enumerate(wt_matches):
                        if i < len(parts):
                            old = wt_match.group(1) + wt_match.group(2) + wt_match.group(3)
                            new = wt_match.group(1) + parts[i] + wt_match.group(3)
                            new_block = new_block.replace(old, new, 1)
                    
                    if new_block != original_block:
                        results['textboxes'] += 1
                    
                    return new_block
                
                # Обрабатываем w:txbxContent
                doc_xml = AdvancedXMLProcessor.TXBX_PATTERN.sub(replace_in_block, doc_xml)
                
                # Обрабатываем w:pict
                doc_xml = AdvancedXMLProcessor.PICT_PATTERN.sub(replace_in_block, doc_xml)
                
                # Записываем
                if doc_xml != original_xml:
                    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf_out:
                        for item in zf_in.infolist():
                            if item.filename == 'word/document.xml':
                                zf_out.writestr(item, doc_xml.encode('utf-8'))
                            else:
                                zf_out.writestr(item, zf_in.read(item.filename))
                    results['success'] = True
                else:
                    shutil.copy2(temp_path, output_path)
                    
        except Exception as e:
            results['errors'] += 1
            results['error_msg'] = str(e)
            if os.path.exists(temp_path):
                try:
                    shutil.copy2(temp_path, output_path)
                except Exception:
                    pass
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        
        return results
    
    @staticmethod
    def _split_text_proportional(translated: str, original_parts: List[str]) -> List[str]:
        """Разбивает текст пропорционально оригинальным частям"""
        
        # Фильтруем пустые части
        parts = [p if p else '' for p in original_parts]
        non_empty = [(i, p) for i, p in enumerate(parts) if p]
        
        if not non_empty or not translated.strip():
            # Если все пусто или перевод пустой - возвращаем как есть
            if len(parts) == 1:
                return [translated]
            return [translated] + [''] * (len(parts) - 1)
        
        if len(non_empty) == 1:
            # Только одна непустая часть - весь текст в неё
            idx = non_empty[0][0]
            result = [''] * len(parts)
            result[idx] = translated
            return result
        
        # Много частей - распределяем
        result = [''] * len(parts)
        
        # Разбиваем перевод по предложениям/строкам
        sentences = re.split(r'(?<=[.!?])\s+|\n+', translated)
        sentences = [s.strip() for s in sentences if s.strip()]
        
        if not sentences:
            sentences = [translated]
        
        # Распределяем предложения по частям
        sent_idx = 0
        for i, part in enumerate(parts):
            if not part:
                continue
            
            if sent_idx < len(sentences):
                result[i] = sentences[sent_idx]
                sent_idx += 1
            else:
                # Добавляем остаток к последней непустой части
                if i > 0 and result[i-1]:
                    remaining = ' '.join(sentences[sent_idx:]) if sent_idx < len(sentences) else ''
                    if remaining:
                        result[i-1] += ' ' + remaining
                break
        
        # Дополняем
        while len(result) < len(parts):
            result.append('')
        
        return result[:len(parts)]
    
    @staticmethod
    def get_textboxes_info(doc_path: str) -> Dict:
        """Информация о textboxes"""
        info = {'count': 0, 'chars': 0}
        
        with zipfile.ZipFile(doc_path, 'r') as zf:
            doc_xml = zf.read('word/document.xml').decode('utf-8')
            
            for match in AdvancedXMLProcessor.TXBX_PATTERN.finditer(doc_xml):
                block = match.group(1)
                texts = re.findall(r'<w:t[^>]*>([^<]*)</w:t>', block)
                text = ''.join(texts)
                if text.strip():
                    info['count'] += 1
                    info['chars'] += len(text)
        
        return info


# Тест
if __name__ == "__main__":
    test_file = r"./\Downloads\тест.docx"
    output = r"./\Desktop\тест_out.docx"
    
    info = AdvancedXMLProcessor.get_textboxes_info(test_file)
    print(f"Textboxes: {info['count']}, Chars: {info['chars']}")
    
    def test_translate(text):
        return f"[RU] {text}"
    
    results = AdvancedXMLProcessor.translate_textboxes(test_file, test_translate, output)
    print(f"Processed: {results['textboxes']}, Errors: {results['errors']}")
    print(f"Output: {os.path.exists(output)}")
