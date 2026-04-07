import os
import re
import zipfile
import shutil
import logging
from typing import Optional, Dict

from docx import Document

logger = logging.getLogger(__name__)

count = 0


class XMLTranslator:
    def __init__(self, doc_path: str):
        self.doc_path = doc_path
        self._tmp_path: Optional[str] = None
        
    def translate_and_replace(self, translator_func) -> Dict:
        results = {
            'textboxes': 0,
            'errors': 0
        }
        
        try:
            self._tmp_path = self.doc_path + '.xmltmp.docx'
            
            doc = Document(self.doc_path)
            doc.save(self._tmp_path)
            
            textbox_count = self._translate_textboxes_xml(translator_func)
            results['textboxes'] = textbox_count
            
            if self._tmp_path and os.path.exists(self._tmp_path):
                shutil.copy2(self._tmp_path, self.doc_path)
                os.unlink(self._tmp_path)
            
            return results
            
        except Exception as e:
            logger.error(f"Ошибка XML перевода: {e}")
            results['errors'] += 1
            return results
        
        finally:
            if self._tmp_path and os.path.exists(self._tmp_path):
                try:
                    os.unlink(self._tmp_path)
                except:
                    pass
    
    def _translate_textboxes_xml(self, translator_func) -> int:
        global count
        count = 0
        
        if not self._tmp_path or not os.path.exists(self._tmp_path):
            return 0
        
        try:
            output_path = self._tmp_path + '.final.docx'
            
            with zipfile.ZipFile(self._tmp_path, 'r') as zf_in:
                with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf_out:
                    for item in zf_in.infolist():
                        content = zf_in.read(item.filename)
                        
                        if item.filename.endswith('.xml'):
                            xml = content.decode('utf-8')
                            original_xml = xml
                            
                            xml = self._replace_text_in_xml_element(xml, translator_func, '<w:pict', '</w:pict>')
                            xml = self._replace_text_in_xml_element(xml, translator_func, '<w:txbxContent', '</w:txbxContent>')
                            xml = self._replace_text_in_xml_element(xml, translator_func, '<v:shape', '</v:shape>')
                            
                            if xml != original_xml:
                                content = xml.encode('utf-8')
                        
                        zf_out.writestr(item, content)
            
            os.remove(self._tmp_path)
            os.rename(output_path, self._tmp_path)
            
        except Exception as e:
            logger.error(f"Ошибка при обработке textboxes: {e}")
        
        return count
    
    def _replace_text_in_xml_element(self, xml: str, translator_func, start_tag: str, end_tag: str) -> str:
        global count
        
        def process_block(block_match):
            global count
            full_block = block_match.group(0)
            content = block_match.group(1)
            
            def replace_text_node(m):
                global count
                t_start = m.group(1)
                original_text = m.group(2)
                t_end = m.group(3)
                
                if original_text.strip():
                    translated = translator_func(original_text)
                    if translated and translated != original_text:
                        count += 1
                        return t_start + translated + t_end
                return m.group(0)
            
            new_content = re.sub(
                r'(<w:t[^>]*>)([^<]*)(</w:t>)',
                replace_text_node,
                content,
                flags=re.IGNORECASE
            )
            
            return full_block.replace(content, new_content)
        
        pattern = f'({re.escape(start_tag)}.*?{re.escape(end_tag)})'
        
        xml = re.sub(
            pattern,
            process_block,
            xml,
            flags=re.DOTALL | re.IGNORECASE
        )
        
        return xml
