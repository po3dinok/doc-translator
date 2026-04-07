import os
import json
from typing import Dict, Optional

from config import Config


class AutosaveManager:
    @staticmethod
    def ensure_autosave_folder():
        os.makedirs(Config.AUTOSAVE_FOLDER, exist_ok=True)
    
    @staticmethod
    def get_autosave_filename(user_id: int, original_filename: str, autosave_num: int) -> str:
        base_name = os.path.basename(original_filename)
        name_without_ext = os.path.splitext(base_name)[0]
        return f"{Config.AUTOSAVE_FOLDER}/{user_id}_{name_without_ext}_autosave_{autosave_num}.docx"
    
    @staticmethod
    def get_autosave_info_filename(user_id: int, original_filename: str) -> str:
        base_name = os.path.basename(original_filename)
        name_without_ext = os.path.splitext(base_name)[0]
        return f"{Config.AUTOSAVE_FOLDER}/{user_id}_{name_without_ext}_autosave_info.json"
    
    @staticmethod
    def save_autosave_info(user_id: int, original_filename: str, info: Dict):
        info_file = AutosaveManager.get_autosave_info_filename(user_id, original_filename)
        with open(info_file, 'w', encoding='utf-8') as f:
            json.dump(info, f, ensure_ascii=False, indent=2)
    
    @staticmethod
    def load_autosave_info(user_id: int, original_filename: str) -> Optional[Dict]:
        info_file = AutosaveManager.get_autosave_info_filename(user_id, original_filename)
        if os.path.exists(info_file):
            try:
                with open(info_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return None
        return None
    
    @staticmethod
    def delete_autosaves(user_id: int, original_filename: str):
        base_name = os.path.basename(original_filename)
        name_without_ext = os.path.splitext(base_name)[0]
        prefix = f"{user_id}_{name_without_ext}_autosave"
        
        try:
            for filename in os.listdir(Config.AUTOSAVE_FOLDER):
                if filename.startswith(prefix):
                    try:
                        os.remove(os.path.join(Config.AUTOSAVE_FOLDER, filename))
                    except Exception:
                        pass
        except Exception:
            pass
