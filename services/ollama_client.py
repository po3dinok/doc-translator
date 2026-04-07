import logging
from typing import Optional

import requests

from config import Config

logger = logging.getLogger(__name__)


class OllamaClient:
    def __init__(self, model: str, temperature: float = 0.2, top_p: float = 0.9):
        self.model = model
        self.temperature = temperature
        self.top_p = top_p
    
    def chat(self, text: str, system_prompt: str, task_type: str = "translation") -> Optional[str]:
        try:
            messages = []
            
            if task_type == "correction":
                messages.append({"role": "system", "content": "Ты редактор текста."})
            else:
                messages.append({"role": "system", "content": "Ты переводчик."})
            
            messages.append({"role": "user", "content": f"{system_prompt}\n\nТекст:\n{text}"})
            
            payload = {
                "model": self.model,
                "messages": messages,
                "stream": False,
                "options": {
                    "temperature": self.temperature,
                    "top_p": self.top_p
                }
            }
            
            response = requests.post(
                f"{Config.OLLAMA_URL}/api/chat",
                json=payload,
                timeout=Config.AI_TIMEOUT
            )
            
            if response.status_code == 200:
                result = response.json()
                return result['message']['content'].strip()
            else:
                logger.error(f"Ошибка AI: {response.status_code}")
                return None
                
        except Exception as e:
            logger.error(f"Ошибка при обращении к AI: {e}")
            return None
    
    @staticmethod
    def get_available_models() -> list:
        try:
            response = requests.get(f"{Config.OLLAMA_URL}/api/tags", timeout=30)
            if response.status_code == 200:
                models_data = response.json()
                return [model['name'] for model in models_data.get('models', [])]
            return []
        except Exception as e:
            logger.error(f"Ошибка получения моделей: {e}")
            return []
