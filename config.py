import os

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass


class Config:
    BOT_TOKEN = os.getenv("BOT_TOKEN", "")
    ADMIN_IDS = [int(x) for x in os.getenv("ADMIN_IDS", "").split(",") if x]
    
    OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434")
    
    UPLOAD_FOLDER = os.getenv("UPLOAD_FOLDER", "uploads")
    OUTPUT_FOLDER = os.getenv("OUTPUT_FOLDER", "outputs")
    TEMP_FOLDER = os.getenv("TEMP_FOLDER", "temp")
    AUTOSAVE_FOLDER = os.getenv("AUTOSAVE_FOLDER", "autosaves")
    
    MAX_FILE_SIZE = int(os.getenv("MAX_FILE_SIZE", "52428800"))
    FILE_TIMEOUT = int(os.getenv("FILE_TIMEOUT", "1800"))
    FILE_RETRY_DELAY = 30
    FILE_MAX_RETRIES = 5
    AI_TIMEOUT = int(os.getenv("AI_TIMEOUT", "900"))
    AUTOSAVE_INTERVAL = 50
