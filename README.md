# Document Translator

OCR + машинный перевод документов (German → Russian).

## Возможности

- Распознавание текста из сканов (OCR)
- Перевод через LLM (OpenRouter API)
- Экспорт в Word (.docx)
- Telegram-бот для удобного управления

## Установка

```bash
pip install -r requirements.txt
```

## Настройка

1. Получите API ключ OpenRouter: https://openrouter.ai/
2. Добавьте в `.env`:
   ```
   OPENROUTER_API_KEY=sk-or-v1-...
   ```

## Запуск

```bash
python main.py
```

## Структура

```
├── main.py          # Telegram бот
├── bot.py           # Логика бота
├── models.py        # OCR модели
├── services/        # Сервисы перевода
└── config.py        # Конфигурация
```

## Требования

- Python 3.10+
- OpenRouter API ключ
