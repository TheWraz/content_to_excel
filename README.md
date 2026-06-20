# Парсер оглавления из Word в Excel

Скрипт для парсинга оглавления из Word-файла (.docx) и сохранения его в структурированный Excel-файл для базы данных.

## 📌 Задача

Исходный файл содержит оглавление книги с иерархической структурой разделов и подразделов.
Скрипт извлекает:
- название раздела
- уровень вложенности (иерархию)

Результат сохраняется в Excel с колонками:
- id - уникальный идентификатор раздела
- название - название раздела
- parent - id родительского раздела (0 - корневой раздел)

## 🛠 Технологии

- **Python** 3.11+
- **pandas** — работа с таблицами и Excel
- **python-docx** — чтение Word-файлов

## 📦 Установка и запуск

1. Клонировать репозиторий:
```
git clone https://github.com/TheWraz/content_to_excel.git
cd content_to_excel
```
2. Создать виртуальное окружение:
```
python -m venv venv
source venv/Scripts/activate  # Windows
source venv/bin/activate    # Mac/Linux
```
3. Установить зависимости:
```
pip install -r requirements.txt
```
4. Запустить скрипт:
```
python parser.py
```

## 👨‍💻 Автор

Никита Дмитриев — [Telegram](https://t.me/TheWraz) | [GitHub](https://github.com/TheWraz)