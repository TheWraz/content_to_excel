import re
import pandas as pd
from docx import Document


DOCX_FILE = 'content.docx'
EXCEL_FILE = 'content_structure.xlsx'


def parse_content_to_excel(content_file, output_file=EXCEL_FILE):
    """Парсит оглавление из Word-файла и сохраняет структуру в Excel."""
    doc = Document(content_file)
    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    data = []

    def save_item(item_id, name, parent):
        """Сохраняет элемент оглавления в список data."""
        data.append({"id": item_id, "название": name, "parent": parent})

    def clean_name(line):
        """Убирает номера страниц из строки."""
        return re.sub(r'\s*\.{2,}\s*\d+\s*', '', line).strip()

    def process_lines(lines):
        """Обрабатывает строки оглавления и возвращает список элементов."""
        item_id = 1
        root_id = 0
        section_id = 0

        for line in lines:
            name = clean_name(line)
            if not name:
                continue

            is_root = name.isupper() and len(name) > 3
            is_section = bool(re.match(r'^\d+\.\s*', name))

            if name in ['Ответы', 'Приложение']:
                parent = 0
                root_id = 0
                section_id = 0
            elif is_root:
                parent = 0
                root_id = item_id
                section_id = 0
            elif is_section:
                parent = root_id
                section_id = item_id
            else:
                parent = section_id

            save_item(item_id, name, parent)
            item_id += 1

        return data

    data = process_lines(lines)
    pd.DataFrame(data).to_excel(output_file, index=False)
    print(f"Готово! Найдено {len(data)} записей. Файл: {output_file}")


if __name__ == "__main__":
    parse_content_to_excel(DOCX_FILE)
