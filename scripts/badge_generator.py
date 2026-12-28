import os

# ==============================================================================
# ШПАРГАЛКА: КАК САМОСТОЯТЕЛЬНО ДОБАВИТЬ НОВЫЙ БЕЙДЖ (ИКОНКУ И ЦВЕТ)
# ==============================================================================
# Источник иконок и цветов: https://simpleicons.org
#
# Пошаговый алгоритм:
# 1. Зайди на сайт https://simpleicons.org и вбей в поиск технологию (напр. SQLAlchemy).
# 2. На карточке иконки возьми два параметра:
#    - Фирменный HEX-цвет (например, #D71F00 -> берем код D71F00 БЕЗ решетки #).
#    - Точное имя/slug (кликни по названию иконки, чтобы скопировать: sqlalchemy, postgresql, jupyter).
# 3. Подставь в шаблон:
#    f"![Название]({host}ТекстСлева-Версия-ЦВЕТ?style=for-the-badge&logo=ИМЯ_ИКОНКИ&logoColor=white)"
#    Пример:
#    f"![SQLAlchemy]({host}SQLAlchemy-2.0+-D71F00?style=for-the-badge&logo=sqlalchemy&logoColor=white)"
# ==============================================================================

# Определяем корневую папку проекта (на уровень выше папки scripts)
base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
readme_path = os.path.join(base_dir, "README.md")

host = "https://" + "img.shields.io" + "/badge/"
badges = [
    f"![Python]({host}Python-3.10+-3776AB?style=for-the-badge&logo=python&logoColor=white)",
    f"![pandas]({host}pandas-2.0+-150458?style=for-the-badge&logo=pandas&logoColor=white)",
    f"![xlwings]({host}xlwings-0.30+-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)",
    f"![Excel]({host}Excel-2021-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)",
    f"![License]({host}License-MIT-yellow?style=for-the-badge)"
]
new_block = "\n".join(badges)

# Если README.md уже есть в корне проекта — обновляем его, если нет — создаем
if os.path.exists(readme_path):
    with open(readme_path, "r", encoding="utf-8") as f:
        content = f.read()
    content = new_block + "\n\n" + content
else:
    content = new_block + "\n\n# 🌦️ Brest Climate & Excel Automation\n"

with open(readme_path, "w", encoding="utf-8") as f:
    f.write(content)

print(f"Готово! Рабочие бейджи записаны в: {readme_path}")
