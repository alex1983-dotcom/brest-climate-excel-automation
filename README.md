![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-2.0+-150458?style=for-the-badge&logo=pandas&logoColor=white)
![xlwings](https://img.shields.io/badge/xlwings-0.30+-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-2021-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-yellow?style=for-the-badge)

# 🌦️ Brest Climate & Excel Automation

Автоматизированный **ETL-конвейер** и генератор инженерно-аналитического дашборда в **Microsoft Excel 2021** на основе реальных архивных метеоданных по городу Брест (Беларусь) из открытого научного API [Open-Meteo](https://open-meteo.com).

## 📊 Итоговые таблицы (KPI и помесячная сводка)
![Таблицы KPI и помесячная сводка](assets/dashboard_tables.png)

## 📈 Визуализация температуры и осадков
![Графики температуры и осадков](assets/dashboard_charts.png)

---

## 🎯 Цель проекта

Продемонстрировать практическую интеграцию **Python (`pandas`)** и живого экземпляра **Excel (`xlwings`)** для решения задач инженерной и климатической аналитики:
- Автоматический сбор и очистка сырых данных без ручного вмешательства.
- Вынесение тяжелой обработки данных на уровень Python, а визуализации и аудита расчетов — в привычную среду Excel.
- Программное управление объектной моделью Excel (`App` → `Book` → `Sheet` → `Range`), запись динамических формул, стилей и диаграмм.

---

## ⚙️ Архитектура решения (ETL-пайплайн)

1. **Extract (Извлечение данных):**
   - Запрос ежедневных метеорологических показателей за 2025 год по координатам г. Брест (`52.0976° с.ш., 23.7340° в.д.`) в формате CSV.
   - Сохранение исходного датасета в `data/raw_brest_weather_2025.csv` для воспроизводимости результатов.
2. **Transform (Обработка и обогащение в `pandas`):**
   - Очистка технических строк метаданных (`skiprows=2`).
   - Приведение типов дат и извлечение календарных признаков.
   - Расчет инженерных показателей: среднесуточная температура $(T_{\text{ср}})$, суточная амплитуда температур $(\Delta T = T_{\max} - T_{\min})$ и классификация дней по наличию осадков (> 0.5 мм).
3. **Load & Automate (Генерация отчета в `xlwings`):**
   - Выгрузка очищенной базы данных (365 записей) на отдельный лист книги.
   - Формирование сводного дашборда с живыми формулами Excel (`MAX`, `MIN`, `AVERAGE`, `SUM`, `AVERAGEIF`, `MAXIFS`, `MINIFS`, `SUMIF`, `COUNTIFS`).
   - Программное оформление таблиц через свойства `xlwings` и COM-интерфейс `.api` (цвета RGB, шрифты, числовые форматы, границы).
   - Построение двух климатических диаграмм (температурный режим и распределение осадков по месяцам).

---

## 📂 Структура репозитория

```text
brest-climate-excel-automation/
├── data/
│   ├── raw_brest_weather_2025.csv          # Исходная выгрузка метеоархива Open-Meteo
│   └── clean_brest_weather_2025.csv        # Очищенный и обогащенный датасет
├── notebooks/
│   ├── 01_etl_and_excel_export.ipynb       # Этап 1: Загрузка CSV, очистка в pandas, экспорт в Excel
│   └── 02_excel_formulas_styling_charts.ipynb # Этап 2: Формулы Excel, дизайн таблиц и графики
├── output/
│   └── Brest_Climate_Dashboard_2025.xlsx   # Итоговый аналитический отчет Excel 2021
├── .gitignore
├── requirements.txt
└── README.md
```

---

## 🛠️ Установка и запуск

### Требования к окружению
- **Системные требования:** ОС Windows и установленный настольный Microsoft Excel 2019 или новее (включая Excel 2021, 2024 и Microsoft 365 — требуется для работы COM-интерфейса `xlwings` и поддержки функций `MAXIFS`/`MINIFS`).

- **Python 3.10+**.

### Пошаговая инструкция

1. Клонируйте репозиторий и перейдите в директорию проекта:

```bash
git clone https://github.com
cd brest-climate-excel-automation
```

2. Создайте и активируйте виртуальное окружение:

```bash
python -m venv .venv
.venv\Scripts\activate
```

3. Установите необходимые библиотеки:

```bash
pip install -r requirements.txt
```

4. Запустите Jupyter и поочередно выполните все ячейки в блокнотах:
   - `notebooks/01_etl_and_excel_export.ipynb`
   - `notebooks/02_excel_formulas_styling_charts.ipynb`

---

## 💻 Пример программной автоматизации (`xlwings`)

Фрагмент кода, демонстрирующий запись динамических формул и стилизацию диапазонов через COM API:

```python
# Динамическая запись формул условного расчета по месяцам
row_formulas = [
    idx,
    month_name,
    f"=AVERAGEIF(База_Метеоданных!$F$2:$F${last_row}, B{r}, База_Метеоданных!$H$2:$H${last_row})",
    f"=MAXIFS(База_Метеоданных!$B$2:$B${last_row}, База_Метеоданных!$F$2:$F${last_row}, B{r})",
    f"=MINIFS(База_Метеоданных!$C$2:$C${last_row}, База_Метеоданных!$F$2:$F${last_row}, B{r})",
    f"=SUMIF(База_Метеоданных!$F$2:$F${last_row}, B{r}, База_Метеоданных!$D$2:$D${last_row})",
]

# Оформление шапки таблицы через свойства xlwings
hdr = sheet_dash.range("B14:H14")
hdr.color = (31, 78, 120)
hdr.font.color = (255, 255, 255)
hdr.font.bold = True
```

---

## 📊 Структура итогового отчета (`Brest_Climate_Dashboard_2025.xlsx`)

| Лист книги | Назначение | Ключевые элементы |
| :--- | :--- | :--- |
| **`Дашборд_Климат`** | Управленческая и инженерная сводка | Блок годовых KPI, сводная таблица по 12 месяцам на живых формулах, 2 климатических графика |
| **`База_Метеоданных`** | Очищенный массив наблюдений | 365 ежедневных записей (температура, осадки, скорость ветра, суточная амплитуда) |

---

## 👤 Автор

Разработано в рамках инженерно-аналитического портфолио по автоматизации работы с данными на Python и Excel.
