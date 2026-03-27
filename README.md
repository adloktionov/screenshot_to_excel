# Screenshot OCR Pipeline

Скрипт обрабатывает скриншоты из папки и делает:

- таблицы в `Excel (.xlsx)` и `CSV`;
- текст в `Word (.docx)`;
- при смешанном содержимом сохраняет и таблицы, и Word;
- создает `report_YYYY-MM-DD_HH-MM-SS.txt` в папке со скриншотами.

## 1) Установка

```powershell
python -m pip install -r requirements.txt
```

## 2) Подготовка

Создайте папку со скриншотами, например:

```text
screenshot_pipeline_project/
  input_screenshots/
    1.png
    2.jpg
```

## 3) Запуск

```powershell
python run_pipeline.py --input-dir input_screenshots
```

## 4) Результат

В `input_screenshots` при каждом запуске создается новая папка:

`YYYY-MM-DD_HH-MM-SS_<имя_первого_скриншота>`

Внутри:

- подпапка на каждый скриншот;
- `*.xlsx` + `*_table_*.csv`, если найдены таблицы;
- `*.docx`, если есть текст (или если нет данных, как fallback).

Плюс рядом создается отдельный `report_*.txt` с путями всех файлов.
