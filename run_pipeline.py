from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from statistics import median
from typing import List
import numpy as np
import cv2
from docx import Document
from openpyxl import Workbook


SUPPORTED_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}


@dataclass
class ImageResult:
    image_path: Path
    tables_found: int
    has_text: bool
    excel_path: Path | None
    csv_paths: List[Path]
    word_path: Path | None


def sanitize_name(name: str) -> str:
    clean = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in name.strip())
    return clean.strip("_") or "item"


def list_images(input_dir: Path) -> List[Path]:
    files = [p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS]
    return sorted(files, key=lambda p: p.name.lower())


def read_ocr_boxes(image_path: Path):
    import easyocr

    reader = easyocr.Reader(["ru", "en"], gpu=False, verbose=False)
    image = load_image_unicode_path(image_path)
    if image is None:
        raise RuntimeError(f"Не удалось прочитать изображение: {image_path}")
    results = reader.readtext(image, detail=1, paragraph=False)
    boxes = []
    for item in results:
        # item format: (bbox, text, conf)
        bbox, text, conf = item
        text = str(text).strip()
        if not text:
            continue
        xs = [p[0] for p in bbox]
        ys = [p[1] for p in bbox]
        x1, x2 = min(xs), max(xs)
        y1, y2 = min(ys), max(ys)
        boxes.append(
            {
                "text": text,
                "conf": float(conf),
                "x1": float(x1),
                "x2": float(x2),
                "y1": float(y1),
                "y2": float(y2),
                "xc": float((x1 + x2) / 2),
                "yc": float((y1 + y2) / 2),
                "w": float(x2 - x1),
                "h": float(y2 - y1),
            }
        )
    return boxes


def extract_tables_from_boxes(boxes: List[dict]) -> List[List[List[str]]]:
    if not boxes:
        return []

    confident = [b for b in boxes if b["conf"] >= 0.25]
    if not confident:
        return []

    h_med = median([b["h"] for b in confident])
    row_threshold = max(10.0, h_med * 0.8)

    # 1) cluster OCR boxes into text rows by Y coordinate
    rows: List[dict] = []
    for box in sorted(confident, key=lambda b: b["yc"]):
        placed = False
        for row in rows:
            if abs(box["yc"] - row["yc"]) <= row_threshold:
                row["items"].append(box)
                row["yc"] = sum(i["yc"] for i in row["items"]) / len(row["items"])
                placed = True
                break
        if not placed:
            rows.append({"yc": box["yc"], "items": [box]})

    row_cells = [sorted(r["items"], key=lambda b: b["x1"]) for r in rows]
    if len(row_cells) < 2:
        return []

    cols_per_row = [len(r) for r in row_cells]
    if sum(1 for c in cols_per_row if c >= 2) < 2:
        return []

    w_med = median([b["w"] for b in confident])
    col_threshold = max(16.0, w_med * 0.9)

    # 2) infer global column centers
    col_centers: List[float] = []
    for row in row_cells:
        for cell in row:
            x = cell["xc"]
            matched_idx = None
            for idx, center in enumerate(col_centers):
                if abs(x - center) <= col_threshold:
                    matched_idx = idx
                    break
            if matched_idx is None:
                col_centers.append(x)
            else:
                col_centers[matched_idx] = (col_centers[matched_idx] + x) / 2
    col_centers.sort()

    if len(col_centers) < 2:
        return []

    # 3) build a matrix [row][col]
    matrix: List[List[str]] = []
    for row in row_cells:
        row_values = [""] * len(col_centers)
        for cell in row:
            nearest_col = min(range(len(col_centers)), key=lambda i: abs(cell["xc"] - col_centers[i]))
            if row_values[nearest_col]:
                row_values[nearest_col] = f"{row_values[nearest_col]} {cell['text']}"
            else:
                row_values[nearest_col] = cell["text"]
        matrix.append(row_values)

    # Keep only rows that look like table rows
    non_empty_rows = [r for r in matrix if sum(1 for c in r if str(c).strip()) >= 2]
    if len(non_empty_rows) < 2:
        return []

    return [non_empty_rows]


def extract_text(image_path: Path) -> str:
    import easyocr

    reader = easyocr.Reader(["ru", "en"], gpu=False, verbose=False)
    image = load_image_unicode_path(image_path)
    if image is None:
        raise RuntimeError(f"Не удалось прочитать изображение: {image_path}")
    lines = reader.readtext(image, detail=0, paragraph=True)
    text = "\n".join(line.strip() for line in lines if str(line).strip())
    return text.strip()


def load_image_unicode_path(image_path: Path):
    # cv2.imread can fail on Windows paths with Cyrillic characters.
    # np.fromfile + cv2.imdecode works reliably for such paths.
    try:
        data = np.fromfile(str(image_path), dtype=np.uint8)
        if data.size == 0:
            return None
        img = cv2.imdecode(data, cv2.IMREAD_COLOR)
        return img
    except Exception:
        return None


def write_excel(output_path: Path, tables: List[List[List[str]]]) -> None:
    wb = Workbook()
    ws = wb.active
    wb.remove(ws)
    if not tables:
        ws = wb.create_sheet("NoTables")
        ws.append(["No tables were detected"])
    else:
        for idx, matrix in enumerate(tables, start=1):
            ws = wb.create_sheet(f"table_{idx}")
            if not matrix:
                ws.append(["Empty table"])
                continue
            for row in matrix:
                ws.append(row)
    wb.save(output_path)


def write_csvs(base_dir: Path, image_stem: str, tables: List[List[List[str]]]) -> List[Path]:
    csv_paths: List[Path] = []
    for idx, matrix in enumerate(tables, start=1):
        csv_path = base_dir / f"{image_stem}_table_{idx}.csv"
        with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            for row in matrix:
                writer.writerow(row)
        csv_paths.append(csv_path)
    return csv_paths


def write_word(output_path: Path, image_name: str, text: str, tables: List[List[List[str]]]) -> None:
    doc = Document()
    doc.add_heading(f"Распознавание: {image_name}", level=1)
    if text:
        doc.add_paragraph(text)
    else:
        doc.add_paragraph("Текст не обнаружен.")

    if tables:
        doc.add_heading("Таблицы", level=2)
        for idx, matrix in enumerate(tables, start=1):
            doc.add_paragraph(f"Таблица {idx}")
            if not matrix:
                doc.add_paragraph("(пустая таблица)")
                continue
            table = doc.add_table(rows=len(matrix), cols=max(len(r) for r in matrix))
            for r, row in enumerate(matrix):
                for c, value in enumerate(row):
                    table.cell(r, c).text = str(value)

    doc.save(output_path)


def decide_has_text(full_text: str, tables: List[List[List[str]]]) -> bool:
    if not full_text:
        return False
    if not tables:
        return True

    table_cells = []
    for matrix in tables:
        for row in matrix:
            for cell in row:
                value = str(cell).strip()
                if value:
                    table_cells.append(value.lower())

    cleaned_text = full_text.lower()
    matched = sum(1 for cell in table_cells if cell and cell in cleaned_text)
    # If OCR text mostly equals table cells, likely no standalone paragraph text.
    return matched < max(3, int(len(table_cells) * 0.8))


def process_image(image_path: Path, output_dir: Path) -> ImageResult:
    image_stem = sanitize_name(image_path.stem)
    item_dir = output_dir / image_stem
    item_dir.mkdir(parents=True, exist_ok=True)

    try:
        ocr_boxes = read_ocr_boxes(image_path)
        table_matrices = extract_tables_from_boxes(ocr_boxes)
    except Exception:
        ocr_boxes = []
        table_matrices = []

    try:
        text = extract_text(image_path)
    except Exception:
        text = ""
    has_text = decide_has_text(text, table_matrices)

    excel_path = None
    csv_paths: List[Path] = []
    word_path = None

    if table_matrices:
        excel_path = item_dir / f"{image_stem}.xlsx"
        write_excel(excel_path, table_matrices)
        csv_paths = write_csvs(item_dir, image_stem, table_matrices)

    if has_text or (table_matrices and text):
        word_path = item_dir / f"{image_stem}.docx"
        write_word(word_path, image_path.name, text, table_matrices)

    if not table_matrices and not text:
        # Fallback Word file so each image always has an artifact.
        word_path = item_dir / f"{image_stem}.docx"
        write_word(
            word_path,
            image_path.name,
            "Не удалось распознать данные (возможно, файл изображения поврежден или недоступен).",
            [],
        )

    return ImageResult(
        image_path=image_path,
        tables_found=len(table_matrices),
        has_text=bool(text),
        excel_path=excel_path,
        csv_paths=csv_paths,
        word_path=word_path,
    )


def write_report(report_path: Path, run_dir: Path, results: List[ImageResult]) -> None:
    lines: List[str] = []
    lines.append("OCR pipeline report")
    lines.append(f"Run directory: {run_dir}")
    lines.append(f"Created at: {datetime.now().isoformat(timespec='seconds')}")
    lines.append("")

    for result in results:
        lines.append(f"Image: {result.image_path}")
        lines.append(f"Tables found: {result.tables_found}")
        lines.append(f"Text found: {'yes' if result.has_text else 'no'}")
        lines.append(f"Excel: {result.excel_path if result.excel_path else '-'}")
        if result.csv_paths:
            lines.append("CSV files:")
            for p in result.csv_paths:
                lines.append(f"  - {p}")
        else:
            lines.append("CSV files: -")
        lines.append(f"Word: {result.word_path if result.word_path else '-'}")
        lines.append("-" * 80)

    report_path.write_text("\n".join(lines), encoding="utf-8")


def ensure_dependencies() -> None:
    # Explicit imports so user gets clear error right after start.
    __import__("easyocr")
    __import__("cv2")
    __import__("docx")
    __import__("openpyxl")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Сканирует папку со скриншотами, извлекает таблицы/текст и сохраняет в Excel/CSV/Word."
    )
    parser.add_argument(
        "--input-dir",
        type=str,
        default="input_screenshots",
        help="Папка со скриншотами.",
    )
    args = parser.parse_args()

    ensure_dependencies()

    input_dir = Path(args.input_dir).resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        raise FileNotFoundError(f"Папка не найдена: {input_dir}")

    images = list_images(input_dir)
    if not images:
        raise RuntimeError(f"В папке нет изображений: {input_dir}")

    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    run_name = f"{stamp}_{sanitize_name(images[0].stem)}"
    run_dir = input_dir / run_name
    run_dir.mkdir(parents=True, exist_ok=True)

    results: List[ImageResult] = []
    for image_path in images:
        result = process_image(image_path, run_dir)
        results.append(result)

    report_path = input_dir / f"report_{stamp}.txt"
    write_report(report_path, run_dir, results)

    print(f"Done. Output folder: {run_dir}")
    print(f"Report: {report_path}")


if __name__ == "__main__":
    main()
