import os
import sys
import openpyxl
from collections import defaultdict

DOWNLOADS_DIR = "downloads"

# --- аргумент: файл с BIN-ами ---
if len(sys.argv) < 2:
    print("Использование: python check_bins.py <файл_с_бинами.xlsx>")
    print("  Файл должен содержать BIN-ы (12-значные числа) в первом столбце.")
    sys.exit(1)

bins_file = sys.argv[1]
if not os.path.exists(bins_file):
    print(f"Файл не найден: {bins_file}")
    sys.exit(1)

# --- читаем BIN-ы ---
print(f"Читаю BIN-ы из {bins_file}...")
wb = openpyxl.load_workbook(bins_file, read_only=True)
ws = wb.active

expected_bins = set()
for row in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
    val = row[0]
    if val is not None:
        expected_bins.add(str(val).strip().zfill(12))

wb.close()
print(f"Всего BIN-ов в файле: {len(expected_bins)}")

# --- сканируем downloads/ ---
if not os.path.exists(DOWNLOADS_DIR):
    print(f"Папка '{DOWNLOADS_DIR}' не найдена.")
    sys.exit(1)

print(f"Сканирую папку {DOWNLOADS_DIR}/...")
files = os.listdir(DOWNLOADS_DIR)
print(f"Файлов в папке: {len(files)}")

# имя файла: <название>_<год>_<BIN>.xlsx
downloaded_bins = defaultdict(list)
skipped = 0
for fname in files:
    if not fname.endswith(".xlsx"):
        skipped += 1
        continue
    parts = fname.rsplit("_", 1)   # отрезаем BIN справа
    if len(parts) == 2:
        bin_part = parts[1].replace(".xlsx", "").strip()
        if bin_part.isdigit():
            downloaded_bins[bin_part.zfill(12)].append(fname)
        else:
            skipped += 1
    else:
        skipped += 1

print(f"Уникальных BIN-ов в downloads/: {len(downloaded_bins)}")
if skipped:
    print(f"Файлов с нераспознанным форматом имени: {skipped}")

# --- сравниваем ---
missing = expected_bins - set(downloaded_bins.keys())
extra   = set(downloaded_bins.keys()) - expected_bins

print("\n=== РЕЗУЛЬТАТ ===")
if not missing:
    print("Все BIN-ы присутствуют в downloads/")
else:
    print(f"Отсутствующих BIN-ов: {len(missing)}")

if extra:
    print(f"BIN-ов в downloads/ которых нет в списке: {len(extra)}")

# --- сохраняем отчёт ---
report_path = "bins_report.txt"
with open(report_path, "w", encoding="utf-8") as f:
    f.write(f"Ожидалось BIN-ов:      {len(expected_bins)}\n")
    f.write(f"Найдено в downloads/:  {len(downloaded_bins)}\n")
    f.write(f"Отсутствует:           {len(missing)}\n")
    f.write(f"Лишних (не в списке):  {len(extra)}\n\n")

    if missing:
        f.write("=== ОТСУТСТВУЮЩИЕ BIN-ы ===\n")
        for b in sorted(missing):
            f.write(b + "\n")

    if extra:
        f.write("\n=== ЛИШНИЕ BIN-ы (есть в downloads/, нет в списке) ===\n")
        for b in sorted(extra):
            f.write(b + "\n")

print(f"Полный отчёт сохранён: {report_path}")
