import os
import time
import openpyxl
import requests
from urllib.parse import urlparse, unquote
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock

EXCEL_FILE = "bin_financial.xlsx"
OUTPUT_DIR = "downloads"
MAX_WORKERS = 10
TIMEOUT = 30

os.makedirs(OUTPUT_DIR, exist_ok=True)

print("Читаю Excel...")
wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True)
ws = wb.active

urls = []
for row in ws.iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):
    url = row[0]
    if url and str(url).startswith("http"):
        urls.append(str(url).strip())

wb.close()
print(f"Найдено ссылок: {len(urls)}")

lock = Lock()
done = 0
errors = []

def download(url):
    try:
        parsed = urlparse(url)
        filename = unquote(parsed.path.split("/")[-1], encoding="utf-8")
        dest = os.path.join(OUTPUT_DIR, filename)

        if os.path.exists(dest):
            return "skip"

        resp = requests.get(url, timeout=TIMEOUT, stream=True)
        resp.raise_for_status()

        with open(dest, "wb") as f:
            for chunk in resp.iter_content(chunk_size=65536):
                f.write(chunk)
        return "ok"
    except Exception as e:
        return f"ERR: {e}"

start = time.time()

with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
    futures = {pool.submit(download, url): url for url in urls}
    for future in as_completed(futures):
        url = futures[future]
        result = future.result()
        with lock:
            done += 1
            if result.startswith("ERR"):
                errors.append((url, result))
            if done % 100 == 0 or done == len(urls):
                elapsed = time.time() - start
                speed = done / elapsed if elapsed > 0 else 0
                remaining = (len(urls) - done) / speed if speed > 0 else 0
                print(f"[{done}/{len(urls)}] {speed:.1f} файл/с | осталось ~{remaining/60:.1f} мин | ошибок: {len(errors)}")

if errors:
    with open("errors.txt", "w", encoding="utf-8") as f:
        for url, err in errors:
            f.write(f"{err}\t{url}\n")
    print(f"\nОшибок: {len(errors)} — записано в errors.txt")

print(f"\nГотово. Скачано в папку: {OUTPUT_DIR}/")
