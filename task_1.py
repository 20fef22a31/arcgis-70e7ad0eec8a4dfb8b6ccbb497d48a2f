# SIGNATURE: oldnum

import logging

import re
from openpyxl import load_workbook, Workbook

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

INPUT_FILE = "Вихідні дані.xlsx"
OUTPUT_FILE = "Результат.xlsx"

RE_DATE = re.compile(r"^Дата$", re.IGNORECASE)
RE_REGION = re.compile(r"^Область$", re.IGNORECASE)
RE_CITY = re.compile(r"^Місто$", re.IGNORECASE)
RE_LONG = re.compile(r"^long$", re.IGNORECASE)
RE_LAT = re.compile(r"^lat$", re.IGNORECASE)
RE_VALUE = re.compile(r"^Значення\s*(\d+)$", re.IGNORECASE)

logging.info(f"Завантаження файлу '{INPUT_FILE}'...")

wb_in = load_workbook(INPUT_FILE)
ws_in = wb_in.active

logging.info(f"Завантаження файлу '{OUTPUT_FILE}'...")
wb_out = Workbook()
ws_out = wb_out.active

header = [cell.value for cell in ws_in[1]]
ws_out.append(header)

col_date = col_region = col_city = col_long = col_lat = None
value_columns = []

logging.info(f"Пошук стовпців у файлі '{INPUT_FILE}'...")
for idx, name in enumerate(header):
    if not name: continue

    name = str(name).strip()

    if RE_DATE.match(name):
        col_date = idx
    elif RE_REGION.match(name):
        col_region = idx
    elif RE_CITY.match(name):
        col_city = idx
    elif RE_LONG.match(name):
        col_long = idx
    elif RE_LAT.match(name):
        col_lat = idx
    else:
        m = RE_VALUE.match(name)
        if m:
            value_columns.append((idx, int(m.group(1))))

value_columns.sort(key=lambda x: x[1])

logging.info(f"Перевірка обов'язкових стовпців у файлі '{INPUT_FILE}'...")
required_cols = [col_date, col_region, col_city, col_long, col_lat, value_columns]
for name, col in zip(["Дата", "Область", "Місто", "long", "lat", "Значення"], required_cols):
    if col is None:
        logging.error(f"Не визначено обов'язковий стовпець '{name}'")
        exit(1)


logging.info(f"Обробка рядків у файлі '{INPUT_FILE}'...")
for row in ws_in.iter_rows(min_row=2, values_only=True):

    values = []
    for idx, _ in value_columns:
        v = row[idx]
        values.append(int(v) if v else 0)

    max_count = max(values, default=0)
    if max_count == 0:
        continue

    for i in range(max_count):
        new_row = list(row)

        for (col_idx, _), original_value in zip(value_columns, values):
            new_row[col_idx] = 1 if i < original_value else 0

        ws_out.append(new_row)

wb_out.save(OUTPUT_FILE)
logging.info(f"Файл успішно збережено '{OUTPUT_FILE}'")
