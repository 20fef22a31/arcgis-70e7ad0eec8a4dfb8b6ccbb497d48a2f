# SIGNATURE: oldnum

import logging

import re
from openpyxl import load_workbook

from arcgis.gis import GIS
from arcgis.features import Feature
from arcgis.geometry import Point

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

INPUT_FILE = "Результат.xlsx"
LAYER_ID = "70e7ad0eec8a4dfb8b6ccbb497d48a2f"

RE_DATE = re.compile(r"^Дата$", re.IGNORECASE)
RE_REGION = re.compile(r"^Область$", re.IGNORECASE)
RE_CITY = re.compile(r"^Місто$", re.IGNORECASE)
RE_LONG = re.compile(r"^long$", re.IGNORECASE)
RE_LAT = re.compile(r"^lat$", re.IGNORECASE)
RE_VALUE = re.compile(r"^Значення\s*(\d+)$", re.IGNORECASE)

logging.info(f"Завантаження файлу '{INPUT_FILE}'...")
wb = load_workbook(INPUT_FILE)
ws = wb.active

header = [cell.value for cell in ws[1]]

col_date = col_region = col_city = col_long = col_lat = None
value_columns = []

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

logging.info("Підключення до ArcGIS Online...")

gis = GIS()
item = gis.content.get(LAYER_ID)
layer = item.layers[0]

logging.info(f"Назва активного шару '{layer.properties.name}'")

features = []

for row in ws.iter_rows(min_row=2, values_only=True):
    date = row[col_date]
    region = row[col_region]
    city = row[col_city]
    long = row[col_long]
    lat = row[col_lat]

    if not long or not lat:
        logging.warning(f"Пропуск рядка через відсутність координат '{row}'")
        continue
    
    attrs = {
        "date_1": date,
        "Область": region,
        "city": city,
        "Long": long,
        "Lat": lat
    }

    for idx, num in value_columns:
        val = row[idx] if row[idx] else 0
        attrs[f"value_{num}"] = val
    
    geom = Point({"x": long, "y": lat, "spatialReference": {"wkid": 4326}})
    features.append(Feature(attributes=attrs, geometry=geom))

logging.info(f"Підготовлено '{len(features)}' об'єктів для завантаження")

if features:
    logging.info("Додавання об'єктів у Feature Layer...")
    layer.edit_features(adds=features)
    logging.info("Дані успішно додані у Feature Layer")
else:
    logging.warning("Немає даних для додавання")
