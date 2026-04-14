import requests
import gzip
import json
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment


print("Крок 1: Отримуємо посилання на архів...")
resp = requests.get(
    "https://api.novapost.com/divisions/versions",
    headers={"Accept-Language": "uk"},
    timeout=30
)
resp.raise_for_status()
versions = resp.json()
archive_url = versions["base_version"]["url"]
print(f"  Архів: {archive_url}")


print("Крок 2: Завантажуємо архів (може зайняти хвилину)...")
gz_resp = requests.get(archive_url, timeout=120)
gz_resp.raise_for_status()
data = json.loads(gzip.decompress(gz_resp.content))


if isinstance(data, dict):
    print(f"  Структура відповіді (ключі): {list(data.keys())}")
    
    for key, val in data.items():
        if isinstance(val, list):
            data = val
            print(f"  Використовуємо ключ: '{key}'")
            break
    else:
       
        raise ValueError(f"Не знайдено список відділень у відповіді. Ключі: {list(data.keys())}")

print(f"  Всього відділень у архіві: {len(data)}")


print("Крок 3: Фільтруємо по Україні (UA)...")
ua_divisions = [d for d in data if d.get("countryCode") == "UA"]
print(f"  Відділень в Україні: {len(ua_divisions)}")


print("Крок 4: Формуємо таблицю...")

DAY_MAP = {
    "monday": "Пн", "tuesday": "Вт", "wednesday": "Ср",
    "thursday": "Чт", "friday": "Пт", "saturday": "Сб", "sunday": "Нд"
}

rows = []
for d in ua_divisions:
    settlement = d.get("settlement") or {}
    region     = settlement.get("region") or {}
    parent     = region.get("parent") or {}

    sched = {}
    for entry in d.get("workSchedule") or []:
        day_ua = DAY_MAP.get(entry.get("day", "").lower(), entry.get("day",""))
        sched[day_ua] = f"{entry.get('from','')}–{entry.get('to','')}"

    rows.append({
        "ID":               d.get("id", ""),
        "Номер":            d.get("number", ""),
        "Назва":            d.get("name", ""),
        "Коротка назва":    d.get("shortName", ""),
        "Категорія":        d.get("divisionCategory", ""),
        "Статус":           d.get("status", ""),
        "Адреса":           d.get("address", ""),
        "Місто":            settlement.get("name", ""),
        "Район":            region.get("name", ""),
        "Область":          parent.get("name", ""),
        "Широта":           d.get("latitude", ""),
        "Довгота":          d.get("longitude", ""),
        "Пн":               sched.get("Пн", ""),
        "Вт":               sched.get("Вт", ""),
        "Ср":               sched.get("Ср", ""),
        "Чт":               sched.get("Чт", ""),
        "Пт":               sched.get("Пт", ""),
        "Сб":               sched.get("Сб", ""),
        "Нд":               sched.get("Нд", ""),
    })

df = pd.DataFrame(rows)


print("Крок 5: Зберігаємо в Excel...")
output_file = "nova_poshta_ukraine.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Відділення UA")
    ws = writer.sheets["Відділення UA"]

    col_widths = [8, 10, 40, 30, 16, 12, 50, 20, 25, 25, 10, 10,
                  16, 16, 16, 16, 16, 16, 16]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    for cell in ws[1]:
        cell.font      = Font(bold=True, color="FFFFFF")
        cell.fill      = PatternFill("solid", start_color="005BBB")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

print(f"\nГотово! Файл збережено: {output_file}")
print(f"Рядків у таблиці: {len(df)}")
