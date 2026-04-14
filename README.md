# Nova Poshta Ukraine - Divisions Export

Скрипт завантажує актуальний список **усіх відділень Нової Пошти на території України** з офіційного API та зберігає дані у відформатований Excel-файл.

---

## Що робить скрипт

1. Запитує актуальне посилання на архів даних через `api.novapost.com/divisions/versions`.
2. Завантажує та розпаковує `.json.gz`-архів.
3. Фільтрує тільки українські відділення (`countryCode == "UA"`).
4. Формує таблицю з колонками.
5. Зберігає результат у `nova_poshta_ukraine.xlsx`.

**Результат:** ~51 000 рядків з актуальними відділеннями України.

---

## Вимоги

- Бібліотеки:

```bash
pip install requests pandas openpyxl
```

---

## Запуск

```bash
python nova_poshta_divisions_export.py
```

Скрипт створює файл Excel з наявною інформацією.

---

## Джерело даних

Офіційне публічне API Нової Пошти:
- Версії архівів: `https://api.novapost.com/divisions/versions`
- Архів даних: `https://api-cdn.novapost.com/dictionary/divisions/mobile/full/uk/base.json.gz`
