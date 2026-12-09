# -*- coding: utf-8 -*-
"""
Тема 16. Автоматизація роботи з Excel за допомогою Python.
Практичне заняття: завантаження, перегляд та збереження Excel-даних
за допомогою бібліотек pandas та openpyxl.
"""
import pandas as pd
import openpyxl

# --- Підготовка вихідних даних (імітація "сирого" облікового файлу) ---
data = {
    "ID": list(range(1, 13)),
    "Товар": ["Монітор", "Клавіатура", "Миша", "Ноутбук", "Принтер",
              "Сканер", "Веб-камера", "Навушники", "Флешка", "Роутер",
              "Колонки", "Кабель HDMI"],
    "Кількість": [12, 30, 25, 5, None, 8, 15, None, 50, 10, 7, None],
    "Ціна": [4200.0, 350.0, 220.0, 24500.0, 3800.0, None, 450.0, 600.0,
             180.0, None, 950.0, 150.0],
}
df_source = pd.DataFrame(data)
df_source.to_excel("warehouse_raw.xlsx", index=False, sheet_name="Склад")
print("Файл warehouse_raw.xlsx створено. Розмір таблиці:", df_source.shape)

# === Завдання 1. Завантаження даних iз файлiв Excel у pandas DataFrame ===
df = pd.read_excel("warehouse_raw.xlsx", sheet_name="Склад")
print("\n=== Завдання 1 ===")
print("Дані успішно завантажено. Тип об'єкта:", type(df))
print("Кількість рядків:", len(df), "| Кількість стовпців:", len(df.columns))

# --- Вправа 2. Перші 10 рядків даних ---
print("\n=== Вправа 2. df.head(10) ===")
print(df.head(10).to_string(index=False))

# === Завдання 2. Використання openpyxl для вiдкриття та перегляду даних ===
print("\n=== Завдання 2. openpyxl ===")
wb = openpyxl.load_workbook("warehouse_raw.xlsx")
ws = wb["Склад"]
print("Активний лист:", ws.title, "| Розмірність:", ws.dimensions)
for row in ws.iter_rows(min_row=1, max_row=6, values_only=True):
    print(" ", row)

# --- Перевірка пропущених значень ---
print("\n=== Пропущені значення (до обробки) ===")
print(df.isna().sum().to_string())

# --- Вправа 3. Заміна пропущених значень середнім значенням по стовпцю ---
print("\n=== Вправа 3. Заміна NaN середнім значенням ===")
for col in ["Кількість", "Ціна"]:
    mean_val = round(df[col].mean(), 2)
    print(f"Середнє значення стовпця '{col}':", mean_val)
    df[col] = df[col].fillna(mean_val)

print("\nДані після заміни пропущених значень:")
print(df.to_string(index=False))

# === Завдання 3 / Вправа 4. Збереження оброблених даних назад у Excel ===
print("\n=== Завдання 3 / Вправа 4. Збереження у новий Excel-файл ===")
with pd.ExcelWriter("warehouse_processed.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Обробленi_данi")
print("Оброблені дані збережено у файл warehouse_processed.xlsx.")

# Перевірка збереженого файлу
check = pd.read_excel("warehouse_processed.xlsx", sheet_name="Обробленi_данi")
print("Перевірка (кількість NaN у збереженому файлі):", check.isna().sum().sum())
