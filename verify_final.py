import pandas as pd
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
excel_files = list(Path("D:/projects/1c-tilda-sync/data").glob("*ФИНАЛ.xlsx"))
df = pd.read_excel(excel_files[0])

print("=== ПРОВЕРКА ДУБЛЕЙ ===")
codes = df[df["Код 1С"].notna() & (df["Код 1С"] != "")]["Код 1С"]
print(f"Дубликатов кодов: {codes.duplicated().sum()}")

print("\n=== ПРОВЕРКА ВКУСОВ И БРЕНДОВ ===")
for p in ["sangaria", "candy", "fanta", "масаго", "креветки в"]:
    sub = df[df["Товар на сайте"].str.lower().str.contains(p, na=False)]
    print(f"\n--- {p} ---")
    for idx, r in sub.iterrows():
        print(f"[{r['Статус']}] '{r['Товар на сайте']}' ===> '{r['Товар в 1С']}' [{r['Код 1С']}]")

print("\n=== В 1С ВРУЧНУЮ (выборочно 15 строк) ===")
manual_df = df[df["Статус"] == "В 1С вручную / Не найдено"]
for idx, r in manual_df.head(15).iterrows():
    print(f"- '{r['Товар на сайте']}' ({r['Цена на сайте (руб)']}р)")
