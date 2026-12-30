import xml.etree.ElementTree as ET
import pandas as pd
import sys

import_xml = r'C:\Users\Ярослав\.gemini\antigravity\brain\60f0f3f6-70de-4126-940f-0b5d79a18571\.user_uploaded\media_1794388743076_d16dc045.xml'
offers_xml = r'C:\Users\Ярослав\.gemini\antigravity\brain\60f0f3f6-70de-4126-940f-0b5d79a18571\.user_uploaded\media_1794388534558_f4169138.xml'

tree = ET.parse(import_xml)
root = tree.getroot()
ns = root.tag.split('}')[0] + '}' if '}' in root.tag else ''

products = root.findall(f'.//{ns}Товар')
print(f"Total products in import0_1.xml: {len(products)}")

items_1c = []
for p in products:
    item = {}
    for c in p:
        tag = c.tag.replace(ns, '')
        item[tag] = c.text
    # Also check ЗначенияРеквизитов if exists
    props = p.findall(f'.//{ns}ЗначенияРеквизитов/{ns}ЗначениеРеквизита')
    for prop in props:
        name_elem = prop.find(f'{ns}Наименование')
        val_elem = prop.find(f'{ns}Значение')
        if name_elem is not None and val_elem is not None:
            item[f"Реквизит_{name_elem.text}"] = val_elem.text
    items_1c.append(item)

df_1c = pd.DataFrame(items_1c)
print("1C XML Columns:", list(df_1c.columns))

# Let's inspect first 5 items
for i in range(min(5, len(df_1c))):
    row = df_1c.iloc[i]
    print(f"\nItem {i}:")
    for col in df_1c.columns:
        if pd.notna(row[col]) and row[col]:
            print(f"  {col}: {row[col]}")

# Check offers
tree_off = ET.parse(offers_xml)
root_off = tree_off.getroot()
ns_off = root_off.tag.split('}')[0] + '}' if '}' in root_off.tag else ''
offers = root_off.findall(f'.//{ns_off}Предложение')
print(f"\nTotal offers in offers0_1.xml: {len(offers)}")
if offers:
    off_sample = offers[0]
    print("Offer 0:")
    for c in off_sample:
        print(f"  {c.tag.replace(ns_off, '')}: {c.text}")
