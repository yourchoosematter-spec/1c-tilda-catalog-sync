import pandas as pd
import xml.etree.ElementTree as ET

# Load files
import_xml = r'C:\Users\Ярослав\.gemini\antigravity\brain\60f0f3f6-70de-4126-940f-0b5d79a18571\.user_uploaded\media_1794388743076_d16dc045.xml'
tilda_orig_csv = r'D:\projects\1c-tilda-sync\data\tilda_clean_20261110.csv'
approved_csv = r'D:\projects\1c-tilda-sync\data\client_approved_20261111.csv'

# Parse 1C XML for Code -> GUID mapping
tree = ET.parse(import_xml)
root = tree.getroot()
ns = root.tag.split('}')[0] + '}' if '}' in root.tag else ''

rt_to_guid = {}
for p in root.findall(f'.//{ns}Товар'):
    guid = p.find(f'{ns}Ид').text if p.find(f'{ns}Ид') is not None else None
    for prop in p.findall(f'.//{ns}ЗначенияРеквизитов/{ns}ЗначениеРеквизита'):
        n = prop.find(f'{ns}Наименование')
        v = prop.find(f'{ns}Значение')
        if n is not None and v is not None and n.text == 'Код':
            rt_to_guid[v.text] = guid
            break

print(f"Extracted {len(rt_to_guid)} RT- codes from 1C XML.")

# Map approved products: Title -> GUID
df_approved = pd.read_csv(approved_csv)
title_to_guid = {}
for idx, row in df_approved.iterrows():
    t = str(row['Товар на сайте']).strip()
    code = str(row['Код 1С']).strip() if pd.notna(row['Код 1С']) else ""
    if code in rt_to_guid:
        title_to_guid[t] = rt_to_guid[code]

print(f"Mapped {len(title_to_guid)} products to 1C GUIDs.")

# Load original Tilda export
df_tilda = pd.read_csv(tilda_orig_csv, sep=';', encoding='utf-8', dtype=str).fillna('')
print(f"Original Tilda rows: {len(df_tilda)}")

# Filter to ONLY the 588 active products as Irina requested
df_tilda['clean_title'] = df_tilda['Title'].astype(str).str.strip()
df_final = df_tilda[df_tilda['clean_title'].isin(title_to_guid)].copy()
print(f"Filtered active rows: {len(df_final)}")

# Assign 1C GUID to External ID
df_final['External ID'] = df_final['clean_title'].map(title_to_guid)
df_final.drop(columns=['clean_title'], inplace=True)

# Verify
assert len(df_final) == 588, f"Expected 588 rows, got {len(df_final)}"
assert df_final['External ID'].notna().all(), "Found null External ID"
assert (df_final['External ID'] != '').all(), "Found empty External ID"
assert len(df_final['External ID'].unique()) == 588, "Found duplicate External IDs!"

# Save to project repo and Downloads
output_repo = r'D:\projects\1c-tilda-sync\data\tilda_import_ready_FINAL.csv'
output_downloads = r'C:\Users\Ярослав\Downloads\tilda_import_ready_FINAL.csv'

df_final.to_csv(output_repo, sep=';', index=False, encoding='utf-8-sig')
df_final.to_csv(output_downloads, sep=';', index=False, encoding='utf-8-sig')

print(f"\nSUCCESS! Saved verified CSV with 588 1C GUIDs:")
print(f"  Repo: {output_repo}")
print(f"  Downloads: {output_downloads}")
