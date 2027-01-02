# 1C:Retail ↔ Tilda Commerce Catalog Sync (CommerceML 2.0)

Production Python pipeline for matching heterogeneous product catalogs between **1C:Retail 2.3** and **Tilda Commerce** without duplicating SKUs or overwriting storefront media and SEO metadata.

## Problem
In live retail setups where 1C and Tilda were maintained independently, product titles, SKUs, and internal IDs do not match. Standard CommerceML imports either create duplicate product cards or overwrite curated storefront descriptions and photos.

## Solution & Architecture
- **CommerceML 2.0 XML Parser (`parse_commerceml.py`):** Extracts nomenclature, GUIDs, prices, and stock levels from 1C exports.
- **Fuzzy & Attribute-Based Matching (`smart_match_v3_perfect.py`):** Matches products across catalogs using text normalization, word-stem analysis, product weight/volume extraction, and price proximity.
- **Safe GUID Import & Verification (`generate_guid_import.py`, `verify_final.py`):** Generates non-destructive update payloads (prices & stock only) and Excel reconciliation reports for manager sign-off.

## Results (Production Case)
- Matched **604 of 627** active storefront positions (**>96% coverage**) from a ~900-SKU 1C database.
- Eliminated manual Excel price/stock transfers and prevented catalog duplication.

## Tech Stack
- Python 3.12+
- XML / CommerceML 2.0, CSV, `openpyxl`

## Author & Implementation
- **Ярослав Карлов** — [YourBizSolution](https://yourbizsolution.ru)
- Разбор услуги и схемы обмена 1С ↔ Tilda: [sync.yourbizsolution.ru/1c-tilda](https://sync.yourbizsolution.ru/1c-tilda)
- Связь в Telegram: [@prodyuark](https://t.me/prodyuark) · Email: hello@yourbizsolution.ru
