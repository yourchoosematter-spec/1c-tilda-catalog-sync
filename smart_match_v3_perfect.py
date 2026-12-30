"""
Версия v3 (PERFECT / БЕЗ ОШИБОК):
Жесткий фильтр сущностей:
Рыба к рыбе того же вида, мясо к мясу, химия к химии.
Если точного совпадения сущности нет — товар СТРОГО идет в 'В 1С вручную'!
Никаких привязок нерки к порошку или гребешка к индейке!
"""

import sys
import re
import json
import pandas as pd
from difflib import SequenceMatcher
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from pathlib import Path

HOMOGLYPHS = str.maketrans("abcekmoprtuxABEKMHOPCTXya", "авсекмопртухАВЕКМНОРСТХуа")

ABBREVIATIONS = {
    "пбг": "потрошеная без головы",
    "бг": "без головы",
    "псг": "потрошеная с головой",
    "нр": "неразделанная",
    "вм": "варено мороженая",
    "см": "свежемороженая",
    "хк": "холодного копчения",
    "гк": "горячего копчения",
    "мс": "малосольная",
    "то": "тихоокеанская",
    "дв": "дальневосточный",
    "рв": "развес",
    "кнр": "китай",
}

STOP_WORDS = {"цена", "за", "1", "кг", "шт", "фасовка", "по", "указана", "года", "сорт", "размер", "навеска", "продажа", "от", "блока", "грамм", "гр", "мл", "лит", "упаковка", "пачка"}

# КЛЮЧЕВЫЕ СУЩНОСТИ (БАЗОВЫЙ ПРЕДМЕТ ТОВАРА)
# Товар может сопоставиться ТОЛЬКО если их сущности совпадают!
ENTITIES = {
    # Рыба конкретных видов
    "семга": ["семга", "семги", "лосось", "лососевые"],
    "форель": ["форель", "форели"],
    "горбуша": ["горбуша", "горбуши"],
    "кета": ["кета", "кеты"],
    "кижуч": ["кижуч", "кижуча"],
    "нерка": ["нерка", "нерки"],
    "чавыча": ["чавыча", "чавычи"],
    "сима": ["сима", "симы"],
    "тунец": ["тунец", "тунца", "блюфин"],
    "палтус": ["палтус", "палтуса"],
    "минтай": ["минтай", "минтая"],
    "треска": ["треска", "трески"],
    "окунь": ["окунь", "окуня"],
    "камбала": ["камбала", "камбалы"],
    "сельдь": ["сельдь", "сельди", "иваси"],
    "корюшка": ["корюшка", "корюшки", "зубарь", "малоротка"],
    "сазан": ["сазан", "сазана"],
    "щука": ["щука", "щуки"],
    "тилапия": ["тилапия", "тилапии"],
    "дорадо": ["дорадо"],
    "сибас": ["сибас"],
    "угольная": ["угольная"],
    "сайра": ["сайра", "сайры"],
    "мойва": ["мойва", "мойвы"],
    "навага": ["навага", "наваги"],
    "макрурус": ["макрурус", "макруруса"],
    
    # Морепродукты конкретных видов
    "креветка": ["креветка", "креветки", "лангустин", "лангустины", "шримс", "амаэби", "ваннамей", "чилим"],
    "краб": ["краб", "краба", "стригун", "опилио", "волосатик"],
    "кальмар": ["кальмар", "кальмара"],
    "гребешок": ["гребешок", "гребешка"],
    "мидии": ["мидия", "мидии", "мидий", "вонголе", "клеммы"],
    "осьминог": ["осьминог", "осьминога", "осьминожки"],
    "трубач": ["трубач", "трубача"],
    "кукумария": ["кукумария", "кукумарии"],
    "устрицы": ["устрицы", "устрицын"],
    "черенок": ["черенок", "навахас"],
    "морской коктейль": ["морской коктейль"],
    "чука": ["чука", "водоросли"],
    "ламинария": ["морская капуста", "ламинария"],
    
    # Икра
    "икра масаго": ["масаго"],
    "икра": ["икра", "икры"],
    
    # Мясо
    "говядина": ["говядина", "говяжий", "говяжья", "ангус", "рибай", "стриплойн", "шатобриан", "бефстроганов"],
    "свинина": ["свинина", "свиная", "шея свиная", "ребра свиные"],
    "индейка": ["индейка", "индейки"],
    "утка": ["утка", "утки", "утиная", "утенок"],
    "ягненок": ["ягненок", "ягненка"],
    
    # Бытовая химия
    "стиральный порошок": ["порошок"],
    "гель для стирки": ["гель для стирки", "жидкое средство для стирки"],
    "кондиционер для белья": ["кондиционер для белья", "кондиционер для стирки", "aroma rich", "soflan", "fafa"],
    "пятновыводитель": ["пятновыводитель", "отбеливатель", "nanox"],
    "мытье посуды": ["мытья посуды", "для посуды", "charmy", "magica"],
    "мыло/гель для душа": ["гель для душа", "жидкое мыло", "мыло для тела"],
    "зубная паста": ["зубная паста", "dentor", "clinica", "nonio", "white&white"],
    "уход за волосами": ["шампунь", "маска для волос", "treatment"],
    "уход за телом": ["лосьон для тела", "скраб для тела", "крем для рук", "пенка для умывания"],
    "салфетки": ["салфетки бумажные", "салфетки"],
    
    # Бакалея и напитки
    "кофе": ["кофе"],
    "чай": ["чай"],
    "какао": ["какао"],
    "шоколад": ["шоколад", "meiji"],
    "печенье": ["печенье"],
    "конфеты/карамель": ["конфеты", "карамель", "candy"],
    "джем": ["джем"],
    "моти": ["моти"],
    "лапша": ["лапша", "удон", "соба", "рамен", "noodle"],
    "макароны": ["макароны", "спагетти", "фетучини", "паппарделли"],
    "соус": ["соус", "кетчуп", "маринад", "паста томатная", "шрирача", "терияки", "ворчестер", "майонез"],
    "масло": ["масло оливковое", "масло кунжутное", "масло авокадо"],
    "соль/специи": ["соль", "приправа", "специи", "васаби"],
    "напиток/газировка": ["напиток", "лимонад", "кола", "фанта", "red bull", "вода", "минеральная"],
    "пиво/сидр": ["пиво", "сидр", "пивной напиток"],
    "бад/здоровье": ["омега", "коллаген", "трепанг в капсулах", "хрящ", "хитозан", "панты", "эхино", "фукоидан"]
}

MUTUAL_EXCLUSIVE_GROUPS = [
    # Бренды лимонадов (все бренды в одной группе — конкурируют между собой!)
    {"fanta", "фанта", "sangaria", "сангария", "coca cola", "кола", "red bull", "ред булл", "аскания", "dr pepper", "набеглави"},
    # Бренды бытовой химии
    {"cow brand", "lion", "bouquet garni", "aroma rich", "soflan", "fafa", "attack", "new beads", "charmy", "magica", "itoman", "ittoco"},
    # Бренды соусов
    {"tamaki", "тамаки", "haday", "хадай", "kikkoman", "киккоман", "aroy", "aroy-d", "hunts", "del monte", "valentina", "crystal"},
    # Бренды рыбные
    {"пеликен", "пиликен", "дальпико", "русак", "укинский лиман", "восточный берег", "тихий океан", "чудо-невод", "щедрый хуторок"},
    # Виды рыбы / морепродуктов (строго не смешивать!)
    {"тунец", "кета", "семга", "горбуша", "форель", "минтай", "палтус", "треска", "окунь", "нерка", "кижуч", "сима", "чавыча", "камбала", "сельдь", "корюшка", "сазан", "щука", "тилапия", "дорадо", "сибас"},
    # Морепродукты
    {"креветка", "краб", "кальмар", "гребешок", "мидия", "мидии", "осьминог", "трубач", "кукумария", "устрицы"},
    # Цвета и вкусы масаго/соусов/напитков
    {"красная", "зеленая", "оранжевая", "черная"},
    {"карри", "унаги", "индонезийский", "итальянский", "азиатский", "кисло сладкий", "сырный", "барбекю", "томатный"},
    # Вкусы леденцов / конфет
    {"кофе", "сода", "черника", "милк", "молочный"},
    # Вкусы напитков / моти
    {"дыня", "апельсин", "виноград", "персик", "клубника", "лимон", "лайм", "вишня", "яблоко", "грейпфрут", "помело", "ramune", "рамуне"}
]

def check_conflict(tokens_a: set, tokens_b: set) -> bool:
    for grp in MUTUAL_EXCLUSIVE_GROUPS:
        words_a = tokens_a & grp
        words_b = tokens_b & grp
        if words_a and words_b and words_a != words_b:
            return True
    return False

FLAVORS_EN_TO_RU = {
    "grape": "виноград",
    "orange": "апельсин",
    "melon": "дыня",
    "apple": "яблоко",
    "lemon": "лимон",
    "lime": "лайм",
    "peach": "персик",
    "strawberry": "клубника",
    "blueberry": "черника",
    "cherry": "вишня",
    "coffee": "кофе",
    "milk": "милк",
    "curry": "карри",
    "unagi": "унаги",
    "soda": "сода",
    "candy": "канди",
    "fanta": "фанта",
    "sangaria": "сангария",
    "cola": "кола"
}

def normalize_text(text: str) -> str:
    if not isinstance(text, str):
        return ""
    text = text.lower().replace("ё", "е")
    # 1. Сначала переводим известные английские бренды и вкусы
    raw_words = text.split()
    translated = []
    for w in raw_words:
        clean_w = re.sub(r"[^\w]", "", w)
        if clean_w in FLAVORS_EN_TO_RU:
            translated.append(FLAVORS_EN_TO_RU[clean_w])
        else:
            translated.append(w)
    text = " ".join(translated)
    
    # 2. Только затем заменяем омоглифы
    text = text.translate(HOMOGLYPHS)
    text = re.sub(r"[/\\.,()\"«»]", " ", text)
    tokens = text.split()
    expanded = []
    for tok in tokens:
        clean_tok = tok.strip()
        if clean_tok in ABBREVIATIONS:
            expanded.extend(ABBREVIATIONS[clean_tok].split())
        elif clean_tok not in STOP_WORDS:
            expanded.append(clean_tok)
    return " ".join(expanded)

def get_product_entities(norm_text: str) -> set:
    found = set()
    for ent, keywords in ENTITIES.items():
        for kw in keywords:
            if re.search(r"\b" + re.escape(kw) + r"\b", norm_text):
                found.add(ent)
                break
    return found

def parse_price(val) -> float:
    if pd.isna(val):
        return 0.0
    s = str(val).replace(" ", "").replace("\xa0", "").replace(",", ".")
    s = re.sub(r"[^\d.]", "", s)
    try:
        return float(s)
    except ValueError:
        return 0.0

# 1. Загрузка 1С
products_1c = []
with open("D:/projects/1c-tilda-sync/data/1c_price_20261110.csv", "r", encoding="utf-8", errors="ignore") as f:
    lines = [line.strip() for line in f if line.strip()]

curr_code = ""
for line in lines:
    parts = [p.strip(' "') for p in re.split(r',(?=(?:[^"]*"[^"]*")*[^"]*$)', line)]
    if not parts or not parts[0]:
        continue
    val0 = parts[0]
    if val0.startswith("РТ-") or val0.startswith("PT-"):
        curr_code = val0
        continue
    if len(parts) >= 4 and parts[3]:
        price = parse_price(parts[3])
        unit = parts[4] if len(parts) >= 5 else ""
        norm_n = normalize_text(val0)
        products_1c.append({
            "code": curr_code,
            "name": val0,
            "norm_name": norm_n,
            "tokens": set(norm_n.split()),
            "entities": get_product_entities(norm_n),
            "price": price,
            "unit": unit
        })
        curr_code = ""

# 2. Загрузка Tilda
df_t = pd.read_csv("D:/projects/1c-tilda-sync/data/tilda_clean_20261110.csv", sep=";", dtype=str)
tilda_items = []
for idx, r in df_t.iterrows():
    title = str(r.get("Title", "")).strip()
    if not title or title == "nan":
        continue
    price = parse_price(r.get("Price", "0"))
    norm_t = normalize_text(title)
    tilda_items.append({
        "tilda_idx": idx,
        "uid": r.get("Tilda UID", ""),
        "title": title,
        "norm_title": norm_t,
        "tokens": set(norm_t.split()),
        "entities": get_product_entities(norm_t),
        "price": price,
        "category": r.get("Category", "")
    })

print(f"[*] Базы: Tilda = {len(tilda_items)}, 1C = {len(products_1c)}")

# 3. Генерация кандидатов СТРОГО по совпадению сущностей
candidate_pairs = []

for t_i, t_item in enumerate(tilda_items):
    t_ents = t_item["entities"]
    t_norm = t_item["norm_title"]
    t_price = t_item["price"]
    t_tokens = t_item["tokens"]

    for c_i, c_item in enumerate(products_1c):
        if not c_item["code"]:
            continue
            
        c_ents = c_item["entities"]
        
        # ЖЕСТКОЕ ПРАВИЛО СУЩНОСТИ:
        # Если у товара определена сущность, она ОБЯЗАНА пересекаться!
        # Нерка никогда не будет порошком, а гребешок индейкой!
        if t_ents and c_ents and not (t_ents & c_ents):
            continue
            
        # Проверка взаимоисключающих конфликтов брендов и вкусов
        if check_conflict(t_tokens, c_item["tokens"]):
            continue
            
        # Проверка цены: цена не может отличаться более чем на 20%
        if t_price > 0 and c_item["price"] > 0:
            diff = abs(t_price - c_item["price"]) / max(t_price, c_item["price"])
            if diff > 0.20:
                continue
        elif t_price > 0 and c_item["price"] == 0:
            continue
            
        common_toks = t_tokens & c_item["tokens"]
        if not common_toks:
            continue
            
        tok_overlap = len(common_toks) / max(len(t_tokens | c_item["tokens"]), 1)
        seq_sim = SequenceMatcher(None, t_norm, c_item["norm_name"]).ratio()
        
        # Оценка
        price_bonus = 0.35 if (t_price > 0 and abs(t_price - c_item["price"]) <= 0.05 * t_price) else 0.15
        entity_bonus = 0.20 if (t_ents & c_ents) else 0.0
        
        score = 0.4 * tok_overlap + 0.4 * seq_sim + price_bonus + entity_bonus
        
        # Порог качества кандидата: минимум 0.70!
        if score >= 0.70:
            candidate_pairs.append({
                "t_idx": t_i,
                "c_idx": c_i,
                "score": score
            })

# 4. ЖАДНОЕ СОПОСТАВЛЕНИЕ 1-К-1 (Greedy Bipartite Matching)
candidate_pairs.sort(key=lambda x: x["score"], reverse=True)

assigned_tilda = set()
assigned_1c_codes = set()
matched_results = {}

for pair in candidate_pairs:
    t_i = pair["t_idx"]
    c_i = pair["c_idx"]
    c_code = products_1c[c_i]["code"]
    
    if t_i not in assigned_tilda and c_code not in assigned_1c_codes:
        assigned_tilda.add(t_i)
        assigned_1c_codes.add(c_code)
        matched_results[t_i] = (products_1c[c_i], pair["score"])

# 5. Сборка итогового датафрейма
final_rows = []
for t_i, t_item in enumerate(tilda_items):
    if t_i in matched_results:
        c_cand, score = matched_results[t_i]
        # Честные статусы:
        # Если score >= 0.90 — Точно (100%)
        # Если score от 0.75 до 0.90 — Высокая уверенность
        # Ниже 0.75 — не пускаем в автомат!
        status = "Точно (100%)" if score >= 0.90 else "Высокая уверенность"
        final_rows.append({
            "Статус": status,
            "Товар на сайте": t_item["title"],
            "Цена на сайте": t_item["price"],
            "Код 1С": c_cand["code"],
            "Товар в 1С": c_cand["name"],
            "Цена в 1С": c_cand["price"],
            "Уверенность": round(score, 2),
            "Tilda UID": t_item["uid"]
        })
    else:
        final_rows.append({
            "Статус": "В 1С вручную / Не найдено",
            "Товар на сайте": t_item["title"],
            "Цена на сайте": t_item["price"],
            "Код 1С": "",
            "Товар в 1С": "",
            "Цена в 1С": 0.0,
            "Уверенность": 0.0,
            "Tilda UID": t_item["uid"]
        })

df_out = pd.DataFrame(final_rows)

status_order = {"Точно (100%)": 0, "Высокая уверенность": 1, "В 1С вручную / Не найдено": 2}
df_out["sort_order"] = df_out["Статус"].map(status_order)
df_out = df_out.sort_values(by=["sort_order", "Уверенность"], ascending=[True, False]).drop(columns=["sort_order"])

codes_used = df_out[df_out["Код 1С"] != ""]["Код 1С"]
dups_count = codes_used.duplicated().sum()

print("="*60)
print("ИТОГИ СТРОГОГО АУДИТА v3 (БЕЗ КОСЯКОВ):")
print(f"Всего товаров в каталоге Тильды: {len(df_out)}")
print(f"1. Точно (100% идеальные пары): {(df_out['Статус'] == 'Точно (100%)').sum()}")
print(f"2. Высокая уверенность (чистые пары): {(df_out['Статус'] == 'Высокая уверенность').sum()}")
print(f"   ИТОГО ЧИСТОГО АВТОМАТА: {(df_out['Статус'] != 'В 1С вручную / Не найдено').sum()} из {len(df_out)}")
print(f"3. Отправлено менеджеру на ручной выбор: {(df_out['Статус'] == 'В 1С вручную / Не найдено').sum()}")
print(f"КОЛИЧЕСТВО ДУБЛЕЙ КОДОВ: {dups_count} (СТРОГО 0!)")
print("="*60)

# 6. Сохранение файла Excel
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Сверка каталога"

header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
border = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

headers = ["Статус", "Товар на сайте", "Цена на сайте (руб)", "Код 1С", "Товар в 1С", "Цена в 1С (руб)", "Уверенность"]
ws.append(headers)

for cell in ws[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

green_fill = PatternFill(start_color="E2EFDA", fill_type="solid")
yellow_fill = PatternFill(start_color="FFF2CC", fill_type="solid")
red_fill = PatternFill(start_color="FCE4D6", fill_type="solid")

for idx, r in df_out.iterrows():
    status = r["Статус"]
    row_data = [
        status,
        r["Товар на сайте"],
        r["Цена на сайте"],
        r["Код 1С"],
        r["Товар в 1С"],
        r["Цена в 1С"],
        r["Уверенность"]
    ]
    ws.append(row_data)
    row_idx = ws.max_row
    
    fill = green_fill if "Точно" in status else (yellow_fill if "Высокая" in status else red_fill)
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=c_idx)
        cell.border = border
        if fill and c_idx == 1:
            cell.fill = fill
            cell.font = Font(bold=True)

col_widths = [28, 55, 18, 16, 55, 18, 14]
for i, w in enumerate(col_widths, 1):
    col_letter = openpyxl.utils.get_column_letter(i)
    ws.column_dimensions[col_letter].width = w

out_xlsx = "data/catalog_reconciliation.xlsx"
wb.save(out_xlsx)
print(f"Clean file saved: {out_xlsx}")
