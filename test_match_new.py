import sys
import re
import json
import pandas as pd
from difflib import SequenceMatcher

def clean_text(text: str) -> str:
    if not isinstance(text, str):
        return ""
    text = text.lower().replace("ё", "е")
    text = re.sub(r"[^\w\s]", " ", text)
    return re.sub(r"\s+", " ", text).strip()

# 1. Parse 1C Price List CSV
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
        price_str = parts[3].replace(" ", "").replace("\xa0", "").replace(",", ".")
        try:
            price = float(re.sub(r"[^\d.]", "", price_str))
            unit = parts[4] if len(parts) >= 5 else ""
            products_1c.append({
                "code": curr_code,
                "name": val0,
                "clean_name": clean_text(val0),
                "tokens": set(clean_text(val0).split()),
                "price": price,
                "unit": unit
            })
            curr_code = ""
        except ValueError:
            pass

print(f"Total 1C products parsed: {len(products_1c)}")

# 2. Parse Tilda Clean CSV
df_t = pd.read_csv("D:/projects/1c-tilda-sync/data/tilda_clean_20261110.csv", sep=";", dtype=str)
print(f"Total Tilda rows: {len(df_t)}")
tilda_items = []
for idx, r in df_t.iterrows():
    title = str(r.get("Title", "")).strip()
    if not title or title == "nan":
        continue
    price_str = str(r.get("Price", "0")).replace(" ", "").replace("\xa0", "").replace(",", ".")
    try:
        price = float(re.sub(r"[^\d.]", "", price_str))
    except ValueError:
        price = 0.0
        
    tilda_items.append({
        "row_idx": idx,
        "uid": r.get("Tilda UID", ""),
        "title": title,
        "clean_title": clean_text(title),
        "tokens": set(clean_text(title).split()),
        "price": price,
        "category": r.get("Category", ""),
        "sku": r.get("SKU", ""),
        "ext_id": r.get("External ID", "")
    })

print(f"Total active Tilda items with title: {len(tilda_items)}")

# 3. Matching
exact_matches = []
high_matches = []
medium_matches = []
unmatched = []

for item in tilda_items:
    t_clean = item["clean_title"]
    t_tokens = item["tokens"]
    t_price = item["price"]
    
    best_cand = None
    best_score = 0.0
    
    for c in products_1c:
        # Price check
        price_match = False
        if t_price > 0 and c["price"] > 0:
            diff = abs(t_price - c["price"]) / max(t_price, c["price"])
            if diff <= 0.15:
                price_match = True
            elif diff > 0.40:
                continue # Price too different
        
        seq = SequenceMatcher(None, t_clean, c["clean_name"]).ratio()
        common_tokens = t_tokens & c["tokens"]
        tok_ratio = len(common_tokens) / max(len(t_tokens | c["tokens"]), 1)
        
        # Weighted score: boost if price matches
        score = 0.5 * seq + 0.5 * tok_ratio
        if price_match:
            score += 0.25 # Huge boost for price alignment
            
        if score > best_score:
            best_score = score
            best_cand = c
            
    res_entry = {
        "tilda_title": item["title"],
        "tilda_price": t_price,
        "c1_code": best_cand["code"] if best_cand else "",
        "c1_name": best_cand["name"] if best_cand else "",
        "c1_price": best_cand["price"] if best_cand else 0.0,
        "score": round(best_score, 2)
    }
    
    if best_cand and best_score >= 0.85:
        exact_matches.append(res_entry)
    elif best_cand and best_score >= 0.65:
        high_matches.append(res_entry)
    elif best_cand and best_score >= 0.45:
        medium_matches.append(res_entry)
    else:
        unmatched.append(res_entry)

print("="*50)
print(f"MATCH RESULTS:")
print(f"Exact / 100% Confident (score >= 0.85): {len(exact_matches)}")
print(f"High Confidence (score 0.65 - 0.85): {len(high_matches)}")
print(f"Medium / Needs Review (score 0.45 - 0.65): {len(medium_matches)}")
print(f"Unmatched (score < 0.45): {len(unmatched)}")
print("="*50)

with open("D:/projects/1c-tilda-sync/data/match_results_summary.json", "w", encoding="utf-8") as f:
    json.dump({
        "exact": len(exact_matches),
        "high": len(high_matches),
        "medium": len(medium_matches),
        "unmatched": len(unmatched),
        "sample_exact": exact_matches[:5],
        "sample_high": high_matches[:5],
        "sample_medium": medium_matches[:5],
        "sample_unmatched": unmatched[:5]
    }, f, ensure_ascii=False, indent=2)

print("Summary saved to D:/projects/1c-tilda-sync/data/match_results_summary.json")
