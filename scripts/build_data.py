from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
import json
import re

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "ME Distributions Graphs 2005 - 2026_KD.xlsx"
DATA = ROOT / "data"


def clean(value):
    if value is None:
        return None
    value = re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()
    return value or None


def money(value):
    return float(Decimal(str(value)).quantize(Decimal("0.01")))


workbook = load_workbook(SOURCE, data_only=True, read_only=True)
summary = workbook["Summary"]
records = []
for row_number, row in enumerate(summary.iter_rows(min_row=6, values_only=True), 6):
    if not isinstance(row[6], (int, float)) or not isinstance(row[7], (int, float)):
        continue
    area = clean(row[0])
    records.append({
        "id": row_number - 5,
        "sourceRow": row_number,
        "area": "N" if area == "G" else area if area in {"L", "R", "N"} else "U",
        "areaOriginal": area,
        "areaInferred": False,
        "organization": clean(row[1]),
        "action": clean(row[2]),
        "country": clean(row[3]),
        "state": clean(row[4]),
        "city": clean(row[5]),
        "year": int(row[6]),
        "amount": money(row[7]),
        "latitude": float(row[8]) if isinstance(row[8], (int, float)) else None,
        "longitude": float(row[9]) if isinstance(row[9], (int, float)) else None,
    })

areas_by_organization = defaultdict(set)
for record in records:
    if record["area"] != "U":
        areas_by_organization[record["organization"].casefold()].add(record["area"])

for record in records:
    candidates = areas_by_organization[record["organization"].casefold()]
    if record["area"] == "U" and len(candidates) == 1:
        record["area"] = next(iter(candidates))
        record["areaInferred"] = True

annual = []
for row in workbook["Fund Bal and Distributions"].iter_rows(min_row=2, values_only=True):
    if isinstance(row[0], (int, float)):
        annual.append({
            "year": int(row[0]),
            "balance": money(row[1 + 1]) if isinstance(row[2], (int, float)) else None,
            "distribution": money(row[4]) if isinstance(row[4], (int, float)) else None,
            "cumulative": money(row[5]) if isinstance(row[5], (int, float)) else None,
        })

itemized_total = round(sum(record["amount"] for record in records), 2)
annual_total = round(sum(row["distribution"] or 0 for row in annual), 2)
itemized_by_year = defaultdict(float)
for record in records:
    itemized_by_year[record["year"]] = round(itemized_by_year[record["year"]] + record["amount"], 2)

discrepancies = []
for row in annual:
    difference = round(itemized_by_year[row["year"]] - (row["distribution"] or 0), 2)
    if abs(difference) > 0.001:
        discrepancies.append({
            "year": row["year"],
            "itemized": itemized_by_year[row["year"]],
            "annualSummary": row["distribution"],
            "difference": difference,
        })

summary_total = next(
    money(row[7])
    for row in summary.iter_rows(values_only=True)
    if clean(row[1]) == "Total" and isinstance(row[7], (int, float))
)

assert len(records) == 341
assert itemized_total == summary_total
assert annual_total == itemized_total
assert all(record["area"] in {"L", "R", "N"} for record in records)
assert all(record["organization"] for record in records)
assert all(record["amount"] > 0 for record in records)
assert all((record["latitude"] is None) == (record["longitude"] is None) for record in records)
assert all(-90 <= record["latitude"] <= 90 and -180 <= record["longitude"] <= 180 for record in records if record["latitude"] is not None)

payload = {
    "metadata": {
        "source": SOURCE.name,
        "recordCount": len(records),
        "itemizedTotal": itemized_total,
        "annualSummaryTotal": annual_total,
        "annualSummaryDifference": round(itemized_total - annual_total, 2),
        "yearMin": min(record["year"] for record in records),
        "yearMax": max(record["year"] for record in records),
        "rawOrganizationCount": len(set(record["organization"] for record in records)),
        "inferredAreaCount": sum(record["areaInferred"] for record in records),
        "unmappedCount": sum(record["latitude"] is None for record in records),
        "discrepancies": discrepancies,
        "areaDefinitions": {"L": "Local", "R": "Regional", "N": "National/International"},
        "method": "All dashboard amounts are calculated from itemized records. Whitespace is trimmed. Missing areas are inferred only when all classified records for the same trimmed organization name share one area. No uncertain organization aliases are merged.",
    },
    "annualSummary": annual,
    "disbursements": records,
}

DATA.mkdir(exist_ok=True)
text = json.dumps(payload, ensure_ascii=False, indent=2)
(DATA / "disbursements.json").write_text(text + "\n", encoding="utf-8")
(DATA / "disbursements.js").write_text("window.MISSION_DATA = " + text + ";\n", encoding="utf-8")

print(json.dumps(payload["metadata"], indent=2))
print("Areas:", dict(Counter(record["area"] for record in records)))
print("Inferred:", dict(Counter(record["area"] for record in records if record["areaInferred"])))
