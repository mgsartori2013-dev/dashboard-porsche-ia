"""
Agente de Higienização de Vendas da Porsche
===========================================

Lê o arquivo bruto de vendas (data/porsche_database.xlsx), aplica as regras
descritas em schema.md e gera:

  * data/porsche_database_sanitized.xlsx  -> planilha com cada coluna higienizada
                                             inserida logo após a coluna de origem
  * data/porsche_sales_clean.json         -> dados limpos usados pela dashboard

Uso:
    python sanitize_porsche.py [ENTRADA_XLSX] [SAIDA_XLSX]
"""

from __future__ import annotations

import datetime as dt
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

INPUT_PATH = Path("data/porsche_database.xlsx")
OUTPUT_PATH = Path("data/porsche_database_sanitized.xlsx")
JSON_PATH = Path("data/porsche_sales_clean.json")
INVALID = "INVALID"

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

def strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def key(s: Any) -> str:
    """Texto minúsculo, sem acentos e com separadores unificados (para comparar)."""
    s = strip_accents(str(s)).lower().strip()
    s = re.sub(r"[_\-]+", " ", s)
    s = re.sub(r"[^\w\s.]", "", s)
    return re.sub(r"\s+", " ", s).strip()


NUMBER_WORDS = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
    "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12,
    "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16,
    "seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20,
    "thirty": 30, "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
    "eighty": 80, "ninety": 90,
}


def words_to_int(text: str) -> int | None:
    """Converte números escritos em inglês ('eighty two thousand') em inteiro."""
    total, current = 0, 0
    tokens = key(text).replace(" and ", " ").split()
    if not tokens:
        return None
    for t in tokens:
        if t in NUMBER_WORDS:
            current += NUMBER_WORDS[t]
        elif t == "hundred":
            current *= 100
        elif t == "thousand":
            total += current * 1000
            current = 0
        else:
            return None
    return total + current


def parse_number(text: str) -> float | None:
    """Interpreta números com separadores americanos (1,234.56) ou brasileiros (1.234,56)."""
    s = re.sub(r"[^\d.,]", "", text)
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):      # 1.234,56
            s = s.replace(".", "").replace(",", ".")
        else:                                 # 1,234.56
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        s = s.replace(",", "") if len(parts[-1]) == 3 else s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or len(parts[-1]) == 3:  # 112.750 -> milhar
            s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Datas
# ---------------------------------------------------------------------------
MONTHS = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
    "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def _safe_date(y: int, m: int, d: int) -> str:
    try:
        return dt.date(y, m, d).isoformat()
    except ValueError:
        return INVALID


def sanitize_date(value: Any) -> str:
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    s = str(value or "").strip()
    if not s:
        return INVALID
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$", s)
    if m:
        return _safe_date(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$", s)
    if m:
        y = int(m[3]) + (2000 if len(m[3]) == 2 else 0)
        return _safe_date(y, int(m[1]), int(m[2]))
    m = re.match(r"^([A-Za-z]+)\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$", s)
    if m and m[1].lower() in MONTHS:
        return _safe_date(int(m[3]), MONTHS[m[1].lower()], int(m[2]))
    return INVALID


# ---------------------------------------------------------------------------
# Modelo
# ---------------------------------------------------------------------------
CANONICAL_MODELS = [
    "911 Carrera", "911 Carrera S", "911 Carrera GTS", "911 Carrera Cabriolet",
    "911 Turbo", "911 Turbo S", "911 GT3", "911 GT3 RS", "911 Dakar",
    "911 Targa 4", "911 Targa 4S", "718 Cayman", "718 Cayman S",
    "718 Cayman GT4 RS", "718 Boxster", "718 Boxster GTS", "718 Spyder RS",
    "Cayenne", "Cayenne S", "Cayenne Coupe", "Cayenne E-Hybrid", "Cayenne Turbo",
    "Cayenne Turbo GT", "Macan", "Macan S", "Macan T", "Macan GTS",
    "Macan Electric", "Panamera", "Panamera 4", "Panamera 4S", "Panamera Turbo",
    "Panamera Turbo S", "Panamera 4 E-Hybrid", "Taycan", "Taycan 4S",
    "Taycan GTS", "Taycan Turbo", "Taycan Turbo S", "Taycan Cross Turismo",
]
MODEL_LOOKUP = {key(m).replace(" ", ""): m for m in CANONICAL_MODELS}


def title_words(s: str) -> str:
    return " ".join(w if w.isupper() and len(w) > 1 else w.capitalize() for w in s.split())


def sanitize_model(value: Any) -> str:
    s = str(value or "").strip()
    if not s:
        return INVALID
    k = key(s).replace(" ", "").replace("coupé", "coupe")
    return MODEL_LOOKUP.get(k, title_words(s))


def model_family(model: str) -> str:
    for fam in ("911", "718", "Cayenne", "Macan", "Panamera", "Taycan"):
        if model.startswith(fam):
            return fam
    return "Outros"


# ---------------------------------------------------------------------------
# Ano do modelo
# ---------------------------------------------------------------------------

def sanitize_year(value: Any) -> str:
    if isinstance(value, (int, float)):
        year = int(value)
    else:
        s = str(value or "").strip()
        digits = re.sub(r"[\s\-]", "", s)
        if re.fullmatch(r"\d{4}", digits):
            year = int(digits)
        else:
            k = key(s)
            m = re.fullmatch(r"(\w+ \w+) (\w+(?: \w+)?)", k)  # "twenty twenty four"
            year = None
            if k.startswith("two thousand"):
                year = words_to_int(k)
            elif m:
                first = words_to_int(m[1].split()[0])
                rest = words_to_int(" ".join(k.split()[1:]))
                if first is not None and rest is not None:
                    year = first * 100 + rest
            if year is None:
                return INVALID
    return str(year) if 1990 <= year <= 2035 else INVALID


# ---------------------------------------------------------------------------
# Preço
# ---------------------------------------------------------------------------

def sanitize_price(value: Any) -> str:
    if isinstance(value, (int, float)):
        return f"{float(value):.2f}"
    s = str(value or "").strip().lower()
    if not s:
        return INVALID
    m = re.search(r"([\d.,]+)\s*k\b", s)
    if m:
        n = parse_number(m[1])
        return f"{n * 1000:.2f}" if n is not None else INVALID
    if re.search(r"\d", s):
        n = parse_number(s)
        return f"{n:.2f}" if n is not None else INVALID
    words = re.sub(r"\b(usd|us|dollars?|american)\b", "", key(s))
    n = words_to_int(words)
    return f"{n:.2f}" if n is not None else INVALID


# ---------------------------------------------------------------------------
# Quilometragem (milhas)
# ---------------------------------------------------------------------------
NEW_WORDS = {"new", "brand new", "new car", "zero", "zero miles", "0 km"}


def sanitize_mileage(value: Any) -> str:
    if isinstance(value, (int, float)):
        return str(int(round(value)))
    s = str(value or "").strip()
    if not s:
        return INVALID
    k = key(s)
    if k in NEW_WORDS or k.startswith("zero"):
        return "0"
    is_km = bool(re.search(r"\bkm\b|kilomet", k))
    if re.search(r"\d", s):
        n = parse_number(s)
    else:
        n = words_to_int(re.sub(r"\b(miles?|mi|km)\b", "", k))
    if n is None:
        return INVALID
    if is_km:
        n = n * 0.621371
    return str(int(round(n)))


# ---------------------------------------------------------------------------
# Pagamento
# ---------------------------------------------------------------------------
PAYMENT_RULES = [
    (r"debit", "Debit Card"),
    (r"credit", "Credit Card"),
    (r"^ach", "ACH Payment"),
    (r"crypto", "Crypto Payment"),
    (r"leas", "Lease"),
    (r"financ", "Financing"),
    (r"cash", "Cash"),
    (r"^wire|bank wire", "Wire Transfer"),
    (r"bank ?transfer", "Bank Transfer"),
]


def sanitize_payment(value: Any) -> str:
    k = key(value or "").replace("creditcard", "credit card").replace("wiretransfer", "wire transfer")
    if not k:
        return INVALID
    for pattern, label in PAYMENT_RULES:
        if re.search(pattern, k):
            return label
    return title_words(str(value))


# ---------------------------------------------------------------------------
# Cidade e estado
# ---------------------------------------------------------------------------

def sanitize_city(value: Any) -> str:
    s = re.sub(r"\s+", " ", str(value or "").strip())
    if not s:
        return INVALID
    s = " ".join(w.capitalize() for w in s.split())
    return re.sub(r"\bSt\b\.?", "St.", s)


STATES = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas", "CA": "California",
    "CO": "Colorado", "CT": "Connecticut", "DE": "Delaware", "FL": "Florida", "GA": "Georgia",
    "HI": "Hawaii", "ID": "Idaho", "IL": "Illinois", "IN": "Indiana", "IA": "Iowa",
    "KS": "Kansas", "KY": "Kentucky", "LA": "Louisiana", "ME": "Maine", "MD": "Maryland",
    "MA": "Massachusetts", "MI": "Michigan", "MN": "Minnesota", "MS": "Mississippi",
    "MO": "Missouri", "MT": "Montana", "NE": "Nebraska", "NV": "Nevada",
    "NH": "New Hampshire", "NJ": "New Jersey", "NM": "New Mexico", "NY": "New York",
    "NC": "North Carolina", "ND": "North Dakota", "OH": "Ohio", "OK": "Oklahoma",
    "OR": "Oregon", "PA": "Pennsylvania", "RI": "Rhode Island", "SC": "South Carolina",
    "SD": "South Dakota", "TN": "Tennessee", "TX": "Texas", "UT": "Utah", "VT": "Vermont",
    "VA": "Virginia", "WA": "Washington", "WV": "West Virginia", "WI": "Wisconsin",
    "WY": "Wyoming", "DC": "District of Columbia",
}
STATE_LOOKUP = {**{c.lower(): c for c in STATES}, **{key(n): c for c, n in STATES.items()}}


def sanitize_state(value: Any) -> str:
    return STATE_LOOKUP.get(key(value or ""), INVALID)


# ---------------------------------------------------------------------------
# Status de entrega
# ---------------------------------------------------------------------------
STATUS_RULES = [
    (r"^deliver", "Delivered"),
    (r"pending approval", "Pending Approval"),
    (r"pending review", "Pending Review"),
    (r"awaiting review", "Awaiting Review"),
    (r"awaiting delivery", "Awaiting Delivery"),
    (r"awaiting pickup", "Awaiting Pickup"),
    (r"^pending", "Pending"),
    (r"in transit", "In Transit"),
    (r"cancel", "Cancelled"),
    (r"shipped", "Shipped"),
]


def sanitize_status(value: Any) -> str:
    k = key(value or "").replace("deliverd", "delivered").rstrip(".")
    if not k:
        return INVALID
    for pattern, label in STATUS_RULES:
        if re.search(pattern, k):
            return label
    return title_words(str(value))


# ---------------------------------------------------------------------------
# Pipeline
# ---------------------------------------------------------------------------
SANITIZERS = {
    "sale_date": ("SaleDateSanitized", sanitize_date),
    "porsche_model": ("PorscheModelSanitized", sanitize_model),
    "model_year": ("ModelYearSanitized", sanitize_year),
    "sale_price": ("SalesPriceSanitized", sanitize_price),
    "vehicle_mileage": ("VehicleMileageSanitized", sanitize_mileage),
    "payment_method": ("PayMethodSanitized", sanitize_payment),
    "city": ("CitySanitized", sanitize_city),
    "state": ("StateSanitized", sanitize_state),
    "delivery_status": ("DeliveryStatusSanitized", sanitize_status),
}


def sanitize_name(value: Any) -> str:
    s = re.sub(r"[-_]", " ", str(value or "")).strip()
    return " ".join(w.capitalize() for w in s.split()) or INVALID


def run(input_path: Path, output_path: Path) -> None:
    ws = load_workbook(input_path).active
    rows = list(ws.iter_rows(values_only=True))
    header = list(rows[0])

    out_header: list[str] = []
    for col in header:
        out_header.append(col)
        if col in SANITIZERS:
            out_header.append(SANITIZERS[col][0])

    wb = Workbook()
    out = wb.active
    out.title = "Sanitized"
    out.append(out_header)

    records = []
    for raw in rows[1:]:
        rec = dict(zip(header, raw))
        line = []
        for col in header:
            line.append(rec[col] if not isinstance(rec[col], dt.datetime) else rec[col].strftime("%Y-%m-%d"))
            if col in SANITIZERS:
                name, fn = SANITIZERS[col]
                rec[name] = fn(rec[col])
                line.append(rec[name])
        out.append(line)
        price = rec["SalesPriceSanitized"]
        records.append({
            "id": rec["sale_id"],
            "date": rec["SaleDateSanitized"],
            "customer": sanitize_name(rec["customer_name"]),
            "model": rec["PorscheModelSanitized"],
            "family": model_family(rec["PorscheModelSanitized"]),
            "year": rec["ModelYearSanitized"],
            "price": float(price) if price != INVALID else None,
            "miles": int(rec["VehicleMileageSanitized"]) if rec["VehicleMileageSanitized"] != INVALID else None,
            "payment": rec["PayMethodSanitized"],
            "city": rec["CitySanitized"],
            "state": rec["StateSanitized"],
            "seller": sanitize_name(rec["salesperson"]),
            "status": rec["DeliveryStatusSanitized"],
        })

    # Destaque visual das colunas higienizadas
    fill = PatternFill("solid", fgColor="E8F5E9")
    for i, name in enumerate(out_header, start=1):
        cell = out.cell(row=1, column=i)
        cell.font = Font(bold=True)
        if name.endswith("Sanitized"):
            for r in range(1, out.max_row + 1):
                out.cell(row=r, column=i).fill = fill
        out.column_dimensions[get_column_letter(i)].width = max(14, len(name) + 2)

    wb.save(output_path)
    JSON_PATH.write_text(json.dumps(records, ensure_ascii=False, indent=1), encoding="utf-8")

    # Verificações de qualidade (schema.md)
    blanks = sum(1 for r in records for v in r.values() if v in ("", None) and v is not None)
    invalid_dates = sum(1 for r in records if r["date"] == INVALID)
    print(f"{len(records)} vendas processadas -> {output_path}")
    print(f"Datas inválidas (marcadas INVALID): {invalid_dates}")
    print(f"Campos em branco gerados: {blanks}")


if __name__ == "__main__":
    args = sys.argv[1:]
    run(Path(args[0]) if args else INPUT_PATH, Path(args[1]) if len(args) > 1 else OUTPUT_PATH)
