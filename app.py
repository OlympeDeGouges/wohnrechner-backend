import io
import re
import math
from typing import List, Dict, Any, Optional

import pandas as pd
from flask import Flask, request, jsonify
from flask_cors import CORS

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024  # 20 MB Upload
CORS(app, resources={r"/*": {"origins": "*"}})

# In-Memory Liste
APARTMENTS: List[Dict[str, Any]] = []

def clean_number(val: Any) -> Optional[float]:
    if val is None:
        return None
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none"}:
        return None
    s2 = re.sub(r"[^0-9,.\-]", "", s)
    if "," in s2 and "." in s2 and s2.rfind(",") > s2.rfind("."):
        s2 = s2.replace(".", "").replace(",", ".")
    elif "," in s2 and "." not in s2:
        s2 = s2.replace(",", ".")
    elif "." in s2 and "," in s2 and s2.rfind(".") > s2.rfind(","):
        s2 = s2.replace(",", "")
    try:
        return float(s2)
    except Exception:
        return None

def is_meaningful_sheet(df: pd.DataFrame) -> bool:
    nonempty = (df.astype(str) != "").sum().sum()
    return nonempty >= 10

def find_best_header_row(raw: pd.DataFrame, max_scan: int = 15) -> Optional[int]:
    keywords = [
        "wohn", "nutz", "wf", "terr", "balkon", "preis", "kauf",
        "gesamt", "summe", "betrag", "eur", "€", "qm", "m2", "m²",
        "top", "wohnung", "einheit", "bezeichnung", "objekt"
    ]
    best_row, best_hits = None, -1
    for i in range(min(max_scan, len(raw))):
        row = raw.iloc[i].fillna("").astype(str).str.lower().tolist()
        text = " | ".join(row)
        hits = sum(1 for k in keywords if k in text)
        if hits > best_hits:
            best_hits = hits
            best_row = i
    return best_row if best_hits > 0 else None

def flatten_headers(df: pd.DataFrame) -> pd.DataFrame:
    cols = list(map(str, df.columns))
    unnamed_ratio = sum(1 for c in cols if c.startswith("Unnamed")) / max(1, len(cols))
    if unnamed_ratio < 0.5 or len(df) == 0:
        return df
    first = df.iloc[0].astype(str).tolist()
    new_cols = []
    for c, add in zip(cols, first + [""] * (len(cols) - len(first))):
        c_norm = c if not c.startswith("Unnamed") else ""
        label = (c_norm + " " + add).strip().replace("\n", " ")
        new_cols.append(label if label else c)
    df2 = df.iloc[1:].copy()
    df2.columns = new_cols
    return df2

def normalize_names(cols):
    out = []
    for c in cols:
        c = str(c).strip().replace("\n", " ")
        c = c.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue").replace("ß", "ss")
        out.append(c)
    return out

def match_column(cols, regexes):
    import re as _re
    for c in cols:
        cl = c.lower()
        if any(_re.search(rx, cl) for rx in regexes):
            return c
    return None

def pick_price_column(columns):
    # bevorzugt "Kaufpreis Angebot", dann "Kaufpreis inkl. TG"; €/m² ignorieren
    scored = []
    for c in columns:
        cl = c.lower()
        score = 0
        if "kaufpreis angebot" in cl: score += 120
        if "kaufpreis inkl" in cl:    score += 60
        if "kaufpreis" in cl:         score += 30
        if "preis" in cl:             score += 10
        if any(x in cl for x in ["gesamt", "summe", "betrag"]): score += 5
        if "m2" in cl or "m²" in cl or "/m" in cl: score -= 200
        scored.append((score, c))
    scored.sort(reverse=True)
    return scored[0][1] if scored and scored[0][0] > 0 else None

def normalize_df(df: pd.DataFrame) -> pd.DataFrame:
    mapping = {}
    for c in df.columns:
        k = (str(c).strip().lower()
             .replace(" ", "_")
             .replace("ä", "ae").replace("ö", "oe").replace("ü", "ue").replace("ß", "ss"))
        mapping[c] = k
    df = df.rename(columns=mapping)

    rename_back = {}
    for c in df.columns:
        lc = c.lower()
        if "wohneinheit" in lc or "wohnung" in lc or lc.startswith("top") or "einheit" in lc or "bezeichnung" in lc or "objekt" in lc:
            rename_back[c] = "Wohnung"
        if "wohnnutzflaeche" in lc or "wohnflaeche (warm)" in lc or (("wohn" in lc or "nutz" in lc or "wf" in lc) and ("m2" in lc or "m²" in lc or "qm" in lc)):
            rename_back[c] = "Wohnflaeche_m2"
        if ("franzoesische" in lc and ("balkone" in lc or "loggia" in lc or "terrasse" in lc)) or "loggia" in lc or ("terr" in lc or "balkon" in lc):
            rename_back[c] = "Terrasse_m2"
        if "kaufpreis angebot" in lc or "kaufpreis inkl" in lc or "preis" in lc or "eur" in lc:
            rename_back[c] = "Preis_EUR"

    df = df.rename(columns=rename_back)
    if "Wohnung" not in df.columns or "Preis_EUR" not in df.columns:
        raise ValueError("Fehlende Pflichtspalten: Wohnung oder Preis_EUR")

    if "Wohnflaeche_m2" not in df.columns:
        df["Wohnflaeche_m2"] = pd.NA
    if "Terrasse_m2" not in df.columns:
        df["Terrasse_m2"] = 0

    df = df[["Wohnung", "Wohnflaeche_m2", "Terrasse_m2", "Preis_EUR"]].copy()
    df["Preis_EUR"] = df["Preis_EUR"].map(clean_number)
    df["Wohnflaeche_m2"] = df["Wohnflaeche_m2"].map(clean_number)
    df["Terrasse_m2"] = df["Terrasse_m2"].map(clean_number).fillna(0)
    df = df.dropna(subset=["Preis_EUR"]).reset_index(drop=True)
    return df

def smart_parse_excel(file_bytes: bytes) -> Optional[pd.DataFrame]:
    try:
        xls = pd.ExcelFile(io.BytesIO(file_bytes))
    except Exception:
        return None

    best_df = None
    for sheet in xls.sheet_names:
        try:
            raw = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=str).fillna("")
        except Exception:
            continue
        if not is_meaningful_sheet(raw):
            continue

        header_row = find_best_header_row(raw)
        if header_row is None:
            continue
        try:
            df = pd.read_excel(xls, sheet_name=sheet, header=header_row)
        except Exception:
            continue

        df = df.dropna(axis=1, how="all")
        df.columns = normalize_names(list(df.columns))
        df = flatten_headers(df)
        df.columns = normalize_names(list(df.columns))

        col_w = match_column(list(df.columns), [r"(^|\s)(wohneinheit|top|wohnung|einheit|bezeichnung|objekt)\b"])
        col_wf = match_column(list(df.columns), [
            r"\bwohnnutzflaeche\b",
            r"\bwohnflaeche\s*\(warm\)\b",
            r"\bwohn.*(m2|m²|qm)",
            r"\bnutz.*(m2|m²|qm)",
            r"\bwf.*(m2|m²|qm)",
        ])
        col_t = match_column(list(df.columns), [
            r"\bfranzoe(s|z)ische.*(balkone|loggia|terrasse)",
            r"\bloggia\b",
            r"\bterr.*(m2|m²|qm)",
            r"\bbalkon.*(m2|m²|qm)",
        ])
        col_p = pick_price_column(list(df.columns))
        if not (col_w and col_p):
            continue

        out = pd.DataFrame()
        out["Wohnung"] = df[col_w].astype(str)
        out["Wohnflaeche_m2"] = df[col_wf].map(clean_number) if col_wf else pd.NA
        out["Terrasse_m2"] = df[col_t].map(clean_number).fillna(0) if col_t else 0
        out["Preis_EUR"] = df[col_p].map(clean_number)
        out = out.dropna(subset=["Preis_EUR"]).reset_index(drop=True)

        if len(out) > 0:
            best_df = out
            break
    return best_df

@app.get("/health")
def health():
    return jsonify({"ok": True})

@app.post("/upload-excel")
def upload_excel():
    global APARTMENTS
    if "file" not in request.files:
        return jsonify({"error": "Bitte eine Datei im Feld 'file' hochladen."}), 400

    f = request.files["file"]
    filename = (f.filename or "").lower()

    try:
        if filename.endswith(".csv"):
            df = pd.read_csv(f)
            df = normalize_df(df)
        else:
            data = f.read()
            try:
                df_try = pd.read_excel(io.BytesIO(data))
                df = normalize_df(df_try)
            except Exception:
                df = smart_parse_excel(data)
                if df is None:
                    raise ValueError(
                        "Konnte die nötigen Spalten nicht erkennen. "
                        "Bitte CSV mit Spalten [Wohnung, Wohnflaeche_m2, Terrasse_m2, Preis_EUR] verwenden "
                        "oder in Excel ein 'Upload'-Blatt mit genau diesen Spalten anlegen."
                    )
        APARTMENTS = []
        for i, row in df.iterrows():
            APARTMENTS.append({
                "id": int(i),
                "Wohnung": str(row.get("Wohnung", "")).strip(),
                "Wohnflaeche_m2": float(row["Wohnflaeche_m2"]) if pd.notna(row["Wohnflaeche_m2"]) else None,
                "Terrasse_m2": float(row["Terrasse_m2"]) if pd.notna(row["Terrasse_m2"]) else 0.0,
                "Preis_EUR": float(row["Preis_EUR"]) if pd.notna(row["Preis_EUR"]) else 0.0,
            })
        return jsonify({"count": len(APARTMENTS)})
    except Exception as e:
        return jsonify({"error": str(e)}), 400

@app.get("/apartments")
def apartments():
    return jsonify({"apartments": APARTMENTS})

def _isnum(x: Any) -> bool:
    try:
        return math.isfinite(float(x))
    except Exception:
        return False

@app.post("/calculate")
def calculate():
    try:
        body = request.get_json(force=True)
    except Exception:
        return jsonify({"error": "Ungültiges JSON."}), 400

    apartment_id = body.get("apartmentId")
    price = body.get("price")

    def num(x, default=None):
        try:
            if x is None:
                return default
            v = float(x)
            if not math.isfinite(v):
                return default
            return v
        except Exception:
            return default

    annual_rate = num(body.get("annualRatePct"), 4.0)
    term_years = int(num(body.get("termYears"), 30))
    income = num(body.get("householdNetMonthly"), 0.0)
    equity_pct = num(body.get("equityPercent"), 20.0) / 100.0
    extra_pct = num(body.get("extraCostsPercent"), 0.0) / 100.0

    if apartment_id is None and price is None:
        return jsonify({"error": "Bitte 'apartmentId' ODER 'price' angeben."}), 400

    if apartment_id is not None:
        apt = next((a for a in APARTMENTS if a["id"] == int(apartment_id)), None)
        if apt is None:
            return jsonify({"error": "Apartment nicht gefunden."}), 404
        price = apt.get("Preis_EUR")

    if not _isnum(price):
        return jsonify({"error": "Ungültiger Preis (leer oder nicht numerisch)."}), 400
    price = float(price)

    def annuity_payment(loan: float, annual_rate_pct: float, years: int) -> float:
        if loan <= 0:
            return 0.0
        r_month = (annual_rate_pct / 100.0) / 12.0
        n = years * 12
        if r_month == 0:
            return loan / n
        return loan * r_month / (1 - (1 + r_month) ** (-n))

    def max_loan_from_payment(monthly_payment: float, annual_rate_pct: float, years: int) -> float:
        r_month = (annual_rate_pct / 100.0) / 12.0
        n = years * 12
        if r_month == 0:
            return monthly_payment * n
        return monthly_payment * (1 - (1 + r_month) ** (-n)) / r_month

    equity_amount = price * equity_pct
    loan_amount = price - equity_amount
    monthly = annuity_payment(loan_amount, annual_rate, term_years)

    monthly_limit = income * 0.40 if income and income > 0 else None
    affordable = (monthly <= monthly_limit) if monthly_limit is not None else None

    max_price = None
    if monthly_limit is not None and (1 - equity_pct) > 0:
        max_loan = max_loan_from_payment(monthly_limit, annual_rate, term_years)
        max_price = max_loan / (1 - equity_pct)

    extra_costs_amount = price * extra_pct
    total_cash_needed = equity_amount + extra_costs_amount

    return jsonify({
        "inputs": {
            "price": round(price, 2),
            "annualRatePct": annual_rate,
            "termYears": term_years,
            "householdNetMonthly": income,
            "equityPercent": equity_pct * 100,
            "extraCostsPercent": extra_pct * 100
        },
        "results": {
            "equityAmount": round(equity_amount, 2),
            "loanAmount": round(loan_amount, 2),
            "monthlyPayment": round(monthly, 2),
            "monthlyLimit40pct": round(monthly_limit, 2) if monthly_limit is not None else None,
            "affordableUnder40pct": affordable,
            "maxAffordablePriceFromIncome": round(max_price, 2) if max_price is not None else None,
            "estimatedExtraCosts": round(extra_costs_amount, 2),
            "totalCashNeeded(EK+Nebenkosten)": round(total_cash_needed, 2)
        }
    })

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
