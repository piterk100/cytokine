"""
tidy_converter.py
Konwertuje tabelę artykuły_do_włączenia.xlsx → format tidy (jak out_demo.xlsx)
Używa Claude API do parsowania kolumny Levels.

Użycie:
    python tidy_converter.py <input.xlsx> <output.xlsx> [--api-key KEY]

Wymagania:
    pip install pandas openpyxl anthropic
"""

import os
import re
import json
import argparse
import pandas as pd
import anthropic
from pathlib import Path

# ─── KONFIGURACJA ────────────────────────────────────────────────────────────
API_KEY      = os.environ.get("ANTHROPIC_API_KEY", "")  # set ANTHROPIC_API_KEY env var
INPUT_FILE   = "/Users/piotr/Downloads/artykuły_do_włączenia_po_abstrakcie.xlsx"   # ← ścieżka do pliku wejściowego, np. "/Users/piotr/Documents/artykuły.xlsx"
OUTPUT_FILE  = "/Users/piotr/Documents/python_projects/cytokine/output_tidy_4.xlsx"   # ← ścieżka do pliku wyjściowego, np. "/Users/piotr/Documents/output_tidy.xlsx"
INPUT_SHEET  = "artykuły_do_włączenia_10_02_26"
API_MODEL    = "claude-haiku-4-5-20251001"
MAX_TOKENS   = 8000

# Słownik normalizacji cytokin (alias → std)
CYTOKINE_DICT = {
    # IL-6 family
    "IL6": "IL6", "IL-6": "IL6", "INTERLEUKIN 6": "IL6", "INTERLEUKIN-6": "IL6",
    "IL6R": "IL6R", "IL-6R": "IL6R",
    "LIF": "LIF",
    # IL-1 family
    "IL1B": "IL1B", "IL-1B": "IL1B", "IL-1Β": "IL1B", "IL1Β": "IL1B",
    "IL-1BETA": "IL1B", "IL1BETA": "IL1B", "IL-1β": "IL1B",
    "IL1A": "IL1A", "IL-1A": "IL1A", "IL-1Α": "IL1A",
    "IL-1RA": "IL1RA", "IL1RA": "IL1RA",
    "IL18": "IL18", "IL-18": "IL18",
    "IL33": "IL33", "IL-33": "IL33",
    "IL37": "IL37", "IL-37": "IL37",
    "IL38": "IL38", "IL-38": "IL38",
    "IL36A": "IL36A", "IL-36A": "IL36A",
    "IL36B": "IL36B", "IL-36B": "IL36B",
    "IL36G": "IL36G", "IL-36G": "IL36G",
    # IL-2 family
    "IL2": "IL2", "IL-2": "IL2",
    "IL15": "IL15", "IL-15": "IL15",
    "IL21": "IL21", "IL-21": "IL21",
    # IL-4 family
    "IL4": "IL4", "IL-4": "IL4",
    "IL13": "IL13", "IL-13": "IL13",
    # IL-12 family
    "IL12": "IL12", "IL-12": "IL12",
    "IL23": "IL23", "IL-23": "IL23",
    "IL27": "IL27", "IL-27": "IL27",
    "IL35": "IL35", "IL-35": "IL35",
    # IL-17 family
    "IL17": "IL17", "IL-17": "IL17", "INTERLEUKIN 17": "IL17",
    "IL17A": "IL17A", "IL-17A": "IL17A",
    "IL17F": "IL17F", "IL-17F": "IL17F",
    "IL25": "IL25", "IL-25": "IL25",
    # Other ILs
    "IL3": "IL3", "IL-3": "IL3",
    "IL5": "IL5", "IL-5": "IL5",
    "IL7": "IL7", "IL-7": "IL7",
    "IL8": "IL8", "IL-8": "IL8", "CXCL8": "IL8",
    "IL9": "IL9", "IL-9": "IL9",
    "IL10": "IL10", "IL-10": "IL10",
    "IL11": "IL11", "IL-11": "IL11",
    "IL16": "IL16", "IL-16": "IL16",
    "IL19": "IL19", "IL-19": "IL19",
    "IL20": "IL20", "IL-20": "IL20",
    "IL22": "IL22", "IL-22": "IL22",
    "IL24": "IL24", "IL-24": "IL24",
    "IL26": "IL26", "IL-26": "IL26",
    "IL31": "IL31", "IL-31": "IL31",
    "IL32": "IL32", "IL-32": "IL32",
    "IL34": "IL34", "IL-34": "IL34",
    # TNF family
    "TNF-A": "TNF-A", "TNF-α": "TNF-A", "TNF-Α": "TNF-A",
    "TNF-ALPHA": "TNF-A", "TNFA": "TNF-A", "TNF": "TNF-A",
    "TNF-a": "TNF-A", "TNFα": "TNF-A",
    "TNFB": "TNFB", "TNF-B": "TNFB", "LYMPHOTOXIN": "TNFB",
    "STNFR1": "STNFR1", "STNFR-I": "STNFR1",
    "STNFR2": "STNFR2", "STNFR-II": "STNFR2",
    # TGF family
    "TGF-B": "TGF-B", "TGF-β": "TGF-B", "TGF-BETA": "TGF-B",
    "TGF-B1": "TGF-B1", "TGF-β1": "TGF-B1", "TGF-BETA-1": "TGF-B1", "TGF-BETA1": "TGF-B1",
    "TGF-B2": "TGF-B2", "TGF-β2": "TGF-B2",
    "TGF-B3": "TGF-B3", "TGF-β3": "TGF-B3",
    "ACTIVIN A": "ACTIVIN A",
    "ACTIVIN B": "ACTIVIN B",
    # IFN family
    "IFN-G": "IFN-G", "IFN-γ": "IFN-G", "IFN-GAMMA": "IFN-G", "IFNG": "IFN-G",
    "IFN-A": "IFN-A", "IFN-α": "IFN-A", "IFN-ALPHA": "IFN-A",
    "IFN-B": "IFN-B", "IFN-β": "IFN-B", "IFN-BETA": "IFN-B",
    # Chemokines
    "CCL2": "CCL2", "MCP-1": "CCL2", "MCP1": "CCL2",
    "CCL5": "CCL5", "RANTES": "CCL5",
    "CCL7": "CCL7", "MCP-3": "CCL7",
    "CCL8": "CCL8", "MCP-2": "CCL8",
    "CCL11": "CCL11", "EOTAXIN": "CCL11", "EOTAXIN (CCL11)": "CCL11",
    "CCL20": "CCL20", "MIP-3ALPHA": "CCL20", "CCL20/MIP-3ALPHA": "CCL20",
    "CCR1": "CCR1",
    "CXCL9": "CXCL9", "MIG": "CXCL9",
    "CXCL10": "CXCL10", "IP-10": "CXCL10",
    "CXCL12": "CXCL12", "SDF-1": "CXCL12",
    "CXCL5": "CXCL5", "ENA-78": "CXCL5",
    # CSFs
    "CSF1": "CSF1", "CSF-1": "CSF1", "M-CSF": "CSF1", "MCSF": "CSF1",
    "CSF2": "CSF2", "GM-CSF": "CSF2", "GMCSF": "CSF2",
    "CSF3": "CSF3", "G-CSF": "CSF3", "GCSF": "CSF3",
    # Other cytokines
    "MIF": "MIF",
    "HMGB1": "HMGB1",
    "OSM": "OSM", "ONCOSTATIN M": "OSM",
    "TSLP": "TSLP",
    "BAFF": "BAFF",
    "TWEAK": "TWEAK",
    "TRAIL": "TRAIL",
    "IL1RAP": "IL1RAP", "SIL1RAP": "IL1RAP", "IL-1RAP": "IL1RAP",
    # From out_demo
    "LEPTIN": "LEPTIN",
    "CHEMERIN": "CHEMERIN",
    "VEGF": "VEGF", "VEGF-A": "VEGF", "VEGFA": "VEGF",
}


PARSE_PROMPT = """Jesteś asystentem do ekstrakcji danych z systematycznych przeglądów literatury.

Masz sparsować pole 'Levels' z artykułu naukowego o endometriozie i zwrócić JSON.

DANE WEJŚCIOWE:
- Cytokiny (pole 'cytokiny'): {cytokiny}
- Materiał biologiczny (pole 'Materiał'): {material}
- Metoda (pole 'Metoda'): {metoda}
- Levels (do sparsowania): {levels}
- Comparison (opis grupy kontrolnej): {comparison}
- Endometriosis type: {endo_type}

ZADANIE:
Zwróć tablicę JSON gdzie każdy element to jeden pomiar (cytokina × grupa × materiał):

[
  {{
    "cytokina_oryginalna": "dokładna nazwa cytokiny z tekstu",
    "tkanka": "materiał biologiczny (serum/PF/plasma/tissue/etc.)",
    "metoda": "metoda pomiaru",
    "grupa_ekspozycji": "endo/healthy/control/stage_I/etc.",
    "status_choroby": "endometriosis undefined/endometriosis stage I-II/healthy fertile/healthy infertile/healthy undefined/healthy benign conditions/other",
    "typ_statystyki": "mean/median/null",
    "srednia": liczba lub null,
    "odchylenie": liczba lub null,
    "typ_odchylenia": "SD/SEM/null",
    "mediana": liczba lub null,
    "min": liczba lub null,
    "max": liczba lub null,
    "q1": liczba lub null,
    "q3": liczba lub null,
    "jednostka": "pg/mL/ng/mL/etc. lub null",
    "parse_fragment": "fragment tekstu z którego wyekstrahowano tę wartość",
    "uwagi": "opcjonalne uwagi jeśli coś jest niejasne"
  }}
]

ZASADY:
1. Każda unikalna kombinacja (cytokina, grupa_ekspozycji, tkanka/materiał biologiczny) to OSOBNY element tablicy.
   Przykład: jeśli artykuł mierzy IL-6 zarówno w surowicy jak i w płynie otrzewnowym, to muszą powstać DWA oddzielne rekordy — każdy z własnym polem "tkanka".
   Podobnie: ta sama cytokina w tej samej tkance, ale w różnych grupach (np. endo vs healthy) → dwa oddzielne rekordy.
   Nie wolno łączyć różnych tkanek ani różnych grup w jednym rekordzie.
2. Separator ||| w Levels rozdziela różne pomiary. Każdy segment oddzielony przez ||| musi wygenerować co najmniej jeden rekord JSON. Nigdy nie łącz ani nie podsumowuj wielu segmentów ||| w jednym rekordzie.
3. Jeśli brak surowych wartości numerycznych → zwróć tablicę z jednym elementem gdzie wszystkie pola liczbowe = null i uwagi = "brak surowych wartości"
4. Jeśli Levels zawiera URL lub "cały panel" → uwagi = "do ręcznej weryfikacji"
5. Jeśli mediana z IQR: typ_statystyki="median", q1 i q3 wypełnione
6. Jeśli mediana z range: min i max wypełnione
7. Normalizuj tkankę: peritoneal fluid→PF, peripheral blood/serum→serum, plasma→plasma
8. ZWRÓĆ WYŁĄCZNIE tablicę JSON, bez żadnego tekstu przed ani po

"""


def normalize_cytokine(name: str) -> str:
    """Normalizuje nazwę cytokiny przez słownik."""
    key = name.strip().upper()
    # Normalize Greek letters to ASCII equivalents
    replacements = {
        'Β': 'B', 'β': 'B', 'Α': 'A', 'α': 'A',
        'Γ': 'G', 'γ': 'G', 'Δ': 'D', 'δ': 'D',
    }
    for greek, ascii_char in replacements.items():
        key = key.replace(greek.upper(), ascii_char).replace(greek.lower(), ascii_char)
    key = key.upper()
    return CYTOKINE_DICT.get(key, None)


def parse_levels_with_api(row: pd.Series, client: anthropic.Anthropic, source_id: str = "") -> list[dict]:
    """Wysyła wiersz do Claude API i zwraca listę sparsowanych rekordów."""
    prompt = PARSE_PROMPT.format(
        cytokiny=str(row.get("cytokiny", "")),
        material=str(row.get("Materiał", "")),
        metoda=str(row.get("Metoda", "")),
        levels=str(row.get("Levels", "")),
        comparison=str(row.get("comparison", "")),
        endo_type=str(row.get("Endometriosis type", "")),
    )

    levels_raw = str(row.get("Levels", ""))
    text = ""

    try:
        response = client.messages.create(
            model=API_MODEL,
            max_tokens=MAX_TOKENS,
            messages=[{"role": "user", "content": prompt}],
        )
        text = response.content[0].text.strip()

        # Wyczyść ewentualne markdown code blocks
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)

        records = json.loads(text)
        records = records if isinstance(records, list) else [records]

        if not records:
            print(f"[EMPTY RESPONSE] {source_id}: model returned empty array")
            return [{"uwagi": "model returned empty array", "parse_fragment": levels_raw[:200]}]

        numeric_fields = ("srednia", "odchylenie", "mediana", "min", "max", "q1", "q3")
        for rec in records:
            if all(rec.get(f) is None for f in numeric_fields):
                print(f"[NULL RECORD] {source_id}: all values null in record {rec}")

        return records

    except json.JSONDecodeError as e:
        print(f"[JSON ERROR] {source_id}: {e}\nRaw response: {text[:200]}")
        return [{"uwagi": f"Błąd parsowania JSON: {e}", "parse_fragment": levels_raw[:200]}]
    except Exception as e:
        return [{"uwagi": f"Błąd API: {e}", "parse_fragment": levels_raw[:200]}]


def build_tidy_row(api_record: dict, source_row: pd.Series) -> dict:
    """Łączy rekord z API z metadanymi źródłowego wiersza."""
    cyt_orig = api_record.get("cytokina_oryginalna", "")
    cyt_std = normalize_cytokine(cyt_orig) if cyt_orig else None

    return {
        "ID_Artykulu": source_row.get("key", ""),
        "Tytul": source_row.get("title", ""),
        "Rok": source_row.get("year", ""),
        "Pierwszy_autor": (
            lambda parts: f"{parts[0].strip()} {parts[1].strip()}"
            if len(parts) >= 2 else parts[0].strip()
        )(str(source_row.get("authors", "")).split(" and ")[0].split(",")),
        "DOI": source_row.get("doi", ""),
        "Cytokina": cyt_std,
        "Cytokina_oryginalna": cyt_orig,
        "Tkanka": api_record.get("tkanka", ""),
        "Metoda": api_record.get("metoda", source_row.get("Metoda", "")),
        "Grupa_ekspozycji": api_record.get("grupa_ekspozycji", ""),
        "Status_choroby": api_record.get("status_choroby", ""),
        "Typ_statystyki": api_record.get("typ_statystyki", ""),
        "Srednia": api_record.get("srednia"),
        "Odchylenie": api_record.get("odchylenie"),
        "Typ_odchylenia": api_record.get("typ_odchylenia"),
        "Mediana": api_record.get("mediana"),
        "Min": api_record.get("min"),
        "Max": api_record.get("max"),
        "Q1": api_record.get("q1"),
        "Q3": api_record.get("q3"),
        "Jednostka": api_record.get("jednostka"),
        "Parse_fragment": api_record.get("parse_fragment", ""),
        "Comparison_oryginalne": source_row.get("comparison", ""),
        "Endometriosis_type_oryginalny": source_row.get("Endometriosis type", ""),
        "Keywords": source_row.get("keywords", ""),
        "Uwagi": api_record.get("uwagi", ""),
        "Wymaga_weryfikacji": "tak" if (
            not cyt_std or
            api_record.get("typ_statystyki") not in ("mean", "median", None, "") or
            "weryfikacji" in str(api_record.get("uwagi", "")).lower() or
            "błąd" in str(api_record.get("uwagi", "")).lower()
        ) else "nie",
    }


def needs_verification(row: dict) -> bool:
    return row.get("Wymaga_weryfikacji") == "tak"


def main():
    parser = argparse.ArgumentParser(description="Konwertuje tabelę xlsx → format tidy")
    parser.add_argument("input", nargs="?", default=INPUT_FILE, help="Ścieżka do pliku wejściowego .xlsx")
    parser.add_argument("output", nargs="?", default=OUTPUT_FILE, help="Ścieżka do pliku wyjściowego .xlsx")
    parser.add_argument("--api-key", help="Klucz API Anthropic")
    parser.add_argument("--limit", type=int, default=None, help="Ogranicz liczbę artykułów (do testów)")
    args = parser.parse_args()

    if not args.input or not args.output:
        parser.error("Podaj ścieżki w argumentach lub uzupełnij INPUT_FILE/OUTPUT_FILE w sekcji KONFIGURACJA")

    # Inicjalizacja klienta API
    key = args.api_key or API_KEY or None
    client = anthropic.Anthropic(api_key=key) if key else anthropic.Anthropic()

    # Wczytaj dane
    print(f"Wczytywanie: {args.input}")
    df = pd.read_excel(args.input, sheet_name=INPUT_SHEET)
    print(f"Łącznie wierszy: {len(df)}")

    # Filtruj tylko Tak
    mask = df["decyzja"].str.strip().str.lower().isin(["tak"])
    df_tak = df[mask].copy()
    print(f"Wiersze 'Tak': {len(df_tak)}")

    if args.limit:
        df_tak = df_tak.head(args.limit)
        print(f"Ograniczono do {args.limit} artykułów (tryb testowy)")

    # Przetwarzanie
    all_rows = []
    for idx, (_, row) in enumerate(df_tak.iterrows()):
        title_short = str(row.get("title", ""))[:60]
        print(f"[{idx+1}/{len(df_tak)}] {title_short}...")

        levels = str(row.get("Levels", ""))
        if not levels or levels == "nan":
            all_rows.append(build_tidy_row(
                {"uwagi": "brak pola Levels", "parse_fragment": ""},
                row
            ))
            continue

        api_records = parse_levels_with_api(row, client, source_id=str(row.get("key", "")))
        for rec in api_records:
            all_rows.append(build_tidy_row(rec, row))

    df_all = pd.DataFrame(all_rows)
    df_tidy = df_all[~df_all["Wymaga_weryfikacji"].eq("tak")]
    df_verify = df_all[df_all["Wymaga_weryfikacji"].eq("tak")]

    print(f"\nDane_tidy: {len(df_tidy)} wierszy")
    print(f"Do_weryfikacji: {len(df_verify)} wierszy")

    # Słownik cytokin do arkusza
    dict_rows = [{"alias": k, "std": v} for k, v in CYTOKINE_DICT.items()]
    df_dict = pd.DataFrame(dict_rows)

    # Zapis
    print(f"Zapis do: {args.output}")
    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        df_tidy.to_excel(writer, sheet_name="Dane_tidy", index=False)
        df_verify.to_excel(writer, sheet_name="Do_weryfikacji", index=False)
        df_dict.to_excel(writer, sheet_name="Slownik_cytokin", index=False)

    print("Gotowe!")


if __name__ == "__main__":
    main()
