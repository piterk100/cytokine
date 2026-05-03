"""
pdf_extractor_v2.py
Czyta PDFy z folderu, ekstrahuje dane cytokinowe przez Claude API,
łączy z metadanymi z excela i zapisuje do tidy xlsx.

Funkcje:
- Checkpoint po każdym artykule (resume po przerwaniu)
- Logowanie kosztów per artykuł i sumarycznie
- Osobny arkusz dla błędów i pominiętych PDFów

Użycie:
    python pdf_extractor_v2.py
    python pdf_extractor_v2.py --limit 5        # test na 5 artykułach
    python pdf_extractor_v2.py --reset          # usuń checkpoint i zacznij od nowa

Wymagania:
    pip install pandas openpyxl anthropic
"""

import os
import re
import json
import base64
import time
import argparse
import pandas as pd
import anthropic
from pathlib import Path

# ─── KONFIGURACJA ────────────────────────────────────────────────────────────
API_KEY         = os.environ.get("ANTHROPIC_API_KEY", "")  # set ANTHROPIC_API_KEY env var
PDF_FOLDER      = "/Users/piotr/Desktop/brak"
MATCH_FILE      = "/Users/piotr/Documents/python_projects/cytokine/pdf_mapping_new.xlsx"
META_FILE       = "/Users/piotr/Downloads/artykuły_do_włączenia_po_abstrakcie.xlsx"
META_SHEET      = "artykuły_do_włączenia_10_02_26"
OUTPUT_FILE     = "/Users/piotr/Documents/python_projects/cytokine/output_pdf_tidy_test_new.xlsx"
CHECKPOINT_FILE = "/Users/piotr/Documents/python_projects/cytokine/checkpoint_new.json"
API_MODEL       = "claude-sonnet-4-6"
MAX_TOKENS      = 16000   # startowy limit; skrypt automatycznie zwiększa przy błędzie
SLEEP_BETWEEN   = 2   # sekundy między requestami

# Ceny Sonnet ($/1M tokenów)
PRICE_INPUT  = 3.0
PRICE_OUTPUT = 15.0

# ─── PROMPT ──────────────────────────────────────────────────────────────────
EXTRACT_PROMPT = """Jesteś ekspertem ekstrakcji danych z artykułów naukowych o endometriozie.

Przeanalizuj załączony artykuł PDF i wyekstrahuj WSZYSTKIE pomiary cytokin, chemokin i czynników wzrostu.

ZWRÓĆ WYŁĄCZNIE tablicę JSON (bez żadnego tekstu przed ani po), gdzie każdy element to JEDEN pomiar:

[
  {
    "cytokina_oryginalna": "dokładna nazwa z artykułu np. IL-6, MCP-1, TNF-α",
    "tkanka": "serum/plasma/PF/follicular fluid/endometrial tissue/urine/inne",
    "metoda": "ELISA/Luminex/CBA/Western blot/inne",
    "grupa_ekspozycji": "dokładna nazwa grupy z artykułu np. endometriosis/control/stage I/affected/unaffected",
    "status_choroby": "endometriosis undefined/endometriosis stage I-II/endometriosis stage III-IV/endometriosis stage I/endometriosis stage II/endometriosis stage III/endometriosis stage IV/endometriosis OE/endometriosis DIE/endometriosis PE/healthy fertile/healthy infertile/healthy undefined/healthy benign conditions/other",
    "typ_statystyki": "mean/median",
    "srednia": liczba lub null,
    "odchylenie": liczba lub null,
    "typ_odchylenia": "SD/SEM" lub null,
    "mediana": liczba lub null,
    "min": liczba lub null,
    "max": liczba lub null,
    "q1": liczba lub null,
    "q3": liczba lub null,
    "jednostka": "pg/mL/ng/mL/pg/mg protein/ratio/AU/inne" lub null,
    "n": liczba całkowita lub null,
    "parse_fragment": "dosłowny fragment tekstu lub tabeli skąd pochodzi wartość (max 200 znaków)",
    "uwagi": "tu wpisz wszelkie wątpliwości np. wartość z wykresu, brak jednostek, poniżej LOQ"
  }
]

ZASADY EKSTRAKCJI:
1. KAŻDA unikalna kombinacja (cytokina + grupa + tkanka) = OSOBNY rekord.
   - ta sama cytokina w surowicy i płynie otrzewnowym → 2 rekordy
   - ta sama cytokina w grupie endo i kontrolnej → 2 rekordy
   - ta sama cytokina w stadium I i stadium II → 2 rekordy
2. Separuj grupy: nie łącz "endo vs control" w jeden rekord — zrób dwa.
3. Jeśli artykuł podaje MEAN ± SD → srednia + odchylenie + typ_odchylenia="SD", mediana=null
4. Jeśli artykuł podaje MEDIAN [Q1; Q3] → mediana + q1 + q3, srednia=null
5. Jeśli artykuł podaje MEDIAN (MIN-MAX) → mediana + min + max, q1=null, q3=null
6. Liczby: używaj KROPKI jako separatora dziesiętnego (nie przecinka).
7. Jeśli wartość poniżej limitu detekcji → wszystkie pola liczbowe null, uwagi="below LOQ"
8. Jeśli wartość jest TYLKO na wykresie (bez liczb w tekście lub tabeli) → POMIŃ ten rekord całkowicie. Nie zwracaj go w tablicy JSON. Akceptuj WYŁĄCZNIE wartości numeryczne z tekstu lub tabel.
9. Normalizuj tkankę: "peritoneal fluid"/"PF"/"płyn otrzewnowy" → "PF"
   "peripheral blood"/"serum"/"surowica" → "serum"; "plasma" → "plasma"
10. NIE pomijaj cytokin bez istotności statystycznej — wyekstrahuj WSZYSTKIE wartości numeryczne z tekstu i tabel, niezależnie od wartości p.
11. Tabela z wieloma stadiami (I, II, III, IV) → osobny rekord dla każdego stadium.
12. Pole "n" = liczebność grupy jeśli podana w artykule.
13. ZWRÓĆ WYŁĄCZNIE TABLICĘ JSON. Żadnego tekstu, wyjaśnień, markdown.
"""

# ─── SŁOWNIK CYTOKIN ─────────────────────────────────────────────────────────
CYTOKINE_DICT = {
    "IL6": "IL6", "IL-6": "IL6", "INTERLEUKIN 6": "IL6", "INTERLEUKIN-6": "IL6",
    "IL1B": "IL1B", "IL-1B": "IL1B", "IL-1BETA": "IL1B", "IL-1β": "IL1B", "IL1BETA": "IL1B",
    "IL1A": "IL1A", "IL-1A": "IL1A", "IL-1α": "IL1A",
    "IL-1RA": "IL1RA", "IL1RA": "IL1RA", "IL-1RN": "IL1RA", "IL1RN": "IL1RA",
    "IL2": "IL2", "IL-2": "IL2",
    "IL4": "IL4", "IL-4": "IL4",
    "IL5": "IL5", "IL-5": "IL5",
    "IL7": "IL7", "IL-7": "IL7",
    "IL8": "IL8", "IL-8": "IL8", "CXCL8": "IL8",
    "IL9": "IL9", "IL-9": "IL9",
    "IL10": "IL10", "IL-10": "IL10",
    "IL12": "IL12", "IL-12": "IL12", "IL-12 (P70)": "IL12", "IL12P70": "IL12",
    "IL13": "IL13", "IL-13": "IL13",
    "IL15": "IL15", "IL-15": "IL15",
    "IL17": "IL17A", "IL-17": "IL17A", "IL17A": "IL17A", "IL-17A": "IL17A", "IL-17α": "IL17A",
    "IL18": "IL18", "IL-18": "IL18",
    "IL21": "IL21", "IL-21": "IL21",
    "IL22": "IL22", "IL-22": "IL22",
    "IL23": "IL23", "IL-23": "IL23",
    "IL33": "IL33", "IL-33": "IL33",
    "TNF-A": "TNF", "TNF-α": "TNF", "TNF-ALPHA": "TNF", "TNFA": "TNF",
    "TNF": "TNF", "TNFα": "TNF", "TNF-a": "TNF",
    "TGF-B": "TGF-B1", "TGF-β": "TGF-B1", "TGF-B1": "TGF-B1", "TGF-β1": "TGF-B1",
    "IFN-G": "IFNG", "IFN-γ": "IFNG", "IFN-GAMMA": "IFNG", "IFNG": "IFNG",
    "IFN-A": "IFNA", "IFN-α": "IFNA",
    "CCL2": "CCL2", "MCP-1": "CCL2", "MCP1": "CCL2",
    "CCL3": "CCL3", "MIP-1α": "CCL3", "MIP-1A": "CCL3", "MIP-1ALPHA": "CCL3",
    "CCL4": "CCL4", "MIP-1β": "CCL4", "MIP-1B": "CCL4", "MIP-1BETA": "CCL4",
    "CCL5": "CCL5", "RANTES": "CCL5",
    "CCL11": "CCL11", "EOTAXIN": "CCL11",
    "CCL20": "CCL20", "MIP-3A": "CCL20",
    "CXCL9": "CXCL9", "MIG": "CXCL9",
    "CXCL10": "CXCL10", "IP-10": "CXCL10",
    "CXCL12": "CXCL12", "SDF-1": "CXCL12",
    "CSF1": "CSF1", "M-CSF": "CSF1",
    "CSF2": "CSF2", "GM-CSF": "CSF2", "GMCSF": "CSF2",
    "CSF3": "CSF3", "G-CSF": "CSF3", "GCSF": "CSF3",
    "VEGF": "VEGF", "VEGF-A": "VEGF", "VEGFA": "VEGF",
    "FGF2": "FGF2", "FGF-2": "FGF2", "FGF-B": "FGF2", "FGF-β": "FGF2",
    "PDGFB": "PDGFB", "PDGF-BB": "PDGFB",
    "MIF": "MIF", "MMIF": "MIF",
    "HIF1A": "HIF1A", "HIF-1α": "HIF1A", "HIF-1A": "HIF1A",
    "NEOPTERIN": "NEOPTERIN",
    "LEPTIN": "LEPTIN",
    "CHEMERIN": "CHEMERIN",
    "HMGB1": "HMGB1",
    "IL1RAP": "IL1RAP",
    # Inne markery biologiczne raportowane w artykułach o endometriozie
    "YKL-40": "YKL40", "YKL40": "YKL40", "CHI3L1": "YKL40",
    "IL-37": "IL37", "IL37": "IL37",
    "IL-38": "IL38", "IL38": "IL38",
    "IL-36": "IL36", "IL36": "IL36",
    "IL-34": "IL34", "IL34": "IL34",
    "IL-32": "IL32", "IL32": "IL32",
    "IL-31": "IL31", "IL31": "IL31",
    "IL-26": "IL26", "IL-26": "IL26",
    "IL-20": "IL20", "IL20": "IL20",
    "IL-19": "IL19", "IL19": "IL19",
}


def normalize_cytokine(name: str) -> str | None:
    if not name:
        return None
    key = name.strip().upper()
    for greek, lat in [('β','B'),('α','A'),('γ','G'),('δ','D'),('Β','B'),('Α','A'),('Γ','G')]:
        key = key.replace(greek, lat)
    return CYTOKINE_DICT.get(key)


def pdf_to_base64(pdf_path: Path) -> str:
    with open(pdf_path, "rb") as f:
        return base64.standard_b64encode(f.read()).decode("utf-8")


def extract_from_pdf(pdf_path: Path, client: anthropic.Anthropic) -> tuple[list[dict], dict]:
    try:
        pdf_b64 = pdf_to_base64(pdf_path)
    except Exception as e:
        return [{"uwagi": f"Blad odczytu PDF: {e}", "parse_fragment": ""}], {}

    token_limits = [MAX_TOKENS, 32000, 64000]

    for attempt, token_limit in enumerate(token_limits):
        if attempt > 0:
            print(f"  [RETRY] proba {attempt+1}/{len(token_limits)}, max_tokens={token_limit}")

        text = ""
        try:
            response = client.messages.create(
                model=API_MODEL,
                max_tokens=token_limit,
                messages=[{
                    "role": "user",
                    "content": [
                        {
                            "type": "document",
                            "source": {
                                "type": "base64",
                                "media_type": "application/pdf",
                                "data": pdf_b64,
                            },
                        },
                        {
                            "type": "text",
                            "text": EXTRACT_PROMPT,
                        }
                    ],
                }],
            )

            usage = response.usage
            input_tokens  = usage.input_tokens
            output_tokens = usage.output_tokens
            cost_usd = (input_tokens * PRICE_INPUT + output_tokens * PRICE_OUTPUT) / 1_000_000
            cost_info = {
                "input_tokens":  input_tokens,
                "output_tokens": output_tokens,
                "cost_usd":      round(cost_usd, 5),
            }

            text = response.content[0].text.strip()
            text = re.sub(r"^```(?:json)?\s*", "", text)
            text = re.sub(r"\s*```$", "", text)

            try:
                records = json.loads(text)
            except json.JSONDecodeError as e:
                print(f"  [JSON ERROR attempt {attempt+1}] {e} | Proba naprawy urwanego JSON...")
                # Naprawa: znajdz ostatni kompletny rekord
                last_brace = text.rfind("}")
                if last_brace > 0:
                    truncated = text[:last_brace + 1].rstrip()
                    if not truncated.endswith("]"):
                        truncated += "]"
                    truncated = re.sub(r",\s*]", "]", truncated)
                    try:
                        records = json.loads(truncated)
                        print(f"  [JSON NAPRAWA OK] odzyskano {len(records) if isinstance(records, list) else 1} rekordow")
                    except json.JSONDecodeError:
                        # Naprawa nieudana - retry z wiekszym limitem jesli mozliwe
                        if attempt < len(token_limits) - 1:
                            print(f"  [JSON NAPRAWA FAIL] zwiekszam limit tokenow...")
                            time.sleep(3)
                            continue
                        return [{"uwagi": f"Blad JSON po wszystkich probach: {e}", "parse_fragment": text[:200]}], {}
                else:
                    if attempt < len(token_limits) - 1:
                        time.sleep(3)
                        continue
                    return [{"uwagi": f"Blad JSON: {e}", "parse_fragment": text[:200]}], {}

            records = records if isinstance(records, list) else [records]
            records = [r for r in records if "wykres" not in str(r.get("uwagi", "")).lower()]

            if not records:
                return [{"uwagi": "brak surowych danych - wartosci tylko na wykresach lub brak tabel", "parse_fragment": ""}], cost_info

            return records, cost_info

        except Exception as e:
            print(f"  [API ERROR attempt {attempt+1}] {e}")
            if attempt < len(token_limits) - 1:
                time.sleep(5)
                continue
            return [{"uwagi": f"Blad API: {e}", "parse_fragment": ""}], {}

    return [{"uwagi": "Blad - wszystkie proby wyczerpane", "parse_fragment": ""}], {}


def build_row(api_rec: dict, meta: dict) -> dict:
    cyt_orig = api_rec.get("cytokina_oryginalna", "")
    cyt_std  = normalize_cytokine(cyt_orig)

    numeric  = ("srednia","odchylenie","mediana","min","max","q1","q3")
    all_null = all(api_rec.get(f) is None for f in numeric)
    uwagi    = str(api_rec.get("uwagi", ""))
    brak_danych = "brak surowych danych" in uwagi.lower()

    # Jeśli cytokina nie jest w słowniku — dopisz powód do uwag
    if not cyt_std and not brak_danych:
        uwagi = (uwagi + "; " if uwagi else "") + f"nieznana cytokina: '{cyt_orig}' — nie ma w słowniku cytokin, wymaga ręcznej weryfikacji"

    # brak istotności statystycznej NIE jest powodem do weryfikacji
    wymaga   = (
        not brak_danych and (
            not cyt_std or
            all_null or
            any(w in uwagi.lower() for w in ["błąd","error","below loq"])
        )
    )

    authors_raw  = str(meta.get("authors", ""))
    first_author = authors_raw.split(" and ")[0].split(",")[0].strip()

    return {
        "ID_Artykulu":                   meta.get("key", ""),
        "Tytul":                         meta.get("title", ""),
        "Rok":                           meta.get("year", ""),
        "Pierwszy_autor":                first_author,
        "DOI":                           meta.get("doi", ""),
        "Cytokina":                      cyt_std or "",
        "Cytokina_oryginalna":           cyt_orig,
        "Tkanka":                        api_rec.get("tkanka", ""),
        "Metoda":                        api_rec.get("metoda", meta.get("Metoda", "")),
        "Grupa_ekspozycji":              api_rec.get("grupa_ekspozycji", ""),
        "Status_choroby":                api_rec.get("status_choroby", ""),
        "Typ_statystyki":                api_rec.get("typ_statystyki", ""),
        "Srednia":                       api_rec.get("srednia"),
        "Odchylenie":                    api_rec.get("odchylenie"),
        "Typ_odchylenia":                api_rec.get("typ_odchylenia"),
        "Mediana":                       api_rec.get("mediana"),
        "Min":                           api_rec.get("min"),
        "Max":                           api_rec.get("max"),
        "Q1":                            api_rec.get("q1"),
        "Q3":                            api_rec.get("q3"),
        "Jednostka":                     api_rec.get("jednostka"),
        "Parse_fragment":                api_rec.get("parse_fragment", ""),
        "Comparison_oryginalne":         meta.get("comparison", ""),
        "Endometriosis_type_oryginalny": meta.get("Endometriosis type", ""),
        "Keywords":                      meta.get("keywords", ""),
        "Uwagi":                         uwagi,
        "Wymaga_weryfikacji":            "brak_danych" if brak_danych else ("tak" if wymaga else "nie"),
        "N":                             api_rec.get("n"),
    }


def load_checkpoint(path: str) -> dict:
    p = Path(path)
    if p.exists():
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"done": [], "rows": [], "costs": [], "skipped": []}


def save_checkpoint(path: str, data: dict):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2, default=str)



def merge_mean_median(df: pd.DataFrame) -> pd.DataFrame:
    """
    Scala zduplikowane rekordy gdzie ta sama cytokina+grupa+tkanka+artykuł
    ma osobne wiersze dla mean i median.
    Wynik: jeden wiersz z Typ_statystyki = "mean + median".
    """
    if df.empty:
        return df

    key_cols = ["ID_Artykulu", "Cytokina", "Cytokina_oryginalna", "Tkanka", "Grupa_ekspozycji"]
    # Tylko kolumny które istnieją
    key_cols = [c for c in key_cols if c in df.columns]

    mean_cols   = ["Srednia", "Odchylenie", "Typ_odchylenia"]
    median_cols = ["Mediana", "Min", "Max", "Q1", "Q3"]

    merged_rows = []
    used_indices = set()

    for idx, row in df.iterrows():
        if idx in used_indices:
            continue

        typ = str(row.get("Typ_statystyki", "")).lower()

        # Szukaj pasującego partnera tylko dla wierszy mean lub median
        if typ not in ("mean", "median"):
            merged_rows.append(row.to_dict())
            used_indices.add(idx)
            continue

        # Znajdz kandydatów z odwrotnym typem statystyki
        partner_typ = "median" if typ == "mean" else "mean"
        mask = df["Typ_statystyki"].str.lower() == partner_typ
        for kcol in key_cols:
            mask = mask & (df[kcol] == row[kcol])
        candidates = df[mask & ~df.index.isin(used_indices)]

        if candidates.empty:
            # Brak partnera — zostaw jak jest
            merged_rows.append(row.to_dict())
            used_indices.add(idx)
            continue

        # Bierz pierwszego kandydata
        partner = candidates.iloc[0]
        partner_idx = candidates.index[0]

        # Ustal który jest mean a który median
        if typ == "mean":
            mean_row, median_row = row, partner
        else:
            mean_row, median_row = partner, row

        # Scal w jeden wiersz
        merged = row.to_dict()
        merged["Typ_statystyki"] = "mean + median"
        for col in mean_cols:
            merged[col] = mean_row.get(col)
        for col in median_cols:
            merged[col] = median_row.get(col)
        # Uwagi z obu wierszy
        uwagi_parts = [str(mean_row.get("Uwagi","")), str(median_row.get("Uwagi",""))]
        merged["Uwagi"] = "; ".join(u for u in uwagi_parts if u and u != "nan")

        # N i Jednostka - weź z pierwszego niepustego
        for col in ["N", "Jednostka"]:
            val_mean   = mean_row.get(col)
            val_median = median_row.get(col)
            if pd.notna(val_mean) and val_mean not in (None, "", "nan"):
                merged[col] = val_mean
            elif pd.notna(val_median) and val_median not in (None, "", "nan"):
                merged[col] = val_median

        merged_rows.append(merged)
        used_indices.add(idx)
        used_indices.add(partner_idx)

    result = pd.DataFrame(merged_rows)
    n_merged = len(df) - len(result)
    if n_merged > 0:
        print(f"  [MERGE] Scalono {n_merged} zduplikowanych wierszy mean/median")
    return result


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--limit", type=int, default=None, help="Ogranicz do N artykułów (test)")
    parser.add_argument("--reset", action="store_true", help="Usuń checkpoint i zacznij od nowa")
    args = parser.parse_args()

    client = anthropic.Anthropic(api_key=API_KEY)
    pdf_folder = Path(PDF_FOLDER)

    if args.reset:
        Path(CHECKPOINT_FILE).unlink(missing_ok=True)
        print("Checkpoint usunięty — zaczynam od nowa.")

    cp       = load_checkpoint(CHECKPOINT_FILE)
    done_set = set(cp["done"])
    all_rows = cp["rows"]
    costs    = cp["costs"]
    skipped  = cp["skipped"]
    print(f"Checkpoint: {len(done_set)} artykułów już przetworzonych.")

    print("Wczytywanie tabeli matchującej...")
    df_match   = pd.read_excel(MATCH_FILE)
    match_dict = {}
    for _, row in df_match.iterrows():
        fname = str(row.get("pdf_file", "")).strip()
        mid   = str(row.get("matched_id", "")).strip()
        if fname and mid and mid != "nan":
            match_dict[fname] = mid
    print(f"  Dopasowań: {len(match_dict)}")

    print("Wczytywanie metadanych...")
    df_meta   = pd.read_excel(META_FILE, sheet_name=META_SHEET)
    meta_dict = {}
    for _, row in df_meta.iterrows():
        k = str(row.get("key", "")).strip()
        if k:
            meta_dict[k] = row.to_dict()
    print(f"  Artykułów: {len(meta_dict)}")

    pdf_files = sorted(pdf_folder.glob("*.pdf"))
    if args.limit:
        pdf_files = pdf_files[:args.limit]
    print(f"PDFów do sprawdzenia: {len(pdf_files)}")

    total_cost = sum(c.get("cost_usd", 0) for c in costs)

    for i, pdf_path in enumerate(pdf_files):
        fname = pdf_path.name

        if fname in done_set:
            print(f"[{i+1}/{len(pdf_files)}] SKIP: {fname}")
            continue

        matched_id = match_dict.get(fname)
        if not matched_id:
            print(f"[{i+1}/{len(pdf_files)}] BRAK DOPASOWANIA: {fname}")
            skipped.append({"pdf_file": fname, "powod": "brak dopasowania"})
            done_set.add(fname)
            save_checkpoint(CHECKPOINT_FILE, {"done": list(done_set), "rows": all_rows, "costs": costs, "skipped": skipped})
            continue

        meta = meta_dict.get(matched_id, {})
        if not meta:
            print(f"[{i+1}/{len(pdf_files)}] BRAK METADANYCH id={matched_id}: {fname}")
            skipped.append({"pdf_file": fname, "powod": f"brak metadanych id={matched_id}"})
            done_set.add(fname)
            save_checkpoint(CHECKPOINT_FILE, {"done": list(done_set), "rows": all_rows, "costs": costs, "skipped": skipped})
            continue

        title_short = str(meta.get("title", ""))[:55]
        print(f"[{i+1}/{len(pdf_files)}] {fname}")
        print(f"  → {matched_id} | {title_short}...")

        api_records, cost_info = extract_from_pdf(pdf_path, client)
        n_rec      = len(api_records)
        cost_usd   = cost_info.get("cost_usd", 0)
        total_cost += cost_usd

        costs.append({
            "pdf_file":      fname,
            "matched_id":    matched_id,
            "input_tokens":  cost_info.get("input_tokens", 0),
            "output_tokens": cost_info.get("output_tokens", 0),
            "cost_usd":      cost_usd,
            "n_records":     n_rec,
        })
        print(f"  ← {n_rec} rekordów | ${cost_usd:.4f} | łącznie: ${total_cost:.4f}")

        for rec in api_records:
            all_rows.append(build_row(rec, meta))

        done_set.add(fname)
        save_checkpoint(CHECKPOINT_FILE, {
            "done":    list(done_set),
            "rows":    all_rows,
            "costs":   costs,
            "skipped": skipped,
        })

        time.sleep(SLEEP_BETWEEN)

    # Finalizacja
    print(f"\n{'='*55}")
    print(f"Łącznie przetworzonych: {len(done_set)}")
    print(f"Łączny koszt API:       ${total_cost:.4f}")

    df_all  = pd.DataFrame(all_rows)
    df_cost = pd.DataFrame(costs)
    df_skip = pd.DataFrame(skipped)

    for col in ["Srednia","Odchylenie","Mediana","Min","Max","Q1","Q3","N"]:
        if col in df_all.columns:
            df_all[col] = pd.to_numeric(df_all[col], errors="coerce")

    df_all = merge_mean_median(df_all)

    df_ok   = df_all[df_all["Wymaga_weryfikacji"] == "nie"].copy()
    df_ver  = df_all[df_all["Wymaga_weryfikacji"] == "tak"].copy()
    df_brak = df_all[df_all["Wymaga_weryfikacji"] == "brak_danych"].copy()

    print(f"Dane OK:        {len(df_ok)} wierszy")
    print(f"Weryfikacja:    {len(df_ver)} wierszy")
    print(f"Brak danych:    {len(df_brak)} wierszy")
    print(f"Pominięte:      {len(df_skip)}")
    print(f"Zapis: {OUTPUT_FILE}")

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df_ok.to_excel(writer,   sheet_name="Dane_tidy",      index=False)
        df_ver.to_excel(writer,  sheet_name="Do_weryfikacji", index=False)
        df_brak.to_excel(writer, sheet_name="Brak_danych",    index=False)
        df_skip.to_excel(writer, sheet_name="Pominiete",      index=False)
        df_cost.to_excel(writer, sheet_name="Koszty_API",     index=False)

    print("Gotowe!")


if __name__ == "__main__":
    main()