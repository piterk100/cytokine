"""
sample_size_extractor.py
Reads a tidy output xlsx, finds PDFs for each article, extracts sample sizes
using Claude API, and saves an updated xlsx with N (per-row sample size) and PDF_found columns.

Usage:
    /opt/homebrew/bin/python3.11 sample_size_extractor.py
"""

import os
import json
import re
import anthropic
from rapidfuzz import process, fuzz
import pandas as pd
from pathlib import Path
from pypdf import PdfReader

# ─── KONFIGURACJA ────────────────────────────────────────────────────────────
PDF_FOLDER   = "/Users/piotr/Desktop/pdfs_all"
PDF_MAPPING  = "/Users/piotr/Documents/python_projects/cytokine/pdf_mapping.xlsx"
INPUT_TIDY   = "/Users/piotr/Documents/python_projects/cytokine/output_tidy_4.xlsx"
OUTPUT_FILE  = "/Users/piotr/Documents/python_projects/cytokine/output_tidy_4_N_4.xlsx"
API_KEY      = os.environ.get("ANTHROPIC_API_KEY", "")  # set ANTHROPIC_API_KEY env var
API_MODEL    = "claude-haiku-4-5-20251001"
MAX_TOKENS   = 2000
LIMIT        = None  # liczba artykułów do przetworzenia (None = wszystkie)


def load_pdf_mapping(mapping_path: str, pdf_folder: str) -> dict[str, str]:
    """Loads pdf_mapping.xlsx and returns {article_id: full_pdf_path}."""
    df = pd.read_excel(mapping_path, sheet_name="Dopasowane")
    folder = Path(pdf_folder)
    mapping = {}
    for _, row in df.iterrows():
        article_id = str(row.get("matched_id", "")).strip()
        pdf_file = str(row.get("pdf_file", "")).strip()
        if article_id and pdf_file:
            mapping[article_id] = str(folder / pdf_file)
    return mapping


def extract_text(pdf_path: str) -> str:
    """Extracts text from first 5 pages of a PDF."""
    try:
        reader = PdfReader(pdf_path)
        pages = reader.pages[:5]
        return "\n".join(page.extract_text() or "" for page in pages)
    except Exception:
        return ""


def map_n_to_row(grupa_ekspozycji: str, n_groups_dict: dict, threshold: int = 80) -> int | None:
    """Maps Grupa_ekspozycji to a sample size.

    Claude was asked to use exact Grupa_ekspozycji names as keys, so direct lookup
    is tried first; fuzzy match is a fallback for minor formatting differences.
    """
    if not n_groups_dict:
        return None
    g = str(grupa_ekspozycji).strip()
    if not g or g.lower() == "nan":
        return None
    # Direct match first
    if g in n_groups_dict:
        v = n_groups_dict[g]
        return int(v) if v is not None else None
    # Fuzzy fallback
    keys = list(n_groups_dict.keys())
    result = process.extractOne(g, keys, scorer=fuzz.token_sort_ratio)
    if result and result[1] >= threshold:
        v = n_groups_dict[result[0]]
        return int(v) if v is not None else None
    return None


def has_any_value(d: dict) -> bool:
    """Returns True if any value in the dict is not None."""
    return any(v is not None for v in d.values())


def _build_prompt(pdf_text: str, slice_len: int, group_names: list[str] | None) -> str:
    text_slice = pdf_text[:slice_len]
    if group_names:
        groups_lines = "\n".join(f'  - "{g}"' for g in group_names)
        return (
            "This is a scientific paper about endometriosis. "
            "I have labelled the study groups as follows:\n"
            f"{groups_lines}\n\n"
            "For each label above, identify the corresponding group in the paper text "
            "(the paper may use different terminology). "
            "Common aliases: "
            "'endometriosis' = 'endo', 'women with endometriosis', 'cases'; "
            "'healthy' = 'controls', 'control group', 'healthy women'; "
            "'PCOS' = 'polycystic ovary syndrome'; "
            "'unexplained infertility' = 'unexplained infertility group', 'idiopathic infertility'. "
            "If you cannot find a specific group size, look for the total study population and divide "
            "by number of groups if reasonable, or return null for that group.\n"
            "Return ONLY a JSON object — no explanation, no markdown, nothing else. "
            "The keys must be EXACTLY my labels as listed above (copy them character for character). "
            "Values are integers or null.\n"
            "Example for labels [\"endo\", \"control\"]: {\"endo\": 45, \"control\": 30}\n\n"
            "Text:\n" + text_slice
        )
    else:
        return (
            "From this scientific paper about endometriosis, extract sample sizes "
            "(number of participants) for each study group. "
            "Return ONLY a JSON object where keys are group names and values are integers. "
            "Example: {\"endometriosis\": 45, \"control\": 30}. If nothing found return {}.\n\n"
            "Text:\n" + text_slice
        )


def _call_api(prompt: str, client: anthropic.Anthropic) -> dict:
    response = client.messages.create(
        model=API_MODEL,
        max_tokens=MAX_TOKENS,
        messages=[{"role": "user", "content": prompt}],
    )
    text = response.content[0].text.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    m = re.search(r"\{.*\}", text, re.DOTALL)
    if m:
        text = m.group(0)
    return json.loads(text)


def get_sample_sizes(pdf_text: str, article_id: str, client: anthropic.Anthropic,
                     group_names: list[str] | None = None) -> dict:
    """Calls Claude API to extract sample sizes, retrying with longer text slices if needed.

    Tries slices of 5000, 8000, 12000 characters in sequence, stopping as soon as at
    least one non-None value is found.
    """
    best = {}
    for slice_len in (5000, 8000, 12000):
        try:
            prompt = _build_prompt(pdf_text, slice_len, group_names)
            result = _call_api(prompt, client)
            if result:
                best = result
            if result and all(v is not None for v in result.values()):
                print(f"  [slice={slice_len}] {article_id}: {result}")
                return result
        except Exception as e:
            print(f"  [WARN] {article_id} (slice={slice_len}): API/parse error — {e}")
    if best:
        print(f"  [slice=12000, partial] {article_id}: {best}")
    return best


def main():
    if not INPUT_TIDY or not OUTPUT_FILE or not PDF_FOLDER or not PDF_MAPPING:
        raise ValueError("Uzupełnij PDF_FOLDER, PDF_MAPPING, INPUT_TIDY i OUTPUT_FILE w sekcji KONFIGURACJA")

    client = anthropic.Anthropic(api_key=API_KEY if API_KEY else None)

    # Load PDF mapping from pdf_matcher output
    print(f"Wczytywanie mapowania PDF: {PDF_MAPPING}")
    pdf_map = load_pdf_mapping(PDF_MAPPING, PDF_FOLDER)
    print(f"Załadowano {len(pdf_map)} dopasowań PDF\n")

    # Load both sheets
    sheets = {}
    for sheet in ("Dane_tidy", "Do_weryfikacji"):
        try:
            sheets[sheet] = pd.read_excel(INPUT_TIDY, sheet_name=sheet)
        except Exception as e:
            print(f"[WARN] Nie udało się wczytać arkusza '{sheet}': {e}")
            sheets[sheet] = pd.DataFrame()

    # Collect unique articles across both sheets
    all_dfs = [df for df in sheets.values() if not df.empty]
    if not all_dfs:
        raise ValueError("Brak danych w pliku wejściowym.")

    combined = pd.concat(all_dfs, ignore_index=True)

    # Build per-article list of unique Grupa_ekspozycji values
    article_groups: dict[str, list[str]] = (
        combined.groupby("ID_Artykulu")["Grupa_ekspozycji"]
        .apply(lambda s: sorted(s.dropna().astype(str).unique().tolist()))
        .to_dict()
    )
    article_groups = {str(k): v for k, v in article_groups.items()}

    unique_articles = list(article_groups.keys())
    if LIMIT:
        unique_articles = unique_articles[:LIMIT]
    total = len(unique_articles)
    found_count = 0
    results: dict[str, dict] = {}  # article_id → {"n_groups_dict": dict, "PDF_found": bool}

    for i, article_id in enumerate(unique_articles):
        pdf_path = pdf_map.get(article_id)
        pdf_found = pdf_path is not None and Path(pdf_path).exists()
        group_names = article_groups.get(article_id, [])

        if pdf_found:
            found_count += 1
            pdf_text = extract_text(pdf_path)
            n_groups = get_sample_sizes(pdf_text, article_id, client, group_names=group_names)
            pdf_name = Path(pdf_path).name
            print(f"[{i+1}/{total}] {article_id} ({pdf_name}) — N_groups: {n_groups}")
        else:
            n_groups = {}
            print(f"[{i+1}/{total}] {article_id} — brak PDF w mapowaniu")

        results[article_id] = {
            "n_groups_dict": n_groups,
            "PDF_found": pdf_found,
        }

    # Apply results to each sheet — map N per row based on Grupa_ekspozycji
    for sheet_name, df in sheets.items():
        if df.empty:
            continue
        df["N"] = df.apply(
            lambda r: map_n_to_row(
                r.get("Grupa_ekspozycji", ""),
                results.get(str(r.get("ID_Artykulu", "")), {}).get("n_groups_dict", {}),
            ),
            axis=1,
        ).astype("Int64")  # nullable integer (NaN instead of None)
        df["PDF_found"] = df["ID_Artykulu"].astype(str).map(
            lambda aid: results.get(aid, {}).get("PDF_found", False)
        )
        sheets[sheet_name] = df

    # Save output
    print(f"\nZapis do: {OUTPUT_FILE}")
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            if not df.empty:
                df.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Gotowe! PDF znaleziono dla {found_count}/{total} artykułów.")


if __name__ == "__main__":
    main()
