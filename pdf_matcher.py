"""
pdf_matcher.py
Tworzy mapowanie: nazwa pliku PDF → ID artykułu + tytuł z bazy danych.

Strategia dopasowania (kolejność priorytetów):
  0. Metadane PDF (pole /Title) → fuzzy match tytułu
  1. DOI w nazwie pliku (replace / → _)
  2. Fuzzy match nazwy pliku do tytułu artykułu (token_sort_ratio)
  3. Fuzzy match tekstu z 1. strony PDF (2000 znaków, token_sort_ratio)
  4. Fuzzy match tekstu ze stron 1-3 PDF (3000 znaków, token_sort_ratio)

Wynik zapisywany do OUTPUT_MAPPING (xlsx) z kolumnami:
  pdf_file, matched_id, matched_title, match_method, score, doi_in_db

Usage:
    /opt/homebrew/bin/python3.11 pdf_matcher.py
"""

import re
import pandas as pd
from pathlib import Path
from pypdf import PdfReader
from rapidfuzz import process, fuzz

# ─── KONFIGURACJA ────────────────────────────────────────────────────────────
PDF_FOLDER     = "/Users/piotr/Desktop/pdfs_all"
ARTICLES_FILE  = "/Users/piotr/Downloads/artykuły_do_włączenia_po_abstrakcie.xlsx"
ARTICLES_SHEET = "artykuły_do_włączenia_10_02_26"
OUTPUT_MAPPING = "/Users/piotr/Documents/python_projects/cytokine/pdf_mapping.xlsx"
MATCH_THRESH   = 65   # minimalny wynik fuzzy (0-100)


def extract_pdf_metadata_title(pdf_path: Path) -> str:
    """Extracts the /Title field from PDF metadata, empty string if missing."""
    try:
        reader = PdfReader(str(pdf_path))
        meta = reader.metadata
        if meta:
            return meta.get("/Title", "") or ""
    except Exception:
        pass
    return ""


def extract_page_text(pdf_path: Path, max_pages: int = 1, max_chars: int = 2000) -> str:
    """Extracts text from the first max_pages pages of a PDF, up to max_chars."""
    try:
        reader = PdfReader(str(pdf_path))
        pages = reader.pages[:max_pages]
        text = "\n".join(page.extract_text() or "" for page in pages)
        return text[:max_chars]
    except Exception:
        pass
    return ""


def clean(text: str) -> str:
    """Normalizes text for matching: lowercase, collapse whitespace."""
    return re.sub(r"\s+", " ", str(text).lower()).strip()


def doi_to_filename_fragment(doi: str) -> str:
    """Converts a DOI to the fragment that might appear in a filename."""
    return str(doi).replace("/", "_").replace(":", "_").strip()


def fuzzy_match(query: str, titles_clean: list[str], title_to_row: dict,
                scorer=fuzz.token_sort_ratio) -> tuple[str, str, float] | None:
    """Returns (matched_id, matched_title, score) or None if below threshold."""
    q = clean(query)
    if not q:
        return None
    result = process.extractOne(q, titles_clean, scorer=scorer)
    if result and result[1] >= MATCH_THRESH:
        best_title_clean, best_score, _ = result
        row = title_to_row[best_title_clean]
        return str(row["_id"]), str(row["title"]), float(best_score)
    return None


def main():
    # ── Wczytaj artykuły ──────────────────────────────────────────────────────
    print(f"Wczytywanie artykułów: {ARTICLES_FILE}")
    df = pd.read_excel(ARTICLES_FILE, sheet_name=ARTICLES_SHEET)

    df["_title_clean"] = df["title"].apply(clean)
    df["_doi_str"] = df["doi"].fillna("").astype(str)
    df["_id"] = df["key"].astype(str)

    title_to_row = {row["_title_clean"]: row for _, row in df.iterrows()}
    titles_clean = list(title_to_row.keys())

    doi_to_row = {
        doi_to_filename_fragment(row["_doi_str"]): row
        for _, row in df.iterrows()
        if row["_doi_str"] and row["_doi_str"] != "nan"
    }

    # ── Wczytaj PDFy ──────────────────────────────────────────────────────────
    pdf_folder = Path(PDF_FOLDER)
    if not pdf_folder.exists():
        raise FileNotFoundError(f"Folder PDF nie istnieje: {PDF_FOLDER}")

    pdfs = sorted(pdf_folder.glob("*.pdf"))
    print(f"Znaleziono {len(pdfs)} plików PDF w {PDF_FOLDER}\n")

    records = []

    for i, pdf_path in enumerate(pdfs):
        filename = pdf_path.name
        matched_id = ""
        matched_title = ""
        match_method = "no_match"
        score = 0.0

        # ── Strategia 0: metadane PDF (/Title) ────────────────────────────────
        meta_title = extract_pdf_metadata_title(pdf_path)
        if meta_title:
            m = fuzzy_match(meta_title, titles_clean, title_to_row)
            if m:
                matched_id, matched_title, score = m
                match_method = "pdf_metadata"

        # ── Strategia 1: DOI w nazwie pliku ───────────────────────────────────
        if not matched_id:
            for doi_frag, row in doi_to_row.items():
                if doi_frag and doi_frag.lower() in filename.lower():
                    matched_id = row["_id"]
                    matched_title = str(row["title"])
                    match_method = "doi_in_filename"
                    score = 100.0
                    break

        # ── Strategia 2: Fuzzy match nazwy pliku → tytuł ──────────────────────
        if not matched_id:
            m = fuzzy_match(pdf_path.stem, titles_clean, title_to_row)
            if m:
                matched_id, matched_title, score = m
                match_method = "fuzzy_filename"

        # ── Strategia 3: Fuzzy match tekstu str. 1 (2000 znaków) ──────────────
        if not matched_id:
            page_text = extract_page_text(pdf_path, max_pages=1, max_chars=2000)
            m = fuzzy_match(page_text, titles_clean, title_to_row, scorer=fuzz.partial_ratio)
            if m:
                matched_id, matched_title, score = m
                match_method = "fuzzy_page1"

        # ── Strategia 4: Fuzzy match tekstu str. 1-3 (3000 znaków) ───────────
        if not matched_id:
            page_text = extract_page_text(pdf_path, max_pages=3, max_chars=3000)
            m = fuzzy_match(page_text, titles_clean, title_to_row, scorer=fuzz.partial_ratio)
            if m:
                matched_id, matched_title, score = m
                match_method = "fuzzy_pages1_3"

        status = f"✓ [{match_method}, score={score:.0f}]" if matched_id else "✗ no match"
        print(f"[{i+1}/{len(pdfs)}] {filename[:70]:<70} {status}")

        doi_in_db = ""
        if matched_id:
            match_rows = df[df["_id"] == matched_id]
            if not match_rows.empty:
                doi_in_db = str(match_rows.iloc[0]["_doi_str"])

        records.append({
            "pdf_file":      filename,
            "matched_id":    matched_id,
            "matched_title": matched_title,
            "match_method":  match_method,
            "score":         round(score, 1),
            "doi_in_db":     doi_in_db,
        })

    # ── Zapis wyników ─────────────────────────────────────────────────────────
    result_df = pd.DataFrame(records)
    matched   = result_df[result_df["matched_id"] != ""]
    unmatched = result_df[result_df["matched_id"] == ""]

    print(f"\nDopasowano:      {len(matched)}/{len(pdfs)} plików PDF")
    print(f"Bez dopasowania: {len(unmatched)}/{len(pdfs)}")

    print(f"\nZapis do: {OUTPUT_MAPPING}")
    with pd.ExcelWriter(OUTPUT_MAPPING, engine="openpyxl") as writer:
        matched.to_excel(writer, sheet_name="Dopasowane", index=False)
        unmatched.to_excel(writer, sheet_name="Niedopasowane", index=False)
        result_df.to_excel(writer, sheet_name="Wszystkie", index=False)

    print("Gotowe!")


if __name__ == "__main__":
    main()
