#!/usr/bin/env python3
"""
Cytokine Extractor - automatyczna ekstrakcja danych z PDF-ow do Excela.
Uruchomienie: python cytokine_extractor.py
"""

import os
import re
import sys
import json
import time
import anthropic
import fitz  # PyMuPDF
import openpyxl
from rapidfuzz import fuzz, process

# ============================================================
#  KONFIGURACJA - uzupelnij przed uruchomieniem
# ============================================================

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")  # set ANTHROPIC_API_KEY env var

PDF_DIR    = "/Users/piotr/Desktop/pdfs"
EXCEL_PATH = "/Users/piotr/Documents/python_projects/cytokine/artykuły_do_włączenia_work.xlsx"

OVERWRITE = True  # True = nadpisuj juz wypelnione komorki
DRY_RUN   = False  # True = tylko testuj dopasowania, nie zapisuj do Excela

# ============================================================
#  USTAWIENIA ZAAWANSOWANE (zazwyczaj nie trzeba zmieniac)
# ============================================================

MATCH_THRESH = 65    # min. podobienstwo tytulu (0-100)
MAX_CHARS    = 12000 # max znakow z PDF wysylanych do API

COLS = {
    "title":              "C",
    "doi_col":            "S",  # kolumna DOI w Excelu
    "decyzja":            "T",
    "Material":           "U",
    "Metoda":             "V",
    "cytokiny":           "W",
    "Levels":             "X",
    "comparison":         "Y",
    "Endometriosis_type": "Z",
}
DATA_START = 2

# ============================================================
#  PROMPTY
# ============================================================

SYSTEM_PROMPT = """Jestes ekspertem w dziedzinie bioinformatyki i immunologii endometriozy.
Twoim zadaniem jest ekstrakcja ustrukturyzowanych danych z artykulow naukowych.
Odpowiadasz WYLACZNIE w formacie JSON, bez zadnego tekstu przed ani po.
"""

EXTRACTION_PROMPT = """Na podstawie ponizszego tekstu artykulu naukowego wyodrebnij dane do tabeli przegladowej.
Interesuja nas stezenia lub ekspresja cytokin mierzone w DOWOLNYM materiale biologicznym: plynach (surowica, osocze, plyn otrzewnowy, plyn pecherzykowy), tkankach (endometrium eutopowe, ektopowe, endometrioma), a takze wyniki IHC (immunohistochemia) i PCR jezeli podano wartosci liczbowe lub skalowe.

Wypelnij nastepujace pola JSON:

{{
  "decyzja": "Tak | brak surowych wartosci | brak dostepu | brak cytokin w wynikach | cytokine polimorfizm study | inne",
  "Material": "np. serum, plasma, peritoneal fluid, follicular fluid lub kombinacja",
  "Metoda": "np. ELISA, Luminex, multiplex, SPRI, RIA",
  "cytokiny": "nazwy cytokin oddzielone przecinkami",
  "Levels": "stezenia z typem statystyki: cytokina endo = mean/median X +/- SD/IQR jednostka; control = mean/median Y +/- SD/IQR jednostka. Uzyj ||| do oddzielenia roznych cytokin.",
  "comparison": "opis grupy kontrolnej np. healthy (without endometriosis), eutopic endometrium",
  "Endometriosis_type": "DIE | OE | PE | mixed | nie okreslono"
}}

Zasady:
- Jezeli artykul jest w jezyku innym niz angielski (np. chinskim, japonskim, rosyjskim, hiszpanskim), najpierw przetlumacz kluczowe fragmenty (metody, wyniki) na angielski, a nastepnie wyodrebnij dane.
- decyzja='Tak' gdy sa surowe wartosci stezen (srednia +/- SD lub mediana z IQR)
- decyzja='brak surowych wartosci' gdy cytokiny badane ale bez konkretnych liczb
- decyzja='brak cytokin w wynikach' gdy artykul nie mierzy stezen cytokin w plynach
- decyzja='cytokine polimorfizm study' gdy bada polimorfizmy genow, nie stezenia
- Levels: zawsze podaj typ statystyki przed wartoscia: "mean X ± SD" lub "median X (IQR: A-B)" lub "median X (Q1-Q3)"
- Levels: zachowaj oryginalne jednostki (pg/mL, ng/mL, ng/L itp.)
- Porownanie eutopic vs ectopic bez grupy zdrowej jest akceptowalne

Tekst artykulu:
{text}
"""

# ============================================================
#  FUNKCJE
# ============================================================

def extract_text(pdf_path):
    doc = fitz.open(pdf_path)
    text = ""
    for page in doc:
        text += page.get_text()
        if len(text) >= MAX_CHARS:
            break
    doc.close()
    return text[:MAX_CHARS]


def extract_doi_from_pdf(text):
    """Wyciaga DOI z tekstu PDF."""
    patterns = [
        r"(?:doi[:\s/]+)(10\.\d{4,}/\S+)",
        r"(10\.\d{4,}/[^\s,;\"'<>]+)",
        r"https?://(?:dx\.)?doi\.org/(10\.\d{4,}/\S+)",
    ]
    for pat in patterns:
        m = re.search(pat, text[:3000], re.IGNORECASE)
        if m:
            doi = m.group(1).rstrip(".")
            return doi.lower()
    return None


def call_claude(text, client):
    last_exc = None
    for attempt in range(3):
        try:
            response = client.messages.create(
                model="claude-opus-4-5",
                max_tokens=1000,
                system=SYSTEM_PROMPT,
                messages=[{"role": "user", "content": EXTRACTION_PROMPT.format(text=text)}]
            )
            raw = response.content[0].text.strip()
            raw = re.sub(r"^```json\s*", "", raw)
            raw = re.sub(r"\s*```$", "", raw)
            return json.loads(raw)
        except Exception as e:
            last_exc = e
            if "500" in str(e) or "529" in str(e) or "overloaded" in str(e).lower():
                wait = 15 * (attempt + 1)
                print(f"  Blad API ({e}), ponawiam za {wait}s...")
                time.sleep(wait)
            else:
                raise
    raise last_exc


def load_excel(wb_path):
    wb = openpyxl.load_workbook(wb_path)
    sheet_name = None
    for name in wb.sheetnames:
        if "artyk" in name.lower():
            sheet_name = name
            break
    if not sheet_name:
        sheet_name = wb.sheetnames[0]
    ws = wb[sheet_name]

    title_col = openpyxl.utils.column_index_from_string(COLS["title"])
    doi_col   = openpyxl.utils.column_index_from_string(COLS["doi_col"])

    titles = []
    dois   = {}  # doi_string -> row_number

    for row in ws.iter_rows(min_row=DATA_START):
        row_num = row[0].row
        title_val = row[title_col - 1].value
        doi_val   = row[doi_col - 1].value
        if title_val:
            titles.append((row_num, str(title_val)))
        if doi_val:
            dois[str(doi_val).strip().lower()] = row_num

    return wb, ws, titles, dois


def find_row_by_title(pdf_title, excel_titles):
    candidates = [t for _, t in excel_titles]
    result = process.extractOne(pdf_title, candidates, scorer=fuzz.token_sort_ratio)
    if result and result[1] >= MATCH_THRESH:
        row_num = next(r for r, t in excel_titles if t == result[0])
        return row_num, result[1]
    return None, 0


def find_row_by_doi(pdf_doi, excel_dois):
    if not pdf_doi:
        return None
    # dokladne dopasowanie
    if pdf_doi in excel_dois:
        return excel_dois[pdf_doi]
    # czesc DOI (np. bez prefiksu https://doi.org/)
    for excel_doi, row in excel_dois.items():
        if pdf_doi in excel_doi or excel_doi in pdf_doi:
            return row
    return None


ARTICLE_TYPE_PREFIX = re.compile(
    r"^(?:Original\s+(?:Article|Research)|Review\s+Article|Research\s+Article|"
    r"Case\s+Report|Brief\s+(?:Communication|Report)|Short\s+Communication|"
    r"Clinical\s+(?:Study|Article)|Systematic\s+Review|Letter\s+to\s+the\s+Editor|"
    r"Research|Article|Review)\s*[:\-]?\s*",
    re.IGNORECASE
)

SKIP_STARTS = (
    "http", "doi", "©", "Volume", "Figure", "Table", "ISSN",
    "Citation", "Received", "Revised", "Accepted", "Published",
    "Licensee", "Academic", "Copyright", "Department", "School",
    "Faculty", "Institute", "University", "Hospital", "Center",
    "Centre", "Correspondence",
    # naglowki sekcji
    "Abstract", "Introduction", "Background", "Summary", "Methods",
    "Results", "Discussion", "Conclusions", "Objective",
)

def _strip_article_prefix(line):
    """Usuwa prefix 'Original Article', 'Review Article' itp. z linii."""
    return ARTICLE_TYPE_PREFIX.sub("", line).strip()

def _is_journal_header(line):
    """Zwraca True dla linii z naglowkiem czasopisma (np. 'Am J Transl Res 2021;13(4):...')."""
    return bool(re.search(r"\d{4};\d+\(\d+\):\d+|www\.\S+\.(?:org|com)|/ISSN:", line))


def extract_title_with_claude(text, client):
    response = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=200,
        messages=[{"role": "user", "content": f"Extract only the title of this scientific article. If the article is not in English, translate the title to English. Return just the title text, nothing else.\n\n{text[:2000]}"}]
    )
    return response.content[0].text.strip()


def pdf_title_heuristic(text):
    # MDPI-style: po slowie Article/Review/Research nastepuje tytul
    mdpi_match = re.search(
        r"\n(?:Article|Review|Research|Communication|Letter|Perspective)\n([A-Z][^\n]{20,}(?:\n[A-Z][^\n]{5,})*)",
        text[:3000]
    )
    if mdpi_match:
        raw = mdpi_match.group(1)
        title_lines = []
        for line in raw.split("\n"):
            line = line.strip()
            if not line or re.search(r"\d,|\d\*|[A-Z]\.\s[A-Z]\.", line):
                break
            title_lines.append(line)
        title = " ".join(title_lines).strip()
        if len(title) > 20:
            return title

    # MDPI Citation-block
    citation_match = re.search(
        r"Citation:.+?(?:P\.\s+|al\.\s+)([A-Z][^.?\n]{20,}[.?])",
        text[:2000], re.DOTALL
    )
    if citation_match:
        title = citation_match.group(1).replace("\n", " ").strip().rstrip(".")
        if len(title) > 20:
            return title

    # ogolny: blok krotkich linii przed dlugim tekstem
    lines = [l.strip() for l in text.split("\n")]
    candidate_lines = []
    for line in lines:
        # odetnij prefix typu artykulu (np. "Original Article Upregulation...")
        line = _strip_article_prefix(line)

        if len(line) < 10:
            if candidate_lines:
                break
            continue
        if any(line.startswith(s) for s in SKIP_STARTS):
            if candidate_lines:
                break
            continue
        if _is_journal_header(line):
            if candidate_lines:
                break
            continue
        if re.search(r"\d,|\d\*|et al\.|PhD|MD\b|[A-Z]\.\s[A-Z]\.", line):
            if candidate_lines:
                break
            continue
        if len(line) > 200:
            if candidate_lines:
                break
            continue
        candidate_lines.append(line)
        full = " ".join(candidate_lines)
        if len(full) > 60 and len(candidate_lines) >= 2:
            break

    title = " ".join(candidate_lines).strip()
    if len(title) < 20:
        for line in lines:
            line = _strip_article_prefix(line)
            if len(line) > 40 and not any(line.startswith(s) for s in SKIP_STARTS):
                title = line
                break
    return title


def write_row(ws, row, data):
    mapping = {
        "decyzja":            "T",
        "Material":           "U",
        "Metoda":             "V",
        "cytokiny":           "W",
        "Levels":             "X",
        "comparison":         "Y",
        "Endometriosis_type": "Z",
    }
    for field, col in mapping.items():
        if data.get(field):
            col_idx = openpyxl.utils.column_index_from_string(col)
            cell = ws.cell(row=row, column=col_idx)
            if OVERWRITE or not cell.value:
                cell.value = data[field]

# ============================================================
#  GLOWNA PETLA
# ============================================================

def main():
    if not ANTHROPIC_API_KEY or ANTHROPIC_API_KEY.startswith("sk-ant-..."):
        print("BLAD: Wpisz swoj klucz API w zmiennej ANTHROPIC_API_KEY")
        sys.exit(1)

    if not os.path.isdir(PDF_DIR):
        print(f"BLAD: Folder nie istnieje: {PDF_DIR}")
        sys.exit(1)

    if not os.path.isfile(EXCEL_PATH):
        print(f"BLAD: Plik Excel nie istnieje: {EXCEL_PATH}")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

    print(f"Wczytuje Excel: {EXCEL_PATH}")
    wb, ws, excel_titles, excel_dois = load_excel(EXCEL_PATH)
    print(f"  Tytuly: {len(excel_titles)}, DOI: {len(excel_dois)}\n")

    pdfs = sorted([f for f in os.listdir(PDF_DIR) if f.lower().endswith(".pdf")])
    print(f"Znaleziono {len(pdfs)} PDF-ow w: {PDF_DIR}\n")

    log = []

    for i, pdf_file in enumerate(pdfs, 1):
        pdf_path = os.path.join(PDF_DIR, pdf_file)
        print(f"[{i}/{len(pdfs)}] {pdf_file}")

        text = extract_text(pdf_path)
        if len(text) < 200:
            print(f"  POMINIETY: za malo tekstu\n")
            log.append({"pdf": pdf_file, "status": "za_malo_tekstu"})
            continue

        # --- dopasowanie: Claude (Haiku) -> heurystyka -> DOI ---
        try:
            pdf_title = extract_title_with_claude(text, client)
        except Exception:
            pdf_title = pdf_title_heuristic(text)
        row_num, score = find_row_by_title(pdf_title, excel_titles)
        match_method = "tytul"

        if not row_num:
            pdf_doi = extract_doi_from_pdf(text)
            row_num = find_row_by_doi(pdf_doi, excel_dois)
            if row_num:
                score = 100
                match_method = f"DOI ({pdf_doi})"

        if not row_num:
            print(f"  BRAK DOPASOWANIA")
            print(f"    tytul z PDF: '{pdf_title[:80]}'")
            pdf_doi = extract_doi_from_pdf(text)
            print(f"    DOI z PDF:   '{pdf_doi}'\n")
            log.append({"pdf": pdf_file, "status": "brak_dopasowania",
                        "title": pdf_title, "doi": pdf_doi})
            continue

        print(f"  Dopasowano [{match_method}] -> wiersz {row_num} (podobienstwo: {score:.0f}%)")

        try:
            data = call_claude(text, client)
        except Exception as e:
            print(f"  BLAD API: {e}\n")
            log.append({"pdf": pdf_file, "status": f"blad_api: {e}"})
            continue

        print(f"  Decyzja:  {data.get('decyzja', '?')}")
        print(f"  Cytokiny: {data.get('cytokiny', 'brak')}")
        print(f"  Levels:   {str(data.get('Levels', ''))[:80]}")

        if not DRY_RUN:
            write_row(ws, row_num, data)
            print(f"  Zapisano do wiersza {row_num}")

        log.append({
            "pdf": pdf_file, "status": "ok", "row": row_num, "method": match_method,
            "score": score, "decyzja": data.get("decyzja"), "cytokiny": data.get("cytokiny")
        })
        print()

    if not DRY_RUN:
        wb.save(EXCEL_PATH)
        print(f"\nZapisano Excel: {EXCEL_PATH}")

    ok       = sum(1 for r in log if r["status"] == "ok")
    no_match = sum(1 for r in log if r["status"] == "brak_dopasowania")
    errors   = len(log) - ok - no_match

    print(f"\n{'='*50}")
    print(f"PODSUMOWANIE")
    print(f"  Przetworzone:     {ok}/{len(pdfs)}")
    print(f"  Brak dopasowania: {no_match}")
    print(f"  Bledy API:        {errors}")
    print(f"{'='*50}")

    log_path = os.path.join(PDF_DIR, "extraction_log.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)
    print(f"Log: {log_path}")


if __name__ == "__main__":
    main()