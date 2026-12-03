"""
Extragerea tabelelor din pagini native (cu text propriu), prin pymupdf4llm /
pymupdf-layout.

Analiza de layout a celor de la Artifex reconstruiește tabelele direct din
structura PDF-ului, deci păstrează diacriticele și valorile exacte — spre
deosebire de varianta prin OCR, care le pierde.

Licență: începând cu PyMuPDF 2.x, analiza de layout face parte din pachetul
pymupdf, sub aceeași licență dublă: AGPL-3.0 sau licență comercială Artifex.
(pymupdf-layout 1.x era Polyform Noncommercial.) Modulul este opțional: dacă
lipsește, programul revine la metodele clasice fără nicio eroare.
"""
import re

HAS_LAYOUT = False
try:
    import pymupdf4llm
    HAS_LAYOUT = True
except Exception as _exc:  # noqa: BLE001 - modulul e opțional
    # Poate lipsi (ImportError) sau îi pot lipsi modelele (FileNotFoundError).
    # În ambele cazuri programul continuă cu metodele clasice.
    print(f'Analiza de layout indisponibilă: {type(_exc).__name__}: {_exc}')
    pymupdf4llm = None

_SEPARATOR = re.compile(r'^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$')


def _split_row(line):
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    cells = [c.strip() for c in line.split('|')]
    # markdown-ul generat foloseste <br> pentru randuri noi in celula
    return [re.sub(r'<br\s*/?>', '\n', c).replace('**', '').strip() for c in cells]


def parse_markdown_tables(markdown):
    """Extrage toate tabelele dintr-un text markdown ca liste de rânduri."""
    tables = []
    current = []

    for line in (markdown or '').splitlines():
        stripped = line.strip()
        if stripped.startswith('|') and stripped.count('|') >= 2:
            if _SEPARATOR.match(stripped):
                continue          # linia de separare antet/corp
            current.append(_split_row(stripped))
            continue
        if current:
            if len(current) >= 2:
                tables.append(current)
            current = []

    if len(current) >= 2:
        tables.append(current)
    return tables


def _normalise(rows):
    """Aduce toate rândurile la aceeași lungime și elimină coloanele goale."""
    if not rows:
        return []
    width = max(len(r) for r in rows)
    rows = [r + [''] * (width - len(r)) for r in rows]
    rows = [r for r in rows if any(c for c in r)]
    if not rows:
        return []
    keep = [i for i in range(width) if any(r[i] for r in rows)]
    if not keep:
        return []
    return [[r[i] for i in keep] for r in rows]


def extract_page_tables(pdf_path, page_number):
    """
    Returnează tabelele unei pagini native ca liste de rânduri.

    Returns:
        listă de rows_data (fiecare = listă de liste de string-uri); goală dacă
        pymupdf4llm lipsește sau nu găsește tabele.
    """
    if not HAS_LAYOUT:
        return []

    try:
        markdown = pymupdf4llm.to_markdown(
            pdf_path, pages=[page_number], show_progress=False)
    except TypeError:
        # versiuni mai vechi nu accepta show_progress
        try:
            markdown = pymupdf4llm.to_markdown(pdf_path, pages=[page_number])
        except Exception:
            return []
    except Exception:
        return []

    out = []
    for rows in parse_markdown_tables(markdown):
        rows = _normalise(rows)
        if len(rows) >= 2 and len(rows[0]) >= 2:
            out.append(rows)
    return out


def extract_page_markdown(pdf_path, page_number):
    """Textul paginii în markdown (util pentru conținutul din afara tabelelor)."""
    if not HAS_LAYOUT:
        return ''
    try:
        return pymupdf4llm.to_markdown(pdf_path, pages=[page_number],
                                       show_progress=False) or ''
    except Exception:
        return ''
