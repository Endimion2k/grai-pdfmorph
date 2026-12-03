"""
Corectează detectarea tabelelor pe pagini scanate (img2table + Tesseract).

Versiunea originală apela TesseractOCR(tesseract_path=...), parametru care nu
există în img2table – apelul arunca TypeError, era prins de blocul except și
detectarea de tabele pe paginile scanate returna mereu o listă goală.

Varianta corectă pune Tesseract în PATH și transmite tessdata_dir.
"""
import os
import tempfile

import fitz

from core.table_detector import TableData, TableDetector
from utils.config import find_tesseract, get_ocr_languages

try:
    from img2table.document import Image as Img2TableImage
    from img2table.ocr import TesseractOCR
    HAS_IMG2TABLE = True
except ImportError:
    HAS_IMG2TABLE = False


def _clean_cell(cell):
    """Transformă o celulă de DataFrame în text, tratând valorile lipsă (NaN)."""
    if cell is None:
        return ''
    if isinstance(cell, float) and cell != cell:  # NaN
        return ''
    text = str(cell).strip()
    return '' if text.lower() in ('nan', 'none', '<na>') else text


def _detect_by_grid(detector, page_number, dpi):
    """
    Reconstruiește tabelul din grila de linii a paginii.

    Se aplică și la conversia în Word, nu doar la cea în Excel: altfel tabelele
    scanate ajungeau în document ca simple rânduri de text.
    """
    try:
        from core import grid_table_extractor
    except ImportError:
        return []

    try:
        engine = os.environ.get('DOCUMORPH_OCR', 'tesseract').lower()
        result = grid_table_extractor.extract_page_grid(
            detector.doc[page_number], dpi=dpi, engine=engine)
    except Exception as e:
        print(f'Eroare reconstruire grila pagina {page_number}: {e}')
        return []

    if not result:
        return []

    rows_data, bbox = result
    num_cols = max((len(r) for r in rows_data), default=0)
    rows_data = [r + [''] * (num_cols - len(r)) for r in rows_data]
    return [TableData(bbox=bbox, rows_data=rows_data,
                      num_rows=len(rows_data), num_cols=num_cols)]


def _prepare_tesseract_env(tesseract_path):
    """Pune directorul Tesseract în PATH și returnează calea către tessdata."""
    tess_dir = os.path.dirname(tesseract_path)
    current_path = os.environ.get('PATH', '')
    if tess_dir and tess_dir not in current_path.split(os.pathsep):
        os.environ['PATH'] = tess_dir + os.pathsep + current_path

    tessdata_dir = os.path.join(tess_dir, 'tessdata')
    if os.path.isdir(tessdata_dir):
        os.environ.setdefault('TESSDATA_PREFIX', tessdata_dir)
        return tessdata_dir
    return None


def detect_tables_scanned(self, page_number, dpi=300):
    """
    Detectează tabele pe o pagină scanată.

    Se încearcă întâi reconstrucția din grila de linii (funcționează pe tabelele
    cu borduri — situații, centralizatoare), apoi img2table pentru restul.
    """
    if not self.doc:
        raise RuntimeError('Documentul nu este deschis.')

    grid_tables = _detect_by_grid(self, page_number, dpi)
    if grid_tables:
        return grid_tables

    if not HAS_IMG2TABLE:
        return []

    tesseract_path = find_tesseract()
    if not tesseract_path:
        return []

    page = self.doc[page_number]
    tables = []

    try:
        zoom = dpi / 72
        matrix = fitz.Matrix(zoom, zoom)
        pixmap = page.get_pixmap(matrix=matrix)
        img_data = pixmap.tobytes('png')

        temp_path = os.path.join(
            tempfile.gettempdir(), f'pdftodoc_page_{page_number}.png'
        )
        with open(temp_path, 'wb') as f:
            f.write(img_data)

        lang = get_ocr_languages()
        tessdata_dir = _prepare_tesseract_env(tesseract_path)
        ocr = TesseractOCR(lang=lang, psm=6, tessdata_dir=tessdata_dir)

        img_doc = Img2TableImage(src=temp_path)
        extracted_tables = img_doc.extract_tables(
            ocr=ocr,
            implicit_rows=True,
            implicit_columns=True,
            borderless_tables=True,
            min_confidence=30,
        )

        page_rect = page.rect
        scale_x = page_rect.width / pixmap.width
        scale_y = page_rect.height / pixmap.height

        for table_obj in extracted_tables:
            try:
                df = table_obj.df
                if df is None or df.empty:
                    continue

                num_rows = len(df)
                num_cols = len(df.columns)
                if num_rows < 1 or num_cols < 1:
                    continue

                rows_data = []
                for _, row in df.iterrows():
                    rows_data.append([_clean_cell(cell) for cell in row.values])

                # Elimină rândurile și coloanele complet goale
                rows_data = [r for r in rows_data if any(c for c in r)]
                if not rows_data:
                    continue
                keep = [
                    i for i in range(max(len(r) for r in rows_data))
                    if any(i < len(r) and r[i] for r in rows_data)
                ]
                rows_data = [[r[i] if i < len(r) else '' for i in keep] for r in rows_data]
                num_rows = len(rows_data)
                num_cols = len(keep)

                table_bbox = table_obj.bbox
                if table_bbox:
                    bbox = (
                        table_bbox.x1 * scale_x,
                        table_bbox.y1 * scale_y,
                        table_bbox.x2 * scale_x,
                        table_bbox.y2 * scale_y,
                    )
                else:
                    bbox = (0, 0, page_rect.width, page_rect.height)

                tables.append(TableData(
                    bbox=bbox,
                    rows_data=rows_data,
                    num_rows=num_rows,
                    num_cols=num_cols,
                ))
            except Exception as e:
                print(f'Eroare procesare tabel scanat pagina {page_number}: {e}')

        try:
            os.remove(temp_path)
        except OSError:
            pass
    except Exception as e:
        print(f'Eroare detectare tabele scanate pagina {page_number}: {e}')

    return tables


def apply():
    """Înlocuiește metoda originală cu varianta corectată."""
    TableDetector.detect_tables_scanned = detect_tables_scanned


apply()
