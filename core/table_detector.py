"""
Modul pentru detectarea și extragerea tabelelor din PDF-uri.
- PDF native: folosește PyMuPDF find_tables()
- PDF scanate: folosește img2table + Tesseract OCR
"""
import fitz
from PIL import Image
import io

from utils.config import find_tesseract, get_ocr_languages

# img2table e opțional: fără el, tabelele din paginile scanate nu se detectează
try:
    from img2table.document import Image as Img2TableImage
    from img2table.ocr import TesseractOCR
    HAS_IMG2TABLE = True
except ImportError:
    HAS_IMG2TABLE = False


class TableData:
    """Reprezintă un tabel detectat cu conținutul și poziția sa."""

    def __init__(self, bbox, rows_data, num_rows, num_cols):
        """
        Args:
            bbox: (x0, y0, x1, y1) poziția tabelului pe pagină (PDF points)
            rows_data: Lista de rânduri, fiecare rând = listă de celule (string-uri)
            num_rows: Numărul de rânduri
            num_cols: Numărul de coloane
        """
        self.bbox = bbox
        self.rows_data = rows_data
        self.num_rows = num_rows
        self.num_cols = num_cols

    def __repr__(self):
        return f"TableData({self.num_rows}x{self.num_cols} at {self.bbox})"


class TableDetector:
    """Detectează și extrage tabele din pagini PDF."""

    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.doc = None

    def open(self):
        """Deschide documentul PDF."""
        self.doc = fitz.open(self.pdf_path)
        return len(self.doc)

    def close(self):
        """Închide documentul."""
        if self.doc:
            self.doc.close()
            self.doc = None

    def detect_tables_native(self, page_number):
        """
        Detectează tabele pe o pagină nativă folosind PyMuPDF find_tables().

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Lista de TableData
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        tables = []

        try:
            tabs = page.find_tables()
            for tab in tabs:
                # Conținutul tabelului: listă de rânduri, celulele pot fi None
                extracted = tab.extract()
                if not extracted or len(extracted) == 0:
                    continue

                num_rows = len(extracted)
                num_cols = max(len(row) for row in extracted) if extracted else 0

                if num_rows < 1 or num_cols < 1:
                    continue

                # Curăță celulele (None -> "") și egalizează numărul de coloane
                rows_data = []
                for row in extracted:
                    clean_row = []
                    for cell in row:
                        if cell is None:
                            clean_row.append("")
                        else:
                            clean_row.append(str(cell).strip())
                    # Completează rândurile mai scurte
                    while len(clean_row) < num_cols:
                        clean_row.append("")
                    rows_data.append(clean_row)

                # Poziția tabelului pe pagină
                bbox = tab.bbox

                tables.append(TableData(
                    bbox=bbox,
                    rows_data=rows_data,
                    num_rows=num_rows,
                    num_cols=num_cols
                ))
        except Exception as e:
            print(f"Eroare detectare tabele native pagina {page_number}: {e}")

        return tables

    def detect_tables_scanned(self, page_number, dpi=200):
        """
        Detectează tabele pe o pagină scanată folosind img2table + Tesseract.

        Args:
            page_number: Numărul paginii (0-indexed)
            dpi: Rezoluția pentru randare imagine
            
        Returns:
            Lista de TableData
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        if not HAS_IMG2TABLE:
            return []

        tesseract_path = find_tesseract()
        if not tesseract_path:
            return []

        page = self.doc[page_number]
        tables = []

        try:
            # Randează pagina ca imagine
            zoom = dpi / 72
            matrix = fitz.Matrix(zoom, zoom)
            pixmap = page.get_pixmap(matrix=matrix)
            img_data = pixmap.tobytes("png")

            # Salvează imaginea temporar (img2table lucrează cu fișiere)
            import tempfile
            import os
            temp_path = os.path.join(tempfile.gettempdir(), f"pdftodoc_page_{page_number}.png")

            with open(temp_path, "wb") as f:
                f.write(img_data)

            # Configurează OCR-ul
            lang = get_ocr_languages()
            ocr = TesseractOCR(
                lang=lang,
                psm=6,
                tesseract_path=tesseract_path
            )

            # Extrage tabelele, inclusiv cele fără chenar
            img_doc = Img2TableImage(src=temp_path)
            extracted_tables = img_doc.extract_tables(
                ocr=ocr,
                implicit_rows=True,
                implicit_columns=True,
                borderless_tables=True,
                min_confidence=30
            )

            # Factori de conversie pixeli -> PDF points
            page_rect = page.rect
            scale_x = page_rect.width / pixmap.width
            scale_y = page_rect.height / pixmap.height

            for table_obj in extracted_tables:
                try:
                    # Conținutul tabelului ca DataFrame
                    df = table_obj.df
                    if df is None or df.empty:
                        continue

                    num_rows = len(df)
                    num_cols = len(df.columns)

                    if num_rows < 1 or num_cols < 1:
                        continue

                    # Curăță celulele
                    rows_data = []
                    for _, row in df.iterrows():
                        clean_row = [str(cell).strip() if cell is not None else ""
                                     for cell in row.values]
                        rows_data.append(clean_row)

                    # Poziția tabelului (fără bbox: toată pagina)
                    table_bbox = table_obj.bbox
                    if table_bbox:
                        # BBox din img2table: x1, y1, x2, y2
                        x0 = table_bbox.x1 * scale_x
                        y0 = table_bbox.y1 * scale_y
                        x1 = table_bbox.x2 * scale_x
                        y1 = table_bbox.y2 * scale_y
                        bbox = (x0, y0, x1, y1)
                    else:
                        bbox = (0, 0, page_rect.width, page_rect.height)

                    tables.append(TableData(
                        bbox=bbox,
                        rows_data=rows_data,
                        num_rows=num_rows,
                        num_cols=num_cols
                    ))

                except Exception as e:
                    print(f"Eroare procesare tabel individual: {e}")
                    continue

            # Șterge fișierul temporar
            try:
                os.remove(temp_path)
            except Exception:
                pass

        except Exception as e:
            print(f"Eroare detectare tabele scanate pagina {page_number}: {e}")

        return tables

    def detect_tables(self, page_number, is_scanned=False, dpi=200):
        """
        Detectează tabele pe o pagină (alegere automată metodă).

        Args:
            page_number: Numărul paginii (0-indexed)
            is_scanned: True dacă pagina e scanată
            dpi: DPI pentru OCR (doar pt scanate)
            
        Returns:
            Lista de TableData
        """
        if is_scanned:
            return self.detect_tables_scanned(page_number, dpi)
        else:
            return self.detect_tables_native(page_number)

    def get_table_regions(self, tables):
        """
        Returnează regiunile ocupate de tabele (pentru a le exclude din textul normal).

        Args:
            tables: Lista de TableData
            
        Returns:
            Lista de bbox-uri (x0, y0, x1, y1)
        """
        return [t.bbox for t in tables]
