"""
Extinde fereastra principală cu:
  - export în foi de calcul (XLSX / XLS)
  - ecran de previzualizare a paginilor (rotire / eliminare înainte de conversie)

Formatele noi sunt adăugate în EXPORT_FORMATS, deci apar automat ca opțiuni
în interfață. Conversia Word rămâne neschimbată.
"""
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import core.table_detector_patch  # noqa: F401  (corectează tabelele scanate)
from core import grid_table_extractor, native_table_extractor, pdf_editor
from core.doc_writer import DEFAULT_MARGIN_PT, DocWriter
from core.pdf_analyzer import PDFAnalyzer
from core.pdf_reader_native import NativePDFReader
from core.pdf_reader_ocr import OCRPDFReader
from core.sheet_writer import SheetWriter
from core.table_detector import TableData, TableDetector
from gui.app_window import AppWindow
from gui.page_preview import open_page_preview
from utils.config import EXPORT_FORMATS
from utils.file_utils import get_output_path

EXCEL_EXTENSIONS = ('.xlsx', '.xls')

# Adaugă formatele noi în dicționarul global folosit de interfață.
EXPORT_FORMATS.setdefault('XLSX (.xlsx)', '.xlsx')
EXPORT_FORMATS.setdefault('XLS (.xls)', '.xls')

FILETYPES = {
    '.docx': [('Word Document', '*.docx'), ('Toate fișierele', '*.*')],
    '.doc': [('Word Document (vechi)', '*.doc'), ('Toate fișierele', '*.*')],
    '.xlsx': [('Foaie de calcul Excel', '*.xlsx'), ('Toate fișierele', '*.*')],
    '.xls': [('Foaie de calcul Excel (vechi)', '*.xls'), ('Toate fișierele', '*.*')],
}


class ExcelAppWindow(AppWindow):
    """AppWindow cu export XLSX/XLS și previzualizarea paginilor."""

    # Motorul OCR folosit la reconstruirea tabelelor scanate.
    # Se poate schimba cu variabila de mediu DOCUMORPH_OCR=rapidocr.
    ocr_engine = os.environ.get('DOCUMORPH_OCR', 'tesseract').lower()

    def __init__(self):
        self.page_rotations = {}
        self.excluded_pages = set()
        self._temp_pdf = None
        self.ocr_engine = os.environ.get('DOCUMORPH_OCR', 'tesseract').lower()
        super().__init__()
        # Titlul vine din utils.config (APP_TITLE), nu îl mai fixăm aici.
        self._add_preview_button()
        # Fereastra originală pornea la 700x500 și tăia butoanele de jos.
        try:
            self.root.update_idletasks()
            self.root.geometry('%dx%d' % (max(760, self.root.winfo_reqwidth()),
                                          self.root.winfo_reqheight() + 10))
        except Exception:
            pass
        self.pdf_path.trace_add('write', self._on_pdf_changed)

    # ------------------------------------------------------------------
    # Previzualizarea paginilor
    # ------------------------------------------------------------------
    def _add_preview_button(self):
        """Adaugă butonul de previzualizare lângă butonul de conversie."""
        try:
            parent = self.convert_btn.master
            self.preview_btn = tk.Button(
                parent,
                text='👁  Previzualizare pagini (rotire / eliminare)',
                font=('Segoe UI', 10),
                fg='#FFFFFF', bg='#5E5E5E',
                activebackground='#111111', activeforeground='#FFFFFF',
                relief='flat', cursor='hand2', padx=18, pady=6,
                state='disabled',
                command=self._open_page_preview,
            )
            self.preview_btn.pack(before=self.convert_btn, pady=(0, 8))
        except Exception as e:
            print(f'Nu am putut adăuga butonul de previzualizare: {e}')
            self.preview_btn = None

    def _on_pdf_changed(self, *_args):
        """La încărcarea unui PDF nou se resetează modificările de pagini."""
        self.page_rotations = {}
        self.excluded_pages = set()
        if getattr(self, 'preview_btn', None):
            state = 'normal' if self.pdf_path.get() else 'disabled'
            self.preview_btn.configure(state=state)
        self._update_preview_button_label()

    def _update_preview_button_label(self):
        if not getattr(self, 'preview_btn', None):
            return
        rotated = sum(
            1 for i, a in self.page_rotations.items()
            if a % 360 and i not in self.excluded_pages
        )
        if self.excluded_pages or rotated:
            text = (
                f'👁  Pagini: {len(self.excluded_pages)} eliminate, '
                f'{rotated} rotite — modifică'
            )
            bg = '#3F6B4E'
        else:
            text = '👁  Previzualizare pagini (rotire / eliminare)'
            bg = '#5E5E5E'
        self.preview_btn.configure(text=text, bg=bg)

    def _open_page_preview(self):
        pdf_path = self.pdf_path.get()
        if not pdf_path:
            messagebox.showwarning('Atenție', 'Selectați mai întâi un fișier PDF.')
            return
        if self.is_processing:
            messagebox.showinfo('Info', 'Conversia este în curs.')
            return

        try:
            pages = pdf_editor.page_count(pdf_path)
        except Exception as e:
            messagebox.showerror('Eroare', f'Nu am putut citi PDF-ul:\n\n{e}')
            return

        if pages > 200:
            proceed = messagebox.askyesno(
                'Document mare',
                f'Documentul are {pages} pagini. Generarea miniaturilor '
                f'poate dura un minut sau două.\n\nContinuați?',
            )
            if not proceed:
                return

        try:
            result = open_page_preview(
                self.root, pdf_path, self.page_rotations, self.excluded_pages
            )
        except Exception as e:
            messagebox.showerror(
                'Eroare', f'Nu am putut deschide previzualizarea:\n\n{e}'
            )
            return

        if result is not None:
            self.page_rotations, self.excluded_pages = result
            self._update_preview_button_label()

    def _prepare_source_pdf(self, pdf_path):
        """Aplică rotirile/eliminările și returnează PDF-ul de convertit."""
        pdf_editor.cleanup(self._temp_pdf)
        self._temp_pdf = None

        if not pdf_editor.has_edits(self.page_rotations, self.excluded_pages):
            return pdf_path

        self._temp_pdf = pdf_editor.build_edited_pdf(
            pdf_path, self.page_rotations, self.excluded_pages
        )
        return self._temp_pdf

    def _restore_convert_btn(self):
        """Restaurează butonul de conversie și curăță PDF-ul temporar."""
        pdf_editor.cleanup(self._temp_pdf)
        self._temp_pdf = None
        return super()._restore_convert_btn()

    # ------------------------------------------------------------------
    # Dialogul de salvare – adaugă filtrele pentru Excel
    # ------------------------------------------------------------------
    def _start_conversion(self):
        """Începe procesul de conversie."""
        if self.is_processing:
            messagebox.showinfo('Info', 'Conversia este deja în curs.')
            return

        pdf_path = self.pdf_path.get()
        if not pdf_path:
            messagebox.showwarning('Atenție', 'Selectați mai întâi un fișier PDF.')
            return

        format_key = self.output_format.get()
        ext = EXPORT_FORMATS.get(format_key, '.docx')

        default_output = get_output_path(pdf_path, ext)
        default_name = os.path.basename(default_output)
        default_dir = os.path.dirname(default_output)

        filetypes = FILETYPES.get(ext, FILETYPES['.docx'])

        output_path = filedialog.asksaveasfilename(
            title='Salvează ca...',
            initialdir=default_dir,
            initialfile=default_name,
            defaultextension=ext,
            filetypes=filetypes,
        )
        if not output_path:
            return

        try:
            source_path = self._prepare_source_pdf(pdf_path)
        except Exception as e:
            messagebox.showerror(
                'Eroare',
                f'Nu am putut aplica modificările de pagini:\n\n{e}',
            )
            return

        self.is_processing = True
        self.convert_btn.configure(state='disabled', bg='#A3A39E')
        self.convert_btn.unbind('<Enter>')
        self.convert_btn.unbind('<Leave>')
        self.progress_bar['value'] = 0
        self.status_text.set('Conversie în curs...')

        thread = threading.Thread(
            target=self._convert_pdf,
            args=(source_path, output_path, ext),
            daemon=True,
        )
        thread.start()

    # ------------------------------------------------------------------
    # Dispecerizare: Excel prin metoda nouă, Word prin cea originală
    # ------------------------------------------------------------------
    def _convert_pdf(self, pdf_path, output_path, ext):
        """Convertește PDF-ul într-un thread separat."""
        if str(ext).lower() not in EXCEL_EXTENSIONS:
            return super()._convert_pdf(pdf_path, output_path, ext)

        try:
            self._update_status('Pasul 1/3: Analizez documentul...')
            self._update_progress(5)

            analyzer = PDFAnalyzer(pdf_path)
            analyzer.open()
            analyzer.analyze_all()
            summary = analyzer.get_summary()
            total_pages = summary['total_pages']
            page_types = summary['page_types']
            analyzer.close()

            self._update_progress(15)
            self._convert_to_excel(pdf_path, output_path, ext, total_pages, page_types)
        except Exception as e:
            self._update_status(f'❌ Eroare la conversie: {str(e)}')
            self.root.after(0, lambda e=e: messagebox.showerror(
                'Eroare', f'A apărut o eroare la conversie:\n\n{str(e)}'
            ))
        finally:
            self.is_processing = False
            self.root.after(0, lambda: self._restore_convert_btn())

    # ------------------------------------------------------------------
    # Word din PDF-uri scanate: păstrăm tabelele, nu doar textul
    # ------------------------------------------------------------------
    def _convert_scanned_pdf(self, pdf_path, output_path, ext, total_pages, page_types):
        """
        Conversie Word pentru PDF-uri complet scanate.

        Versiunea originală scria doar textul OCR, deci tabelele scanate ajungeau
        în document ca rânduri de text. Aici încercăm întâi reconstrucția din
        grila de linii și scriem un tabel Word adevărat.
        """
        import fitz

        try:
            doc = fitz.open(pdf_path)
        except Exception:
            return super()._convert_scanned_pdf(
                pdf_path, output_path, ext, total_pages, page_types)

        try:
            found_any = False
            for page_number in range(min(total_pages, 3)):
                if grid_table_extractor.extract_page_grid(
                        doc[page_number], engine=self.ocr_engine):
                    found_any = True
                    break
        except Exception as e:
            print(f'Verificare grilă eșuată: {e}')
            found_any = False
        finally:
            doc.close()

        if not found_any:
            return super()._convert_scanned_pdf(
                pdf_path, output_path, ext, total_pages, page_types)

        self._update_status('Pasul 2/3: Reconstruiesc tabelele...')
        writer = DocWriter()
        ocr_reader = OCRPDFReader(pdf_path)
        ocr_reader.open()
        doc = fitz.open(pdf_path)

        try:
            for page_number in range(total_pages):
                page = doc[page_number]
                rect = page.rect
                writer.set_page_size(rect.width, rect.height)
                usable_width = rect.width - 2 * DEFAULT_MARGIN_PT

                result = None
                try:
                    result = grid_table_extractor.extract_page_grid(
                        page, engine=self.ocr_engine)
                except Exception as e:
                    print(f'Eroare grilă pagina {page_number}: {e}')

                if result:
                    rows_data, _bbox = result
                    table = self._as_table_data(rows_data)
                    writer.add_table_data(table, usable_width)
                else:
                    try:
                        text = ocr_reader.ocr_page(page_number)
                    except Exception as e:
                        print(f'Eroare OCR pagina {page_number}: {e}')
                        text = ''
                    if text:
                        writer.add_page_text(text, page_number)

                if page_number < total_pages - 1:
                    writer.add_page_break()

                self._update_progress(15 + int((page_number + 1) / max(total_pages, 1) * 75))
                self._update_status(
                    f'Pasul 2/3: Pagina {page_number + 1}/{total_pages}...')
        finally:
            ocr_reader.close()
            doc.close()

        self._update_status('Pasul 3/3: Salvez documentul...')
        if ext == '.doc':
            saved = writer.save_doc(output_path)
        else:
            saved = writer.save_docx(output_path)
        self._update_progress(100)
        self._update_status('✅ Conversie finalizată!')

        self.root.after(0, lambda: messagebox.showinfo(
            'Succes',
            'Conversie finalizată!\n\n'
            f'Pagini procesate: {total_pages}\n'
            f'Tabelele scanate au fost reconstruite.\n\n'
            f'Fișier salvat:\n{saved}'
        ))

    # ------------------------------------------------------------------
    # Conversia propriu-zisă PDF -> foaie de calcul
    # ------------------------------------------------------------------
    def _convert_to_excel(self, pdf_path, output_path, ext, total_pages, page_types):
        """Extrage tabelele și textul din PDF și le scrie într-o foaie de calcul."""
        self._update_status('Pasul 2/3: Extrag tabelele...')

        writer = SheetWriter()
        detector = TableDetector(pdf_path)
        detector.open()

        native_reader = NativePDFReader(pdf_path)
        native_reader.open()

        ocr_reader = None
        if any(t in ('scanned', 'mixed') for t in page_types):
            candidate = OCRPDFReader(pdf_path)
            try:
                if candidate.is_tesseract_available():
                    candidate.open()
                    ocr_reader = candidate
            except Exception as e:
                print(f'OCR indisponibil: {e}')

        try:
            for page_number in range(total_pages):
                page_type = (
                    page_types[page_number] if page_number < len(page_types) else 'native'
                )
                is_scanned = page_type in ('scanned', 'mixed')

                tables = self._detect_tables_for_excel(
                    detector, pdf_path, page_number, is_scanned)

                if is_scanned and self._grid_covers_page(tables):
                    # tabelul reconstruit din grilă conține deja tot textul paginii
                    text_lines = []
                else:
                    regions = detector.get_table_regions(tables)
                    text_lines = self._extract_page_lines(
                        native_reader, ocr_reader, page_number, page_type, regions
                    )

                writer.add_page(page_number, tables=tables, text_lines=text_lines)

                self._update_progress(15 + int((page_number + 1) / max(total_pages, 1) * 75))
                self._update_status(
                    f'Pasul 2/3: Pagina {page_number + 1}/{total_pages} '
                    f'({len(tables)} tabel(e))...'
                )
        finally:
            detector.close()
            native_reader.close()
            if ocr_reader:
                ocr_reader.close()

        self._update_status('Pasul 3/3: Salvez fișierul...')
        self._update_progress(95)
        writer.save(output_path, ext)
        self._update_progress(100)
        self._update_status('✅ Conversie finalizată!')

        tables_info = (
            f'{writer.tables_written} tabel(e) extrase'
            if writer.tables_written
            else 'niciun tabel detectat – s-a exportat textul'
        )
        self.root.after(0, lambda: messagebox.showinfo(
            'Succes',
            'Conversie finalizată!\n\n'
            f'Pagini procesate: {total_pages}\n'
            f'Rezultat: {tables_info}\n\n'
            f'Fișier salvat:\n{output_path}'
        ))

    @staticmethod
    def _grid_covers_page(tables):
        """Un singur tabel mare, reconstruit din grilă, acoperă toată pagina."""
        return (len(tables) == 1
                and getattr(tables[0], 'num_rows', 0) >= 5
                and getattr(tables[0], 'num_cols', 0) >= 3)

    @staticmethod
    def _useful(tables):
        """Un tabel e util dacă are cel puțin două rânduri."""
        return any(getattr(t, 'num_rows', 0) > 1 for t in tables)

    def _detect_tables_for_excel(self, detector, pdf_path, page_number, is_scanned):
        """
        Detectează tabelele unei pagini, încercând mai multe metode în ordinea
        calității rezultatului.

        Pagini native:
          1. pymupdf-layout (păstrează diacriticele și valorile exacte)
          2. PyMuPDF find_tables
          3. img2table + OCR (pentru tabele fără borduri)

        Pagini scanate:
          1. grila de linii + OCR (tabele cu borduri — situații, centralizatoare)
          2. img2table + OCR
        """
        if not is_scanned:
            try:
                native = native_table_extractor.extract_page_tables(pdf_path, page_number)
                tables = [self._as_table_data(rows) for rows in native]
                if self._useful(tables):
                    return tables
            except Exception as e:
                print(f'Eroare layout pagina {page_number}: {e}')
        else:
            grid = self._extract_grid_table(pdf_path, page_number)
            if grid is not None:
                return [grid]

        tables = []
        try:
            tables = detector.detect_tables(page_number, is_scanned=is_scanned)
        except Exception as e:
            print(f'Eroare detectare tabele pagina {page_number}: {e}')

        if not is_scanned and not self._useful(tables):
            try:
                fallback = detector.detect_tables_scanned(page_number)
                if self._useful(fallback):
                    return fallback
            except Exception as e:
                print(f'Eroare fallback tabele pagina {page_number}: {e}')
        return tables

    def _extract_grid_table(self, pdf_path, page_number):
        """Tabel reconstruit din grila de linii a unei pagini scanate."""
        try:
            import fitz
            doc = fitz.open(pdf_path)
            try:
                result = grid_table_extractor.extract_page_grid(
                    doc[page_number], engine=self.ocr_engine)
            finally:
                doc.close()
        except Exception as e:
            print(f'Eroare grila pagina {page_number}: {e}')
            return None

        if not result:
            return None
        rows_data, bbox = result
        return self._as_table_data(rows_data, bbox)

    @staticmethod
    def _as_table_data(rows_data, bbox=None):
        """Împachetează rândurile în structura folosită de restul programului."""
        num_cols = max((len(r) for r in rows_data), default=0)
        rows_data = [r + [''] * (num_cols - len(r)) for r in rows_data]
        return TableData(
            bbox=bbox or (0, 0, 0, 0),
            rows_data=rows_data,
            num_rows=len(rows_data),
            num_cols=num_cols,
        )

    def _extract_page_lines(self, native_reader, ocr_reader, page_number,
                            page_type, table_regions):
        """Extrage liniile de text ale unei pagini, excluzând zonele de tabel."""
        lines = []

        if page_type == 'scanned':
            if ocr_reader:
                try:
                    lines = ocr_reader.ocr_page(page_number).splitlines()
                except Exception as e:
                    print(f'Eroare OCR pagina {page_number}: {e}')
            return lines

        try:
            blocks = native_reader.extract_page_blocks(page_number)
        except Exception as e:
            print(f'Eroare extragere blocuri pagina {page_number}: {e}')
            return lines

        for block in blocks:
            if self._block_in_regions(
                (block[0], block[1], block[2], block[3]), table_regions
            ):
                continue
            lines.extend(str(block[4]).splitlines())

        return lines

    @staticmethod
    def _block_in_regions(bbox, regions, overlap_ratio=0.5):
        """Verifică dacă un bloc se suprapune semnificativ cu o regiune de tabel."""
        x0, y0, x1, y1 = bbox
        block_area = max((x1 - x0) * (y1 - y0), 1e-06)
        for region in regions:
            rx0, ry0, rx1, ry1 = region[0], region[1], region[2], region[3]
            ix0, iy0 = max(x0, rx0), max(y0, ry0)
            ix1, iy1 = min(x1, rx1), min(y1, ry1)
            if ix1 <= ix0 or iy1 <= iy0:
                continue
            if (ix1 - ix0) * (iy1 - iy0) / block_area >= overlap_ratio:
                return True
        return False

