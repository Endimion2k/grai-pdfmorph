"""
gr.AI PDF Morph V2.2
Punct de intrare principal al aplicației.

Convertește documente PDF (native sau scanate) în Word (DOC/DOCX)
sau în foi de calcul (XLSX/XLS).
Suport pentru OCR prin Tesseract pentru PDF-uri scanate.

Utilizare:
    grAI-PDFMorph.exe
        pornește interfața grafică.

    grAI-PDFMorph.exe --convert <fișier.pdf> <fișier_ieșire.(xlsx|xls|docx)> [raport.txt]
        conversie fără interfață; scrie un raport text (implicit lângă fișierul de ieșire).
"""
import multiprocessing
import sys
import os

# Obligatoriu într-un executabil PyInstaller: analiza de layout pornește procese
# separate, iar fără asta fiecare subproces ar redeschide interfața.
multiprocessing.freeze_support()

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

sys.path.insert(0, BASE_DIR)


def _convert_headless(pdf_path, output_path, report_path=None):
    """Conversie fără interfață grafică. Returnează codul de ieșire."""
    if report_path is None:
        report_path = os.path.splitext(output_path)[0] + '_raport.txt'

    lines = []

    def log(message):
        lines.append(str(message))

    code = 0
    try:
        from utils.config import find_tesseract, get_ocr_languages
        from core.pdf_analyzer import PDFAnalyzer

        log(f'PDF      : {pdf_path}')
        log(f'Ieșire   : {output_path}')
        log(f'Tesseract: {find_tesseract()}')
        log(f'Limbi OCR: {get_ocr_languages()}')

        analyzer = PDFAnalyzer(pdf_path)
        analyzer.open()
        analyzer.analyze_all()
        summary = analyzer.get_summary()
        analyzer.close()
        log(f'Pagini   : {summary["total_pages"]} — tipuri: {summary["page_types"]}')

        ext = os.path.splitext(output_path)[1].lower()

        from gui.app_window_excel import ExcelAppWindow, EXPORT_FORMATS
        log(f'Formate  : {list(EXPORT_FORMATS.keys())}')

        class _Headless(ExcelAppWindow):
            def __init__(self):
                self.is_processing = False
                self.page_rotations = {}
                self.excluded_pages = set()
                self._temp_pdf = None

            def _update_status(self, text):
                log(f'  {text}')

            def _update_progress(self, value):
                pass

            def _restore_convert_btn(self):
                pass

            class _Root:
                @staticmethod
                def after(delay, fn, *args):
                    pass

            root = _Root()

        worker = _Headless()
        if ext in ('.xlsx', '.xls'):
            worker._convert_to_excel(
                pdf_path, output_path, ext,
                summary['total_pages'], summary['page_types'],
            )
        else:
            worker._convert_pdf(pdf_path, output_path, ext)

        if os.path.isfile(output_path):
            log(f'REZULTAT : OK — {os.path.getsize(output_path)} octeți')
        else:
            log('REZULTAT : EȘUAT — fișierul nu a fost creat')
            code = 1
    except Exception as e:
        import traceback
        log('EROARE   : ' + str(e))
        log(traceback.format_exc())
        code = 1

    try:
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines) + '\n')
    except Exception:
        pass
    return code


def main():
    """Funcția principală care pornește aplicația."""
    args = sys.argv[1:]
    if args and args[0] == '--convert':
        if len(args) < 3:
            return 2
        return _convert_headless(*args[1:4])

    from gui.app_window_excel import ExcelAppWindow
    app = ExcelAppWindow()
    app.run()
    return 0


if __name__ == '__main__':
    sys.exit(main())
