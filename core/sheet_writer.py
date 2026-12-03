"""
Modul pentru scrierea foilor de calcul XLS/XLSX.
"""
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_INVALID_XML_CHARS = re.compile('[\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f]')

MAX_COL_WIDTH = 60
MIN_COL_WIDTH = 8
MAX_SHEET_NAME = 31


def _sanitize(text):
    """Curăță textul de caractere invalide pentru XML/XLSX."""
    if not text:
        return ''
    return _INVALID_XML_CHARS.sub('', str(text))


def _safe_sheet_name(name, used):
    """Construiește un nume de foaie valid și unic (max 31 caractere)."""
    name = re.sub('[\\\\/*?:\\[\\]]', '-', str(name)).strip() or 'Foaie'
    name = name[:MAX_SHEET_NAME]
    candidate = name
    index = 2
    while candidate.lower() in used:
        suffix = f'_{index}'
        candidate = name[:MAX_SHEET_NAME - len(suffix)] + suffix
        index += 1
    used.add(candidate.lower())
    return candidate


class SheetWriter:
    """Construiește un registru Excel din conținutul extras dintr-un PDF."""

    def __init__(self, table_mode='page'):
        """
        Args:
            table_mode: 'page'  – o foaie per pagină PDF (implicit)
                        'table' – o foaie per tabel detectat
        """
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.table_mode = table_mode
        self._used_names = set()
        self._sheet_count = 0
        self.tables_written = 0

        self.header_font = Font(bold=True, size=10)
        self.header_fill = PatternFill('solid', fgColor='DCE6F1')
        self.text_font = Font(size=10)
        self.title_font = Font(bold=True, size=11, color='1F4E79')
        thin = Side(style='thin', color='808080')
        self.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        self.wrap = Alignment(wrap_text=True, vertical='top')

    def _new_sheet(self, title):
        self._sheet_count += 1
        sheet = self.workbook.create_sheet(_safe_sheet_name(title, self._used_names))
        return sheet

    def _write_table(self, sheet, table, start_row, with_header=True):
        """Scrie un tabel începând de la rândul start_row. Returnează rândul următor."""
        rows_data = getattr(table, 'rows_data', None) or []
        if not rows_data:
            return start_row

        widths = {}
        row_index = start_row
        for table_row_index, row in enumerate(rows_data):
            for col_index, value in enumerate(row, start=1):
                cell = sheet.cell(row=row_index, column=col_index)
                cell.value = _sanitize(value)
                cell.border = self.border
                cell.alignment = self.wrap
                if with_header and table_row_index == 0:
                    cell.font = self.header_font
                    cell.fill = self.header_fill
                else:
                    cell.font = self.text_font
                longest = max(
                    (len(part) for part in str(cell.value or '').splitlines()),
                    default=0,
                )
                if longest > widths.get(col_index, 0):
                    widths[col_index] = longest
            row_index += 1

        for col_index, width in widths.items():
            letter = get_column_letter(col_index)
            current = sheet.column_dimensions[letter].width or 0
            target = min(max(width + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
            if target > current:
                sheet.column_dimensions[letter].width = target

        if with_header and len(rows_data) > 1:
            sheet.freeze_panes = sheet.cell(row=start_row + 1, column=1)

        self.tables_written += 1
        return row_index

    def _write_text_lines(self, sheet, lines, start_row):
        """Scrie linii de text simplu în coloana A."""
        row_index = start_row
        longest = 0
        for line in lines:
            line = _sanitize(line).strip()
            if not line:
                row_index += 1
                continue
            cell = sheet.cell(row=row_index, column=1)
            cell.value = line
            cell.font = self.text_font
            cell.alignment = Alignment(vertical='top')
            longest = max(longest, len(line))
            row_index += 1

        if longest:
            letter = get_column_letter(1)
            current = sheet.column_dimensions[letter].width or 0
            target = min(max(longest + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
            if target > current:
                sheet.column_dimensions[letter].width = target
        return row_index

    def add_page(self, page_number, tables=None, text_lines=None):
        """
        Adaugă conținutul unei pagini PDF în registru.

        Args:
            page_number: numărul paginii (0-indexat)
            tables: listă de TableData detectate pe pagină
            text_lines: liniile de text din afara tabelelor
        """
        tables = tables or []
        text_lines = text_lines or []

        if self.table_mode == 'table' and tables:
            for table_index, table in enumerate(tables, start=1):
                sheet = self._new_sheet(f'Pag {page_number + 1} - Tabel {table_index}')
                self._write_table(sheet, table, 1)
            if text_lines:
                sheet = self._new_sheet(f'Pag {page_number + 1} - Text')
                self._write_text_lines(sheet, text_lines, 1)
            return

        sheet = self._new_sheet(f'Pagina {page_number + 1}')
        row_index = 1

        for table_index, table in enumerate(tables, start=1):
            if len(tables) > 1:
                title_cell = sheet.cell(row=row_index, column=1)
                title_cell.value = f'Tabel {table_index}'
                title_cell.font = self.title_font
                row_index += 1
            row_index = self._write_table(sheet, table, row_index)
            row_index += 1

        if text_lines:
            if tables:
                title_cell = sheet.cell(row=row_index, column=1)
                title_cell.value = 'Text în afara tabelelor'
                title_cell.font = self.title_font
                row_index += 1
            self._write_text_lines(sheet, text_lines, row_index)

    def has_content(self):
        """Verifică dacă registrul conține cel puțin o foaie."""
        return self._sheet_count > 0

    def _ensure_not_empty(self):
        if not self._sheet_count:
            sheet = self._new_sheet('Rezultat')
            sheet.cell(row=1, column=1).value = 'Nu s-a extras conținut din PDF.'

    def save_xlsx(self, output_path):
        """Salvează registrul ca .xlsx."""
        self._ensure_not_empty()
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)
        self.workbook.save(output_path)
        return output_path

    def save_xls(self, output_path):
        """
        Salvează registrul ca .xls (format Excel 97-2003).

        Folosește xlwt dacă este disponibil; altfel încearcă LibreOffice și,
        în ultimă instanță, scrie fișierul în format xlsx sub extensia .xls.
        """
        self._ensure_not_empty()
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)

        if self._save_xls_native(output_path):
            return output_path

        xlsx_path = os.path.splitext(output_path)[0] + '.xlsx'
        temp_path = xlsx_path
        if os.path.abspath(temp_path) == os.path.abspath(output_path):
            temp_path = output_path + 'x'
        self.workbook.save(temp_path)

        converted = self._convert_with_libreoffice(temp_path, output_path)
        if converted:
            if os.path.isfile(temp_path) and os.path.abspath(temp_path) != os.path.abspath(converted):
                os.remove(temp_path)
            return converted

        if os.path.isfile(temp_path):
            if os.path.isfile(output_path):
                os.remove(output_path)
            os.rename(temp_path, output_path)
        return output_path

    def _save_xls_native(self, output_path):
        """Scrie un .xls real folosind xlwt. Returnează True la succes."""
        try:
            import xlwt
        except ImportError:
            return False

        try:
            book = xlwt.Workbook(encoding='utf-8')
            header_style = xlwt.easyxf(
                'font: bold on, height 200; pattern: pattern solid, fore_colour gray25;'
                'borders: left thin, right thin, top thin, bottom thin;'
                'align: wrap on, vert top'
            )
            cell_style = xlwt.easyxf(
                'font: height 200; borders: left thin, right thin, top thin, bottom thin;'
                'align: wrap on, vert top'
            )
            plain_style = xlwt.easyxf('font: height 200; align: vert top')

            for sheet in self.workbook.worksheets:
                # xlwt: max 65536 rânduri / 256 coloane per foaie
                out_sheet = book.add_sheet(sheet.title[:MAX_SHEET_NAME], cell_overwrite_ok=True)
                widths = {}
                for row_index, row in enumerate(sheet.iter_rows()):
                    if row_index >= 65536:
                        break
                    for cell in row:
                        col_index = cell.column - 1
                        if col_index >= 256 or cell.value is None:
                            continue
                        value = _sanitize(cell.value)
                        if cell.border and cell.border.left and cell.border.left.style:
                            style = header_style if (cell.font and cell.font.bold) else cell_style
                        else:
                            style = plain_style
                        out_sheet.write(row_index, col_index, value, style)
                        longest = max(
                            (len(part) for part in value.splitlines()), default=0
                        )
                        if longest > widths.get(col_index, 0):
                            widths[col_index] = longest

                for col_index, width in widths.items():
                    target = min(max(width + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
                    out_sheet.col(col_index).width = min(256 * target, 65535)

            book.save(output_path)
            return os.path.isfile(output_path)
        except Exception as exc:
            print(f'Eroare la scrierea .xls cu xlwt: {exc}')
            return False

    def _convert_with_libreoffice(self, xlsx_path, output_path):
        """Convertește xlsx în xls folosind LibreOffice, dacă este instalat."""
        try:
            import subprocess

            lo_paths = [
                'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
                'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
            ]
            lo_path = None
            for path in lo_paths:
                if os.path.isfile(path):
                    lo_path = path
                    break
            if not lo_path:
                return None

            output_dir = os.path.dirname(output_path) or '.'
            subprocess.run(
                [lo_path, '--headless', '--convert-to', 'xls', '--outdir', output_dir, xlsx_path],
                timeout=60,
                check=True,
            )
            xls_result = os.path.splitext(xlsx_path)[0] + '.xls'
            if os.path.isfile(xls_result):
                if os.path.abspath(xls_result) != os.path.abspath(output_path):
                    if os.path.isfile(output_path):
                        os.remove(output_path)
                    os.rename(xls_result, output_path)
                return output_path
        except Exception:
            pass
        return None

    def save(self, output_path, ext=None):
        """Salvează în funcție de extensie (.xlsx sau .xls)."""
        ext = (ext or os.path.splitext(output_path)[1]).lower()
        if ext == '.xls':
            return self.save_xls(output_path)
        return self.save_xlsx(output_path)
