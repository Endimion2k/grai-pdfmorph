"""
Modul pentru scrierea documentelor DOC/DOCX.
Folosește python-docx pentru crearea fișierelor Word.
Păstrează layout-ul vizual din PDF (poziții, fonturi, spații, tabele).
"""
import os
import re
from docx import Document
from docx.shared import Pt, Inches, Cm, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import io

# 1 punct PDF = 1/72 inci
PDF_POINT_TO_INCHES = 1 / 72
# Marginea implicită a paginii Word (0.5 inci = 36 puncte)
DEFAULT_MARGIN_PT = 36

# Caractere de control interzise în XML 1.0
_INVALID_XML_CHARS = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')


def _sanitize(text):
    """Curăță textul de caractere invalide pentru XML/DOCX."""
    if not text:
        return text
    return _INVALID_XML_CHARS.sub('', text)


class DocWriter:
    """Creează documente Word (.docx) din textul extras, păstrând layout-ul vizual."""

    def __init__(self):
        self.document = Document()
        self._setup_default_style()
        self._page_width_pt = 595
        self._page_height_pt = 842

    def _setup_default_style(self):
        """Configurează stilul implicit al documentului."""
        style = self.document.styles['Normal']
        font = style.font
        font.name = 'Arial'
        font.size = Pt(11)

        # Fără spații între paragrafe
        paragraph_format = style.paragraph_format
        paragraph_format.space_before = Pt(0)
        paragraph_format.space_after = Pt(0)
        paragraph_format.line_spacing = 1.0

    def set_page_size(self, width_pt, height_pt):
        """
        Setează dimensiunea paginii Word pe baza dimensiunilor PDF.

        Args:
            width_pt: Lățimea paginii în puncte PDF
            height_pt: Înălțimea paginii în puncte PDF
        """
        self._page_width_pt = width_pt
        self._page_height_pt = height_pt

        section = self.document.sections[-1]
        section.page_width = Inches(width_pt * PDF_POINT_TO_INCHES)
        section.page_height = Inches(height_pt * PDF_POINT_TO_INCHES)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)

    def _pt_to_inches(self, pt_value):
        """Convertește puncte PDF în inci."""
        return pt_value * PDF_POINT_TO_INCHES

    def _make_cell_borderless(self, cell):
        """Face o celulă de tabel fără borduri."""
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tcBorders>'
        )
        tcPr.append(tcBorders)

    def _set_cell_margins(self, cell, top=0, bottom=0, left=0, right=0):
        """Setează marginile unei celule (în twips, 1 inch = 1440 twips)."""
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcMar = parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            f'  <w:top w:w="{top}" w:type="dxa"/>'
            f'  <w:left w:w="{left}" w:type="dxa"/>'
            f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
            f'  <w:right w:w="{right}" w:type="dxa"/>'
            '</w:tcMar>'
        )
        tcPr.append(tcMar)

    def _apply_span_formatting(self, run, span):
        """
        Aplică formatarea din span-ul PyMuPDF pe un run Word.
        Păstrează font, dimensiune, bold, italic, culoare.
        """
        # Dimensiunea fontului
        font_size = span.get('size', 11)
        if font_size > 0:
            run.font.size = Pt(font_size)

        # Culoarea (int RGB în PyMuPDF)
        color = span.get('color', 0)
        if color and color != 0:
            r = (color >> 16) & 255
            g = (color >> 8) & 255
            b = color & 255
            run.font.color.rgb = RGBColor(r, g, b)

        # Numele fontului (fără prefixul de subset „ABCDEF+”)
        font_name = span.get('font', '')
        if font_name:
            clean_name = font_name.split('+')[-1] if '+' in font_name else font_name
            # Elimină sufixele de stil din nume
            base_name = clean_name.replace('-Bold', '').replace('-Italic', '')
            base_name = base_name.replace('-BoldItalic', '').replace('Bold', '')
            base_name = base_name.replace('Italic', '').replace('-Regular', '')
            base_name = base_name.strip('-').strip()
            if base_name:
                run.font.name = base_name

            # Stilul dedus din numele fontului
            if 'Bold' in clean_name or 'bold' in clean_name:
                run.bold = True
            if 'Italic' in clean_name or 'italic' in clean_name or 'Oblique' in clean_name:
                run.italic = True

        # Flagurile PyMuPDF: 1 = superscript, 2 = italic, 16 = bold
        flags = span.get('flags', 0)
        if flags & 1:
            run.font.superscript = True
        if flags & 2:
            run.italic = True
        if flags & 16:
            run.bold = True

    def add_page_text(self, text, page_number=None):
        """
        Adaugă textul unei pagini la document, păstrând structura vizuală.
        Folosit pentru text din OCR.

        Args:
            text: Textul de adăugat
            page_number: Numărul paginii (opțional)
        """
        if not text or not text.strip():
            self.document.add_paragraph('')
            return

        # Fiecare linie devine un paragraf
        lines = text.split('\n')

        for line in lines:
            if not line.strip():
                # Linie goală: paragraf gol, cu spațiu mic după
                p = self.document.add_paragraph('')
                p.paragraph_format.space_after = Pt(2)
                continue

            p = self.document.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)

            # Păstrează indentarea dată de spațiile de la început
            leading_spaces = len(line) - len(line.lstrip(' '))
            if leading_spaces > 0:
                # Aproximativ 0.08 inci pe spațiu (font monospace)
                indent_inches = leading_spaces * 0.08
                p.paragraph_format.left_indent = Inches(indent_inches)

            run = p.add_run(_sanitize(line.rstrip()))
            run.font.name = 'Courier New'
            run.font.size = Pt(10)

    def add_page_with_structure(self, page_dict):
        """
        Adaugă textul unei pagini cu layout vizual fidel.
        Grupează blocurile de text pe zone verticale și folosește tabele
        invizibile pentru a poziționa textul similar cu PDF-ul original.

        Args:
            page_dict: Dicționarul returnat de page.get_text("dict")
        """
        if not page_dict or 'blocks' not in page_dict:
            return

        page_width = page_dict.get('width', self._page_width_pt)
        page_height = page_dict.get('height', self._page_height_pt)
        usable_width = page_width - 2 * DEFAULT_MARGIN_PT

        # Separă blocurile de text de cele cu imagini
        text_blocks = []
        image_blocks = []
        for block in page_dict['blocks']:
            if block.get('type') == 0:
                text_blocks.append(block)
            elif block.get('type') == 1:
                image_blocks.append(block)

        if not text_blocks and not image_blocks:
            return

        # Sortează blocurile de sus în jos, apoi de la stânga la dreapta
        all_blocks = text_blocks + image_blocks
        all_blocks.sort(key=lambda b: (b.get('bbox', [0, 0, 0, 0])[1],
                                       b.get('bbox', [0, 0, 0, 0])[0]))

        # Grupează blocurile pe rânduri vizuale
        rows = self._group_blocks_into_rows(all_blocks, threshold=8)

        prev_bottom = 0

        for row_blocks in rows:
            row_top = min(b['bbox'][1] for b in row_blocks)
            row_bottom = max(b['bbox'][3] for b in row_blocks)

            # Spațiul vertical față de rândul anterior
            vertical_gap = row_top - prev_bottom
            if vertical_gap > 8 and prev_bottom > 0:
                # Paragraf gol pentru a reproduce distanța
                p = self.document.add_paragraph('')
                p.paragraph_format.space_before = Pt(0)
                # Limitează spațiul la maximum 60 de puncte
                gap_pt = min(vertical_gap * 0.7, 60)
                p.paragraph_format.space_after = Pt(gap_pt)
                p.paragraph_format.line_spacing = 1.0

            if len(row_blocks) == 1:
                # Un singur bloc pe rând: paragraf cu indentare
                block = row_blocks[0]
                self._add_single_block(block, page_width, usable_width)
            else:
                # Mai multe blocuri pe același rând: tabel invizibil
                self._add_multi_column_blocks(row_blocks, page_width, usable_width)

            prev_bottom = row_bottom

    def _group_blocks_into_rows(self, blocks, threshold=8):
        """
        Grupează blocurile care au coordonate Y similare (sunt pe același rând).
        Folosește overlap vertical pentru a determina dacă blocurile sunt pe același rând.

        Args:
            blocks: Lista de blocuri
            threshold: Diferența maximă de Y pentru a fi considerate pe același rând
            
        Returns:
            Lista de liste de blocuri (fiecare sub-listă = un rând)
        """
        if not blocks:
            return []

        # Sortează după mijlocul vertical, apoi după X
        sorted_blocks = sorted(blocks,
                               key=lambda b: ((b['bbox'][1] + b['bbox'][3]) / 2,
                                              b['bbox'][0]))

        rows = []
        current_row = [sorted_blocks[0]]

        for block in sorted_blocks[1:]:
            block_top = block['bbox'][1]
            block_bottom = block['bbox'][3]
            block_mid = (block_top + block_bottom) / 2

            # Limitele rândului curent
            row_top = min(b['bbox'][1] for b in current_row)
            row_bottom = max(b['bbox'][3] for b in current_row)
            row_mid = (row_top + row_bottom) / 2

            # Blocul e pe același rând dacă centrele sunt apropiate
            # sau dacă mijlocul blocului cade în interiorul rândului
            center_diff = abs(block_mid - row_mid)
            row_height = row_bottom - row_top
            block_height = block_bottom - block_top
            avg_height = (row_height + block_height) / 2 if (row_height + block_height) > 0 else 20
            # Criterii:
            # 1. centrele sunt la mai puțin de jumătate din înălțimea medie
            # 2. mijlocul blocului e între marginile rândului
            # 3. marginile de sus sunt la cel mult `threshold` puncte
            in_same_row = (center_diff < avg_height * 0.5 or
                           row_top <= block_mid <= row_bottom or
                           abs(block_top - row_top) <= threshold)

            if in_same_row:
                current_row.append(block)
            else:
                rows.append(current_row)
                current_row = [block]

        if current_row:
            rows.append(current_row)

        # În fiecare rând, blocurile se ordonează de la stânga la dreapta
        for row in rows:
            row.sort(key=lambda b: b['bbox'][0])

        return rows

    def _set_cell_width_fixed(self, cell, width_pt):
        """Forțează lățimea unei celule folosind XML direct (în twips)."""
        width_twips = int(width_pt * 20)
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = parse_xml(
            f'<w:tcW {nsdecls("w")} w:w="{width_twips}" w:type="dxa"/>'
        )
        # Înlocuiește lățimea existentă, dacă există
        existing = tcPr.find(qn('w:tcW'))
        if existing is not None:
            tcPr.remove(existing)
        tcPr.append(tcW)

    def _set_table_width_fixed(self, table, width_pt):
        """Forțează lățimea tabelului folosind XML."""
        width_twips = int(width_pt * 20)
        tbl = table._tbl
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = parse_xml(f'<w:tblPr {nsdecls("w")}/>')
            tbl.insert(0, tblPr)
        tblW = parse_xml(
            f'<w:tblW {nsdecls("w")} w:w="{width_twips}" w:type="dxa"/>'
        )
        existing = tblPr.find(qn('w:tblW'))
        if existing is not None:
            tblPr.remove(existing)
        tblPr.append(tblW)

        layout = parse_xml(
            f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'
        )
        existing_layout = tblPr.find(qn('w:tblLayout'))
        if existing_layout is not None:
            tblPr.remove(existing_layout)
        tblPr.append(layout)

    def _add_single_block(self, block, page_width, usable_width):
        """Adaugă un singur bloc de text ca paragraf(e) cu indentare."""
        bbox = block.get('bbox', [0, 0, page_width, 0])
        block_x = bbox[0]

        if block.get('type') == 1:
            # Bloc imagine
            self._add_image_block(block, usable_width)
            return

        for line in block.get('lines', []):
            p = self.document.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.line_spacing = 1.0

            # Indentarea după poziția X a liniei
            line_bbox = line.get('bbox', bbox)
            line_x = line_bbox[0]
            indent_pt = max(0, line_x - DEFAULT_MARGIN_PT)
            if indent_pt > 5:
                p.paragraph_format.left_indent = Pt(indent_pt)

            # Detectează textul centrat sau aliniat la dreapta
            line_x_end = line_bbox[2]
            line_width = line_x_end - line_x
            center_x = (line_x + line_x_end) / 2
            page_center = page_width / 2

            if abs(center_x - page_center) < 20 and line_width < usable_width * 0.7:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.left_indent = None
            elif line_x > page_width * 0.6:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                p.paragraph_format.left_indent = None

            # Adaugă span-urile cu formatarea lor
            for span in line.get('spans', []):
                text = span.get('text', '')
                if not text:
                    continue

                run = p.add_run(_sanitize(text))
                self._apply_span_formatting(run, span)

    def _make_table_borderless(self, table):
        """Elimină complet bordurile unui tabel."""
        tbl = table._tbl
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = parse_xml(f'<w:tblPr {nsdecls("w")}/>')
            tbl.insert(0, tblPr)

        existing = tblPr.find(qn('w:tblBorders'))
        if existing is not None:
            tblPr.remove(existing)
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>'
        )
        tblPr.append(borders)

    def _add_multi_column_blocks(self, row_blocks, page_width, usable_width):
        """
        Adaugă blocuri pe aceeași linie folosind un tabel invizibil cu lățimi fixe.
        Reproduce layout-ul cu coloane (ex: antet factură, 2 coloane de text).
        """
        col_count = len(row_blocks)

        # Calculează lățimea fiecărei coloane din pozițiile X
        # ale blocurilor din PDF
        first_x = row_blocks[0]['bbox'][0]
        last_x_end = row_blocks[-1]['bbox'][2]

        # Lățimea totală ocupată (cel puțin jumătate din pagină)
        total_span = max(last_x_end - first_x, usable_width * 0.5)

        # Fiecare coloană se întinde până la începutul următoarei
        col_widths_pt = []
        for i, block in enumerate(row_blocks):
            bbox = block['bbox']
            if i < col_count - 1:
                # Până la începutul blocului următor
                next_x = row_blocks[i + 1]['bbox'][0]
                col_w = next_x - bbox[0]
            else:
                # Ultima coloană: până la marginea din dreapta
                col_w = max(bbox[2] - bbox[0], page_width - bbox[0] - DEFAULT_MARGIN_PT)
            # Lățime minimă de 50 de puncte
            col_w = max(col_w, 50)
            col_widths_pt.append(col_w)

        # Scalează coloanele dacă depășesc lățimea utilă
        total_col_width = sum(col_widths_pt)
        if total_col_width > usable_width:
            scale = usable_width / total_col_width
            col_widths_pt = [w * scale for w in col_widths_pt]

        # Tabel cu un singur rând și câte o coloană pentru fiecare bloc
        table = self.document.add_table(rows=1, cols=col_count)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False

        # Lățime fixă pentru tabel
        self._set_table_width_fixed(table, usable_width)

        # Umple celulele
        row = table.rows[0]
        for i, block in enumerate(row_blocks):
            cell = row.cells[i]
            self._make_cell_borderless(cell)
            self._set_cell_margins(cell, top=0, bottom=0, left=10, right=10)

            # Lățime fixă pentru celulă
            self._set_cell_width_fixed(cell, col_widths_pt[i])

            if block.get('type') == 1:
                # Imaginile nu se pun în celule
                continue

            # Primul paragraf al celulei există deja
            first_line = True
            for line in block.get('lines', []):
                if first_line:
                    p = cell.paragraphs[0]
                    first_line = False
                else:
                    p = cell.add_paragraph()

                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.line_spacing = 1.0

                for span in line.get('spans', []):
                    text = span.get('text', '')
                    if not text:
                        continue
                    run = p.add_run(_sanitize(text))
                    self._apply_span_formatting(run, span)

        # Tabelul nu trebuie să aibă borduri vizibile
        self._make_table_borderless(table)

    def _add_image_block(self, block, usable_width):
        """Adaugă un bloc imagine la document."""

        # Imaginile care nu pot fi citite sunt ignorate
        try:
            bbox = block.get('bbox', [0, 0, 100, 100])
            img_width_pt = bbox[2] - bbox[0]
            img_width_inches = min(self._pt_to_inches(img_width_pt),
                                   self._pt_to_inches(usable_width))

            if 'image' in block:
                image_data = block['image']
                image_stream = io.BytesIO(image_data)
                self.document.add_picture(image_stream,
                                          width=Inches(img_width_inches))
        except Exception:
            pass

    def add_image(self, image_data, width_inches=6.0):
        """
        Adaugă o imagine la document.

        Args:
            image_data: Bytes-urile imaginii
            width_inches: Lățimea imaginii în inci
        """
        try:
            image_stream = io.BytesIO(image_data)
            self.document.add_picture(image_stream, width=Inches(width_inches))
        except Exception:
            pass

    def add_table_data(self, table_data, usable_width=None):
        """
        Adaugă un tabel detectat la document cu borduri și formatare.

        Args:
            table_data: Obiect TableData cu rows_data, num_rows, num_cols
            usable_width: Lățimea disponibilă în puncte PDF (opțional)
        """
        if not table_data or not table_data.rows_data:
            return

        num_rows = table_data.num_rows
        num_cols = table_data.num_cols

        if num_rows < 1 or num_cols < 1:
            return

        # Creează tabelul Word
        table = self.document.add_table(rows=num_rows, cols=num_cols)
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        table.autofit = False

        # Lățimea tabelului și a coloanelor
        if usable_width:
            self._set_table_width_fixed(table, usable_width)
            col_width_pt = usable_width / num_cols
        else:
            page_usable = self._page_width_pt - 2 * DEFAULT_MARGIN_PT
            self._set_table_width_fixed(table, page_usable)
            col_width_pt = page_usable / num_cols

        # Borduri vizibile
        self._set_table_borders(table)

        # Umple celulele
        for r_idx, row_data in enumerate(table_data.rows_data):
            row = table.rows[r_idx]
            for c_idx in range(num_cols):
                cell = row.cells[c_idx]
                self._set_cell_width_fixed(cell, col_width_pt)
                self._set_cell_margins(cell, top=30, bottom=30, left=40, right=40)

                # Rândurile mai scurte se completează cu celule goale
                cell_text = row_data[c_idx] if c_idx < len(row_data) else ''
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.line_spacing = 1.0

                if cell_text:
                    run = p.add_run(_sanitize(cell_text))
                    run.font.size = Pt(9)
                    run.font.name = 'Arial'

                    # Primul rând (antetul) e bold
                    if r_idx == 0:
                        run.bold = True

    def _set_table_borders(self, table):
        """Setează borduri vizibile pe un tabel Word."""
        tbl = table._tbl
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = parse_xml(f'<w:tblPr {nsdecls("w")}/>')
            tbl.insert(0, tblPr)

        existing = tblPr.find(qn('w:tblBorders'))
        if existing is not None:
            tblPr.remove(existing)
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '</w:tblBorders>'
        )
        tblPr.append(borders)

    def add_page_with_tables(self, page_dict, tables, page_width=None):
        """
        Adaugă conținutul unei pagini intercalând text și tabele,
        pe baza pozițiilor verticale.

        Args:
            page_dict: Dicționarul de structură a paginii (din PyMuPDF)
            tables: Lista de TableData detectate pe pagină
            page_width: Lățimea paginii în PDF points
        """
        if not tables:
            # Fără tabele: layout-ul obișnuit
            if page_dict:
                self.add_page_with_structure(page_dict)
            return

        pw = page_width or self._page_width_pt
        usable = pw - 2 * DEFAULT_MARGIN_PT

        # Construiește lista de elemente (tabele și blocuri de text)
        # cu poziția lor verticală, ca să fie adăugate în ordinea
        # din pagină
        elements = []

        # Zonele ocupate de tabele
        table_regions = []
        for tbl in tables:
            elements.append({
                'type': 'table',
                'y_top': tbl.bbox[1],
                'y_bottom': tbl.bbox[3],
                'data': tbl,
            })
            table_regions.append(tbl.bbox)

        # Blocurile de text care nu se suprapun cu tabelele
        if page_dict and 'blocks' in page_dict:
            for block in page_dict['blocks']:
                if block.get('type') != 0:
                    continue
                bbox = block.get('bbox', [0, 0, 0, 0])
                block_mid_y = (bbox[1] + bbox[3]) / 2

                # Textul din interiorul unui tabel e deja în tabel
                in_table = False
                for tr in table_regions:
                    # Mijlocul blocului e în zona verticală a tabelului
                    # și blocul se suprapune orizontal cu tabelul
                    if (tr[1] - 5 <= block_mid_y <= tr[3] + 5 and
                            bbox[0] < tr[2] and bbox[2] > tr[0]):
                        in_table = True
                        break

                if not in_table:
                    elements.append({
                        'type': 'text_block',
                        'y_top': bbox[1],
                        'y_bottom': bbox[3],
                        'data': block,
                    })

        # Ordonează elementele de sus în jos
        elements.sort(key=lambda e: e['y_top'])

        # Adaugă elementele în ordine
        prev_bottom = 0
        for elem in elements:
            # Spațiul vertical față de elementul anterior
            gap = elem['y_top'] - prev_bottom
            if gap > 10 and prev_bottom > 0:
                p = self.document.add_paragraph('')
                p.paragraph_format.space_before = Pt(0)
                gap_pt = min(gap * 0.7, 40)
                p.paragraph_format.space_after = Pt(gap_pt)
                p.paragraph_format.line_spacing = 1.0

            if elem['type'] == 'table':
                # Tabelul nu depășește lățimea utilă
                tbl_data = elem['data']
                tbl_width = tbl_data.bbox[2] - tbl_data.bbox[0]
                effective_width = min(tbl_width, usable)
                self.add_table_data(tbl_data, usable_width=effective_width)
            else:
                # Bloc de text
                block = elem['data']
                self._add_single_block(block, pw, usable)

            prev_bottom = elem['y_bottom']

    def add_page_break(self):
        """Adaugă un page break."""
        self.document.add_page_break()

    def save_docx(self, output_path):
        """
        Salvează documentul ca .docx.

        Args:
            output_path: Calea fișierului de output
        """

        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)

        self.document.save(output_path)
        return output_path

    def save_doc(self, output_path):
        """
        Salvează documentul ca .doc.
        Notă: python-docx nu suportă .doc nativ.
        Salvăm ca .docx și informăm utilizatorul.
        Alternativ, se poate folosi LibreOffice pentru conversie.

        Args:
            output_path: Calea fișierului de output
        """
        # Salvează întâi ca .docx
        docx_path = output_path.replace('.doc', '.docx')
        if docx_path == output_path:
            docx_path = output_path + 'x'

        self.document.save(docx_path)

        # Încearcă conversia la .doc cu LibreOffice, dacă e instalat
        try:
            import subprocess
            lo_paths = [
                r'C:\Program Files\LibreOffice\program\soffice.exe',
                r'C:\Program Files (x86)\LibreOffice\program\soffice.exe',
            ]
            lo_path = None
            for p in lo_paths:
                if os.path.isfile(p):
                    lo_path = p
                    break

            if lo_path:
                output_dir = os.path.dirname(output_path) or '.'
                subprocess.run([
                    lo_path,
                    '--headless',
                    '--convert-to', 'doc',
                    '--outdir', output_dir,
                    docx_path,
                ], timeout=60, check=True)

                # Dacă .doc a fost creat, .docx intermediar se șterge
                doc_result = os.path.splitext(docx_path)[0] + '.doc'
                if os.path.isfile(doc_result):
                    os.remove(docx_path)
                    return doc_result

        except Exception:
            pass

        # Fără LibreOffice (sau conversia a eșuat): fișierul rămâne .docx,
        # salvat sub numele cerut (Word îl deschide și cu extensia .doc)
        if os.path.isfile(docx_path):
            if os.path.isfile(output_path):
                os.remove(output_path)
            os.rename(docx_path, output_path)

        return output_path
