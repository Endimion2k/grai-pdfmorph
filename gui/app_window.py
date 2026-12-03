"""
Fereastra principală a aplicației gr.AI PDF Morph.
Interfață grafică cu tkinter, suport drag & drop, bară de progres.
"""
import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Drag & drop (opțional, dacă tkinterdnd2 e instalat)
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except ImportError:
    HAS_DND = False

from utils.config import (
    APP_TITLE, APP_MIN_WIDTH, APP_MIN_HEIGHT, EXPORT_FORMATS,
    find_tesseract, is_tesseract_bundled,
)
from utils.file_utils import validate_pdf, get_file_size_mb, get_output_path, sanitize_text
from utils.tesseract_setup import is_portable_installed, setup_portable_tesseract, get_portable_dir

# Module core
from core.pdf_analyzer import PDFAnalyzer
from core.pdf_reader_native import NativePDFReader
from core.pdf_reader_ocr import OCRPDFReader
from core.doc_writer import DocWriter
from core.table_detector import TableDetector

# pdf2docx (conversie de calitate, opțional)
try:
    from pdf2docx import Converter as PDF2DOCXConverter
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False


class AppWindow:
    """Fereastra principală a aplicației."""

    def __init__(self):
        # Fereastra principală (cu suport drag & drop, dacă e disponibil)
        if HAS_DND:
            self.root = TkinterDnD.Tk()
        else:
            self.root = tk.Tk()

        self.root.title(APP_TITLE)
        self.root.minsize(APP_MIN_WIDTH, APP_MIN_HEIGHT)
        self.root.geometry(f"{APP_MIN_WIDTH}x{APP_MIN_HEIGHT}")

        # Centrează fereastra
        self._center_window()

        # Variabile
        self.pdf_path = tk.StringVar()
        self.output_format = tk.StringVar(value="DOCX (.docx)")
        self.status_text = tk.StringVar(value="Gata. Selectați un fișier PDF.")
        self.pdf_info_text = tk.StringVar(value="")
        self.is_processing = False

        # Construiește interfața
        self._build_ui()

        # Stilul vizual
        self._setup_style()

    def _center_window(self):
        """Centrează fereastra pe ecran."""
        self.root.update_idletasks()
        w = APP_MIN_WIDTH
        h = APP_MIN_HEIGHT
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    # Paleta de culori gr.AI
    HEADER_BG = "#111111"
    HEADER_FG = "#FFFFFF"
    ACCENT_GOLD = "#D4A84B"
    BG_COLOR = "#F2F2F0"
    CARD_BG = "#FFFFFF"
    TEXT_PRIMARY = "#111111"
    TEXT_SECONDARY = "#5E5E5E"
    TEXT_MUTED = "#A3A39E"
    BTN_PRIMARY = "#C41E3A"
    BTN_HOVER = "#9E1830"
    SUCCESS = "#3F6B4E"
    DROP_BG = "#FAFAF8"
    DROP_BORDER = "#DCDCD7"
    DROP_ACTIVE = "#E3EDE6"
    PROGRESS_TROUGH = "#E6E6E1"
    SEPARATOR = "#DCDCD7"

    def _setup_style(self):
        """Configurează stilul vizual profesional."""
        style = ttk.Style()
        style.theme_use('clam')

        self.root.configure(bg=self.BG_COLOR)

        # Cadre
        style.configure('TFrame', background=self.BG_COLOR)
        style.configure('Card.TFrame', background=self.CARD_BG)
        style.configure('Header.TFrame', background=self.HEADER_BG)

        # Etichete
        style.configure('Title.TLabel',
                        font=('Segoe UI', 20, 'bold'),
                        foreground=self.HEADER_FG,
                        background=self.HEADER_BG)

        style.configure('Subtitle.TLabel',
                        font=('Segoe UI', 10),
                        foreground=self.ACCENT_GOLD,
                        background=self.HEADER_BG)

        style.configure('SectionTitle.TLabel',
                        font=('Segoe UI', 11, 'bold'),
                        foreground=self.TEXT_PRIMARY,
                        background=self.CARD_BG)

        style.configure('Info.TLabel',
                        font=('Segoe UI', 9),
                        foreground=self.TEXT_PRIMARY,
                        background=self.CARD_BG)

        style.configure('Status.TLabel',
                        font=('Segoe UI', 9),
                        foreground=self.TEXT_SECONDARY,
                        background=self.BG_COLOR)

        style.configure('CardBody.TLabel',
                        font=('Segoe UI', 10),
                        foreground=self.TEXT_PRIMARY,
                        background=self.CARD_BG)

        # Carduri (LabelFrame)
        style.configure('Card.TLabelframe',
                        background=self.CARD_BG,
                        foreground=self.TEXT_PRIMARY,
                        relief='flat',
                        borderwidth=0)
        style.configure('Card.TLabelframe.Label',
                        font=('Segoe UI', 10, 'bold'),
                        foreground=self.BTN_PRIMARY,
                        background=self.CARD_BG)

        # Butonul de conversie
        style.configure('Convert.TButton',
                        font=('Segoe UI', 11, 'bold'),
                        padding=(24, 12),
                        background=self.BTN_PRIMARY,
                        foreground='#FFFFFF')
        style.map('Convert.TButton',
                  background=[('active', self.BTN_HOVER),
                              ('pressed', self.BTN_HOVER)])

        style.configure('Browse.TButton',
                        font=('Segoe UI', 9),
                        padding=(16, 6))

        # Butoane radio
        style.configure('TRadiobutton',
                        font=('Segoe UI', 10),
                        background=self.CARD_BG,
                        foreground=self.TEXT_PRIMARY)

        # Câmp de text
        style.configure('TEntry',
                        fieldbackground='#FFFFFF',
                        foreground=self.TEXT_PRIMARY,
                        bordercolor=self.DROP_BORDER,
                        lightcolor=self.DROP_BORDER)

        # Bara de progres
        style.configure('Green.Horizontal.TProgressbar',
                        troughcolor=self.PROGRESS_TROUGH,
                        background=self.SUCCESS,
                        thickness=8)

        # Separator
        style.configure('TSeparator', background=self.SEPARATOR)

    def _build_ui(self):
        """Construiește interfața grafică profesională."""
        # Cadrul exterior
        outer_frame = tk.Frame(self.root, bg=self.BG_COLOR)
        outer_frame.pack(fill=tk.BOTH, expand=True)

        # ==========================================
        # ANTET
        # ==========================================
        header = tk.Frame(outer_frame, bg=self.HEADER_BG, height=90)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        header_inner = tk.Frame(header, bg=self.HEADER_BG)
        header_inner.pack(fill=tk.BOTH, expand=True, padx=28, pady=14)

        # Linia aurie de sub antet
        tk.Frame(outer_frame, bg=self.ACCENT_GOLD, height=3).pack(fill=tk.X)

        # Titlu
        title_lbl = tk.Label(header_inner,
                             text="gr.AI PDF Morph  ·  Convertor PDF",
                             font=('Segoe UI', 20, 'bold'),
                             fg=self.HEADER_FG, bg=self.HEADER_BG)
        title_lbl.pack(anchor=tk.W)

        # Subtitlu
        subtitle_lbl = tk.Label(header_inner,
                                text="PDF în Word și Excel, cu OCR pentru scanări",
                                font=('Segoe UI', 10),
                                fg=self.ACCENT_GOLD, bg=self.HEADER_BG)
        subtitle_lbl.pack(anchor=tk.W, pady=(2, 0))

        # ==========================================
        # CORPUL PRINCIPAL
        # ==========================================
        body = tk.Frame(outer_frame, bg=self.BG_COLOR)
        body.pack(fill=tk.BOTH, expand=True, padx=24, pady=16)

        # --- Cardul de încărcare ---
        load_card = tk.Frame(body, bg=self.CARD_BG, bd=0,
                             highlightthickness=1, highlightbackground=self.SEPARATOR,
                             highlightcolor=self.SEPARATOR)
        load_card.pack(fill=tk.X, pady=(0, 12))

        load_inner = tk.Frame(load_card, bg=self.CARD_BG)
        load_inner.pack(fill=tk.X, padx=20, pady=16)

        # Titlul secțiunii
        tk.Label(load_inner, text="📂  Încarcă fișier PDF",
                 font=('Segoe UI', 11, 'bold'),
                 fg=self.BTN_PRIMARY, bg=self.CARD_BG).pack(anchor=tk.W, pady=(0, 10))

        # Zona de drag & drop
        self.drop_frame = tk.Frame(load_inner, bg=self.DROP_BG,
                                   highlightthickness=2,
                                   highlightbackground=self.DROP_BORDER,
                                   highlightcolor=self.DROP_BORDER,
                                   height=72)
        self.drop_frame.pack(fill=tk.X, pady=(0, 12))
        self.drop_frame.pack_propagate(False)

        drop_label_text = ("Trage fișierul PDF aici  sau  apasă pentru a selecta"
                           if HAS_DND
                           else "Apasă pentru a selecta un fișier PDF")

        self.drop_label = tk.Label(self.drop_frame, text=drop_label_text,
                                   font=('Segoe UI', 10),
                                   fg=self.TEXT_MUTED, bg=self.DROP_BG,
                                   cursor='hand2')
        self.drop_label.pack(expand=True, fill=tk.BOTH)

        # Înregistrare drag & drop
        if HAS_DND:
            self.drop_frame.drop_target_register(DND_FILES)
            self.drop_frame.dnd_bind('<<Drop>>', self._on_drop)
            self.drop_frame.dnd_bind('<<DragEnter>>', self._on_drag_enter)
            self.drop_frame.dnd_bind('<<DragLeave>>', self._on_drag_leave)

            self.drop_label.drop_target_register(DND_FILES)
            self.drop_label.dnd_bind('<<Drop>>', self._on_drop)
            self.drop_label.dnd_bind('<<DragEnter>>', self._on_drag_enter)
            self.drop_label.dnd_bind('<<DragLeave>>', self._on_drag_leave)

        # Click pe zonă = deschide dialogul
        self.drop_label.bind('<Button-1>', lambda e: self._browse_file())

        # Calea fișierului + butonul de selecție
        path_frame = tk.Frame(load_inner, bg=self.CARD_BG)
        path_frame.pack(fill=tk.X)

        self.path_entry = ttk.Entry(path_frame, textvariable=self.pdf_path,
                                    state='readonly', font=('Segoe UI', 9))
        self.path_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        ttk.Button(path_frame, text="📁 Selectează",
                   command=self._browse_file,
                   style='Browse.TButton').pack(side=tk.RIGHT)

        # Informații despre PDF
        self.info_label = tk.Label(load_inner, textvariable=self.pdf_info_text,
                                   font=('Segoe UI', 9),
                                   fg=self.TEXT_SECONDARY, bg=self.CARD_BG,
                                   wraplength=600, anchor=tk.W, justify=tk.LEFT)
        self.info_label.pack(fill=tk.X, pady=(10, 0))

        # --- Cardul de opțiuni ---
        options_card = tk.Frame(body, bg=self.CARD_BG, bd=0,
                                highlightthickness=1, highlightbackground=self.SEPARATOR,
                                highlightcolor=self.SEPARATOR)
        options_card.pack(fill=tk.X, pady=(0, 12))

        options_inner = tk.Frame(options_card, bg=self.CARD_BG)
        options_inner.pack(fill=tk.X, padx=20, pady=16)

        tk.Label(options_inner, text="⚙️  Opțiuni export",
                 font=('Segoe UI', 11, 'bold'),
                 fg=self.BTN_PRIMARY, bg=self.CARD_BG).pack(anchor=tk.W, pady=(0, 10))

        format_frame = tk.Frame(options_inner, bg=self.CARD_BG)
        format_frame.pack(fill=tk.X)

        tk.Label(format_frame, text="Format de salvare:",
                 font=('Segoe UI', 10),
                 fg=self.TEXT_PRIMARY, bg=self.CARD_BG).pack(side=tk.LEFT, padx=(0, 14))

        for fmt_name in EXPORT_FORMATS:
            ttk.Radiobutton(format_frame, text=fmt_name,
                            variable=self.output_format,
                            value=fmt_name).pack(side=tk.LEFT, padx=5)

        # --- Butonul de conversie ---
        btn_frame = tk.Frame(body, bg=self.BG_COLOR)
        btn_frame.pack(fill=tk.X, pady=(4, 8))

        self.convert_btn = tk.Button(btn_frame,
                                     text="🔄  Convertește și Salvează",
                                     font=('Segoe UI', 12, 'bold'),
                                     fg='#FFFFFF', bg=self.BTN_PRIMARY,
                                     activebackground=self.BTN_HOVER,
                                     activeforeground='#FFFFFF',
                                     relief='flat', cursor='hand2',
                                     padx=32, pady=10,
                                     command=self._start_conversion)
        self.convert_btn.pack()

        # Efect hover
        self.convert_btn.bind('<Enter>',
                              lambda e: self.convert_btn.configure(bg=self.BTN_HOVER))
        self.convert_btn.bind('<Leave>',
                              lambda e: self.convert_btn.configure(bg=self.BTN_PRIMARY))

        # --- Bara de progres ---
        progress_frame = tk.Frame(body, bg=self.BG_COLOR)
        progress_frame.pack(fill=tk.X, pady=(0, 6))

        self.progress_bar = ttk.Progressbar(progress_frame, mode='determinate',
                                            style='Green.Horizontal.TProgressbar',
                                            length=400)
        self.progress_bar.pack(fill=tk.X)

        # ==========================================
        # SUBSOL
        # ==========================================
        footer = tk.Frame(outer_frame, bg=self.HEADER_BG, height=28)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        footer.pack_propagate(False)

        tk.Label(footer,
                 text="gr.AI  ·  by Catalin Popa  ·  2026",
                 font=('Segoe UI', 8),
                 fg=self.ACCENT_GOLD, bg=self.HEADER_BG
                 ).pack(expand=True)

        # ==========================================
        # BARA DE STATUS
        # ==========================================
        status_bar = tk.Frame(outer_frame, bg='#EDEDE9', height=40)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        status_inner = tk.Frame(status_bar, bg='#EDEDE9')
        status_inner.pack(fill=tk.BOTH, expand=True, padx=20)

        tk.Label(status_inner, textvariable=self.status_text,
                 font=('Segoe UI', 9),
                 fg=self.TEXT_SECONDARY, bg='#EDEDE9',
                 anchor=tk.W).pack(side=tk.LEFT, fill=tk.X, expand=True, pady=8)

        # Starea Tesseract
        if find_tesseract():
            tesseract_status = "✅ Tesseract OCR"
            tess_fg = self.TEXT_MUTED
        else:
            tesseract_status = "⚠️ Tesseract OCR lipsă (click pentru instalare)"
            tess_fg = '#B08A3E'
        self.tesseract_label = tk.Label(
            status_inner, text=tesseract_status,
            font=('Segoe UI', 8),
            fg=tess_fg, bg='#EDEDE9',
            anchor=tk.E, cursor='hand2'
        )
        self.tesseract_label.pack(side=tk.RIGHT, pady=8)
        self.tesseract_label.bind('<Button-1>', lambda e: self._show_tesseract_help())


    # --- Evenimente ---
    def _browse_file(self):
        """Deschide dialogul de selecție fișier."""
        if self.is_processing:
            return

        file_path = filedialog.askopenfilename(
            title="Selectează un fișier PDF",
            filetypes=[("Fișiere PDF", "*.pdf"), ("Toate fișierele", "*.*")]
        )
        if file_path:
            self._load_pdf(file_path)

    def _on_drop(self, event):
        """Handler pentru drag & drop."""
        if self.is_processing:
            return

        # Calea poate veni între acolade, dacă are spații
        file_path = event.data
        # Elimină acoladele
        if file_path.startswith('{') and file_path.endswith('}'):
            file_path = file_path[1:-1]

        # Dacă s-au tras mai multe fișiere, îl păstrăm pe primul
        if ' ' in file_path and not os.path.isfile(file_path):
            file_path = file_path.split('}')[0].replace('{', '')

        self._on_drag_leave(None)
        self._load_pdf(file_path)

    def _on_drag_enter(self, event):
        """Highlight la drag enter."""
        self.drop_frame.configure(bg=self.DROP_ACTIVE,
                                  highlightbackground='#3F6B4E')
        self.drop_label.configure(bg=self.DROP_ACTIVE, fg='#3F6B4E')

    def _on_drag_leave(self, event):
        """Reset la drag leave."""
        self.drop_frame.configure(bg=self.DROP_BG,
                                  highlightbackground=self.DROP_BORDER)
        self.drop_label.configure(bg=self.DROP_BG, fg=self.TEXT_MUTED)

    def _load_pdf(self, file_path):
        """Încarcă și analizează un fișier PDF."""
        # Validare
        is_valid, message = validate_pdf(file_path)
        if not is_valid:
            messagebox.showerror("Eroare", message)
            return

        self.pdf_path.set(file_path)
        self.drop_label.configure(text=f"✅ {os.path.basename(file_path)}",
                                  fg='#3F6B4E')

        # Analiza rulează în fundal
        self.status_text.set("Analizez fișierul PDF...")
        self.progress_bar['value'] = 0

        thread = threading.Thread(target=self._analyze_pdf, args=(file_path,),
                                  daemon=True)
        thread.start()

    def _analyze_pdf(self, file_path):
        """Analizează PDF-ul într-un thread separat."""
        try:
            analyzer = PDFAnalyzer(file_path)
            analyzer.open()
            analyzer.analyze_all()
            summary = analyzer.get_summary()
            analyzer.close()

            size_mb = get_file_size_mb(file_path)
            info = (f"📊 Pagini: {summary['total_pages']}  |  Dimensiune: "
                    f"{size_mb} MB  |  Tip: "
                    f"{summary['type_label']}  |  Nativ: "
                    f"{summary['percent_native']}%  |  Scanat: "
                    f"{summary['percent_scanned']}%")

            self.root.after(0, lambda: self.pdf_info_text.set(info))
            self.root.after(0, lambda: self.status_text.set(
                "Analiză completă. Apăsați 'Convertește și Salvează'."))

        except Exception as e:
            self.root.after(0, lambda: self.status_text.set(f"Eroare la analiză: {str(e)}"))
            self.root.after(0, lambda: messagebox.showerror("Eroare", str(e)))

    def _start_conversion(self):
        """Începe procesul de conversie."""
        if self.is_processing:
            messagebox.showinfo("Info", "Conversia este deja în curs.")
            return

        pdf_path = self.pdf_path.get()
        if not pdf_path:
            messagebox.showwarning("Atenție", "Selectați mai întâi un fișier PDF.")
            return

        # Formatul ales
        format_key = self.output_format.get()
        ext = EXPORT_FORMATS.get(format_key, ".docx")

        # Calea de salvare propusă
        default_output = get_output_path(pdf_path, ext)
        default_name = os.path.basename(default_output)
        default_dir = os.path.dirname(default_output)

        if ext == ".docx":
            filetypes = [("Word Document", "*.docx"), ("Toate fișierele", "*.*")]
        else:
            filetypes = [("Word Document (vechi)", "*.doc"), ("Toate fișierele", "*.*")]

        output_path = filedialog.asksaveasfilename(
            title="Salvează ca...",
            initialdir=default_dir,
            initialfile=default_name,
            defaultextension=ext,
            filetypes=filetypes
        )

        if not output_path:
            return

        # Pornește conversia
        self.is_processing = True
        self.convert_btn.configure(state='disabled', bg='#A3A39E')
        self.convert_btn.unbind('<Enter>')
        self.convert_btn.unbind('<Leave>')
        self.progress_bar['value'] = 0
        self.status_text.set("Conversie în curs...")

        thread = threading.Thread(
            target=self._convert_pdf,
            args=(pdf_path, output_path, ext),
            daemon=True
        )
        thread.start()

    def _convert_pdf(self, pdf_path, output_path, ext):
        """Convertește PDF-ul într-un thread separat."""
        try:
            # Pasul 1: analiza
            self._update_status("Pasul 1/3: Analizez documentul...")
            self._update_progress(5)

            analyzer = PDFAnalyzer(pdf_path)
            analyzer.open()
            analyzer.analyze_all()
            summary = analyzer.get_summary()
            total_pages = summary['total_pages']
            page_types = summary['page_types']
            analyzer.close()

            self._update_progress(15)

            # Tipul documentului
            has_scanned = any(t in (PDFAnalyzer.TYPE_SCANNED, PDFAnalyzer.TYPE_MIXED)
                              for t in page_types)
            all_scanned = all(t == PDFAnalyzer.TYPE_SCANNED for t in page_types)

            if all_scanned:
                # PDF complet scanat: OCR
                self._convert_scanned_pdf(pdf_path, output_path, ext,
                                          total_pages, page_types)
            elif HAS_PDF2DOCX:
                # pdf2docx păstrează layout-ul și tabelele
                self._convert_with_pdf2docx(pdf_path, output_path, ext,
                                            total_pages, page_types, has_scanned)
            else:
                # Metoda proprie (fallback)
                self._convert_custom(pdf_path, output_path, ext,
                                     total_pages, page_types, has_scanned)

        except Exception as e:
            self._update_status(f"❌ Eroare la conversie: {str(e)}")
            self.root.after(0, lambda: messagebox.showerror(
                "Eroare la conversie",
                f"A apărut o eroare:\n\n{str(e)}"))

        finally:
            # Butonul revine în starea normală indiferent de rezultat
            self.is_processing = False
            self.root.after(0, lambda: self._restore_convert_btn())

    def _restore_convert_btn(self):
        """Restaurează butonul de conversie."""
        self.convert_btn.configure(state='normal', bg=self.BTN_PRIMARY)
        self.convert_btn.bind('<Enter>',
                              lambda e: self.convert_btn.configure(bg=self.BTN_HOVER))
        self.convert_btn.bind('<Leave>',
                              lambda e: self.convert_btn.configure(bg=self.BTN_PRIMARY))

    def _convert_with_pdf2docx(self, pdf_path, output_path, ext, total_pages, page_types, has_scanned):
        """
        Conversie cu pdf2docx – calitate superioară.
        Păstrează tabele, layout, fonturi, imagini, borduri.
        """
        # Pasul 2: conversia
        self._update_status("Pasul 2/3: Convertesc cu pdf2docx (layout + tabele)...")
        self._update_progress(20)

        # pdf2docx scrie doar .docx
        if ext == '.doc':
            # Convertim în .docx, apoi redenumim
            docx_output = output_path.replace('.doc', '.docx')
            if docx_output == output_path:
                docx_output = output_path + 'x'
        else:
            docx_output = output_path

        try:
            # Conversia propriu-zisă
            cv = PDF2DOCXConverter(pdf_path)
            cv.convert(docx_output, start=0, end=None)
            cv.close()

            # Curăță caracterele de control invalide
            self._sanitize_docx(docx_output)

            self._update_progress(85)

            # OCR pentru paginile scanate
            if has_scanned:
                self._update_status("Pasul 3/3: Adaug text OCR pentru paginile scanate...")
                self._add_ocr_to_docx(docx_output, pdf_path, page_types, total_pages)

            self._update_progress(95)

            # Pentru .doc mutăm fișierul la calea cerută
            if ext == '.doc' and docx_output != output_path:
                import shutil
                shutil.move(docx_output, output_path)
                result_path = output_path
            else:
                result_path = docx_output

            self._update_progress(100)
            self._update_status(
                f"✅ Conversie completă! Salvat: {os.path.basename(result_path)}")
            self.root.after(0, lambda: messagebox.showinfo(
                "Succes",
                f"Fișierul a fost salvat cu succes!\n\n{result_path}"))


        except Exception as e:
            # Dacă pdf2docx eșuează, trecem pe metoda proprie
            self._update_status(
                f"⚠️ pdf2docx a eșuat ({str(e)[:50]}...), folosesc metoda alternativă...")

            # Fallback
            self._convert_custom(pdf_path, output_path, ext,
                                 total_pages, page_types, has_scanned)

    def _add_ocr_to_docx(self, docx_path, pdf_path, page_types, total_pages):
        """
        Adaugă text OCR pentru paginile scanate dintr-un document deja convertit.
        Deschide .docx-ul generat de pdf2docx și adaugă text OCR pe paginile goale.
        """
        try:
            from docx import Document
            from docx.shared import Pt

            tesseract_path = find_tesseract()
            if not tesseract_path:
                self._update_status(
                    "⚠️ Tesseract lipsă — paginile scanate nu au fost procesate cu OCR.")
                # Oferă descărcarea automată
                self.root.after(0, lambda: self._offer_tesseract_download())
                return

            ocr_reader = OCRPDFReader(pdf_path)
            ocr_reader.open()

            doc = Document(docx_path)

            # Paginile scanate nu au text extras de pdf2docx,
            # deci adăugăm textul OCR la final, marcat pe pagini
            # (inserarea exactă la poziția paginii nu e posibilă aici).
            for i in range(total_pages):
                if page_types[i] in (PDFAnalyzer.TYPE_SCANNED, PDFAnalyzer.TYPE_MIXED):
                    text = ocr_reader.ocr_page(i)
                    if text and text.strip():
                        p = doc.add_paragraph()
                        p.paragraph_format.space_before = Pt(6)
                        run = p.add_run(f"[OCR - Pagina {i + 1}]")
                        run.bold = True
                        run.font.size = Pt(8)
                        run.font.color.rgb = None

                        for line in text.strip().split('\n'):
                            p = doc.add_paragraph(sanitize_text(line))
                            p.paragraph_format.space_after = Pt(0)
                            p.paragraph_format.space_before = Pt(0)

            ocr_reader.close()
            doc.save(docx_path)

        except Exception:
            pass

    def _sanitize_docx(self, docx_path):
        """
        Curăță caractere de control invalide din XML-ul unui fișier .docx.
        Necesar după pdf2docx care poate lăsa NULL bytes / control chars.
        """
        import re
        import zipfile
        import shutil
        import tempfile

        invalid_xml = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')

        try:
            tmp_path = docx_path + '.tmp'
            with zipfile.ZipFile(docx_path, 'r') as zin:
                with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)
                        # Doar fișierele XML se curăță
                        if item.filename.endswith('.xml') or item.filename.endswith('.rels'):
                            text = data.decode('utf-8', errors='replace')
                            cleaned = invalid_xml.sub('', text)
                            data = cleaned.encode('utf-8')
                        zout.writestr(item, data)

            shutil.move(tmp_path, docx_path)
        except Exception:
            # Curăță fișierul temporar dacă a rămas
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

    def _convert_scanned_pdf(self, pdf_path, output_path, ext, total_pages, page_types):
        """Conversie pentru PDF-uri complet scanate (OCR)."""
        # Pasul 2: OCR
        self._update_status("Pasul 2/3: Extrag textul cu OCR...")
        self._update_progress(20)

        tesseract_path = find_tesseract()
        if not tesseract_path:
            self._update_status(
                "⚠️ Tesseract nu este instalat. Nu se poate face OCR.")
            # Oferă descărcarea automată, apoi reia conversia
            self.root.after(0, lambda: self._offer_tesseract_download(
                pdf_path, output_path, ext, total_pages, page_types,
                retry_method='scanned'))

            return

        ocr_reader = OCRPDFReader(pdf_path)
        ocr_reader.open()

        pages_text = []
        for i in range(total_pages):
            progress = 20 + int((i / total_pages) * 60)
            self._update_progress(progress)
            self._update_status(
                f"Pasul 2/3: OCR pagina {i + 1}/{total_pages}...")

            text = ocr_reader.ocr_page(i)
            pages_text.append(text)

        ocr_reader.close()

        self._update_progress(80)
        self._update_status("Pasul 3/3: Creez documentul Word...")

        writer = DocWriter()

        # Dimensiunea paginii, după prima pagină din PDF
        try:
            import fitz
            pdf_doc = fitz.open(pdf_path)
            first_page = pdf_doc[0]
            page_rect = first_page.rect
            writer.set_page_size(page_rect.width, page_rect.height)
            pdf_doc.close()
        except Exception:
            pass

        for i in range(total_pages):
            self._update_progress(80 + int((i / total_pages) * 15))
            writer.add_page_text(pages_text[i], page_number=i)
            if i < total_pages - 1:
                writer.add_page_break()

        # Salvare
        self._update_status("Salvez fișierul...")
        if ext == '.doc':
            result_path = writer.save_doc(output_path)
        else:
            result_path = writer.save_docx(output_path)

        self._update_progress(100)
        self._update_status(
            f"✅ Conversie completă! Salvat: {os.path.basename(result_path)}")
        self.root.after(0, lambda: messagebox.showinfo(
            "Succes",
            f"Fișierul a fost salvat cu succes!\n\n{result_path}"))


    def _convert_custom(self, pdf_path, output_path, ext, total_pages, page_types, has_scanned):
        """
        Metoda custom de conversie (fallback).
        Folosește DocWriter + TableDetector.
        """
        # Pasul 2: extragerea textului
        # (OCR doar pentru paginile scanate, dacă Tesseract există)
        self._update_status("Pasul 2/4: Extrag textul...")

        native_reader = NativePDFReader(pdf_path)
        native_reader.open()

        ocr_reader = None
        if has_scanned:
            tesseract_path = find_tesseract()
            if not tesseract_path:
                self._update_status(
                    "⚠️ Tesseract nu este instalat. Paginile scanate vor avea text gol.")
                # Continuăm fără OCR

            else:
                ocr_reader = OCRPDFReader(pdf_path)
                ocr_reader.open()

        pages_text = []
        pages_dict = []

        for i in range(total_pages):
            page_type = page_types[i]
            progress = 15 + int((i / total_pages) * 35)
            self._update_progress(progress)
            self._update_status(
                f"Pasul 2/4: Extrag pagina {i + 1}/{total_pages}...")

            # Alegem sursa textului după tipul paginii
            if page_type == PDFAnalyzer.TYPE_SCANNED and ocr_reader:
                text = ocr_reader.ocr_page(i)
                pages_text.append(text)
                pages_dict.append(None)
            elif page_type == PDFAnalyzer.TYPE_MIXED and ocr_reader:
                native_text = native_reader.extract_page_text(i)
                ocr_text = ocr_reader.ocr_page(i)
                text = native_text if len(native_text) > len(ocr_text) else ocr_text
                pages_text.append(text)
                pages_dict.append(None)
            else:
                text = native_reader.extract_page_text(i)
                page_dict = native_reader.extract_page_dict(i)
                pages_text.append(text)
                pages_dict.append(page_dict)

        native_reader.close()
        if ocr_reader:
            ocr_reader.close()

        self._update_progress(50)

        # Pasul 3: detectarea tabelelor
        self._update_status("Pasul 3/4: Detectez tabelele...")

        table_detector = TableDetector(pdf_path)
        table_detector.open()
        pages_tables = []

        for i in range(total_pages):
            page_type = page_types[i]
            progress = 50 + int((i / total_pages) * 15)
            self._update_progress(progress)
            self._update_status(
                f"Pasul 3/4: Detectez tabele pe pagina {i + 1}/{total_pages}...")

            # Paginile scanate sau mixte folosesc detecția pe imagine
            is_scanned = page_type in (
                PDFAnalyzer.TYPE_SCANNED, PDFAnalyzer.TYPE_MIXED)

            try:
                detected = table_detector.detect_tables(i, is_scanned=is_scanned)
                pages_tables.append(detected)
            except Exception:
                pages_tables.append([])

        table_detector.close()

        self._update_progress(65)

        # Pasul 4: documentul Word
        self._update_status("Pasul 4/4: Creez documentul Word...")

        writer = DocWriter()

        try:
            import fitz
            pdf_doc = fitz.open(pdf_path)
            first_page = pdf_doc[0]
            page_rect = first_page.rect
            writer.set_page_size(page_rect.width, page_rect.height)
            page_width = page_rect.width
            pdf_doc.close()
        except Exception:
            page_width = 595

        for i in range(total_pages):
            self._update_progress(65 + int((i / total_pages) * 30))

            tables_on_page = pages_tables[i] if i < len(pages_tables) else []

            if tables_on_page:
                writer.add_page_with_tables(
                    pages_dict[i], tables_on_page, page_width=page_width
                )
            elif pages_dict[i]:
                writer.add_page_with_structure(pages_dict[i])
            else:
                writer.add_page_text(pages_text[i], page_number=i)

            if i < total_pages - 1:
                writer.add_page_break()

        # Salvare
        self._update_status("Salvez fișierul...")
        if ext == '.doc':
            result_path = writer.save_doc(output_path)
        else:
            result_path = writer.save_docx(output_path)

        self._update_progress(100)
        self._update_status(
            f"✅ Conversie completă! Salvat: {os.path.basename(result_path)}")
        self.root.after(0, lambda: messagebox.showinfo(
            "Succes",
            f"Fișierul a fost salvat cu succes!\n\n{result_path}"))

    # --- Actualizări din thread-uri ---
    def _update_status(self, text):
        """Actualizează statusul din thread-ul principal."""
        self.root.after(0, lambda: self.status_text.set(text))

    def _update_progress(self, value):
        """Actualizează bara de progres din thread-ul principal."""
        self.root.after(0, lambda: self.progress_bar.configure(value=value))

    def _show_tesseract_help(self):
        """Afișează informații Tesseract sau oferă descărcarea (click pe label)."""
        if find_tesseract():
            tess_path = find_tesseract()
            bundled = is_tesseract_bundled()
            messagebox.showinfo(
                "Tesseract OCR",
                f"✅ Tesseract OCR este instalat și funcțional.\nCale: "
                f"{tess_path}\nMod: "
                f"{'Integrat în aplicație' if bundled else 'Extern'}"
            )
            return
        self._offer_tesseract_download()

    def _offer_tesseract_download(self, pdf_path=None, output_path=None,
                                  ext=None, total_pages=None,
                                  page_types=None, retry_method=None):
        """
        Oferă utilizatorului opțiunea de a descărca automat Tesseract.
        Dacă parametrii de conversie sunt furnizați, reîncearcă conversia după instalare.
        """
        msg = (
            "Tesseract OCR nu este instalat pe acest computer.\n"
            "Este necesar pentru conversia PDF-urilor scanate.\n\n"
            "Doriți să fie descărcat și instalat automat?\n"
            "(~35 MB, durează 1-2 minute)\n\n"
            "Tesseract va fi instalat portabil, lângă aplicație,\n"
            "fără a modifica sistemul."
        )
        result = messagebox.askyesno(
            "Tesseract OCR lipsă — Instalare automată",
            msg,
            icon='question'
        )
        if result:
            self._start_tesseract_download(
                pdf_path, output_path, ext, total_pages, page_types, retry_method)


    def _start_tesseract_download(self, pdf_path=None, output_path=None,
                                  ext=None, total_pages=None,
                                  page_types=None, retry_method=None):
        """
        Pornește descărcarea Tesseract cu o fereastră de progres.
        După instalare, reîncearcă conversia dacă e cazul.
        """
        # Fereastra de progres
        dlg = tk.Toplevel(self.root)
        dlg.title("Instalare Tesseract OCR")
        dlg.geometry("450x200")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()

        # Centrează peste fereastra principală
        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 450) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 200) // 2
        dlg.geometry(f"+{x}+{y}")

        frame = tk.Frame(dlg, bg='#FFFFFF', padx=20, pady=20)
        frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(frame, text="📥 Instalare Tesseract OCR",
                 font=('Segoe UI', 12, 'bold'),
                 fg=self.TEXT_PRIMARY, bg='#FFFFFF').pack(pady=(0, 10))

        status_var = tk.StringVar(value="Se pregătește descărcarea...")
        status_label = tk.Label(frame, textvariable=status_var,
                                font=('Segoe UI', 9),
                                fg=self.TEXT_SECONDARY, bg='#FFFFFF',
                                wraplength=400)
        status_label.pack(pady=(0, 10))

        progress = ttk.Progressbar(frame, length=400, mode='determinate',
                                   maximum=100)
        progress.pack(pady=(0, 10))

        btn_frame = tk.Frame(frame, bg='#FFFFFF')
        btn_frame.pack()
        cancel_btn = tk.Button(btn_frame, text="Anulează", state='disabled',
                               command=dlg.destroy,
                               font=('Segoe UI', 9), padx=20)
        cancel_btn.pack()

        def update_progress(pct):
            dlg.after(0, lambda: progress.configure(value=pct))

        def update_status(msg):
            dlg.after(0, lambda: status_var.set(msg))

        def do_install():
            success, message = setup_portable_tesseract(
                progress_callback=update_progress,
                status_callback=update_status
            )
            dlg.after(0, lambda: _on_install_done(success, message))

        def _on_install_done(success, message):
            if success:
                status_var.set("✅ " + message)
                progress.configure(value=100)
                # Actualizează eticheta din bara de status
                self._refresh_tesseract_status()
                dlg.after(1500, dlg.destroy)
                # Reia conversia, dacă a fost întreruptă
                if retry_method == 'scanned' and pdf_path:
                    dlg.after(2000, lambda: self._retry_conversion(
                        pdf_path, output_path, ext, total_pages, page_types))

            else:
                status_var.set("❌ " + message)
                cancel_btn.configure(state='normal', text="Închide")
                messagebox.showerror(
                    "Eroare instalare",
                    f"Nu s-a putut instala Tesseract:\n\n{message}\n\nVerificați conexiunea la internet și reîncercați."
                )

        # Instalarea rulează în fundal, ca să nu blocheze interfața
        # (callback-urile ajung în fereastră prin dlg.after)
        thread = threading.Thread(target=do_install, daemon=True)
        thread.start()

    def _refresh_tesseract_status(self):
        """Actualizează label-ul Tesseract din bara de status."""
        if find_tesseract():
            self.tesseract_label.configure(
                text="✅ Tesseract OCR",
                fg=self.TEXT_MUTED
            )
        else:
            self.tesseract_label.configure(
                text="⚠️ Tesseract OCR lipsă (click pentru instalare)",
                fg='#B08A3E'
            )

    def _retry_conversion(self, pdf_path, output_path, ext, total_pages, page_types):
        """Reîncearcă conversia după instalarea Tesseract."""
        # Tesseract trebuie să fie acum disponibil
        if not find_tesseract():
            return
        result = messagebox.askyesno(
            "Tesseract instalat",
            "Tesseract OCR a fost instalat cu succes!\n\nDoriți să reluați conversia PDF-ului?"
        )

        if result:
            self.is_processing = True
            self.convert_btn.configure(state='disabled', bg='#A3A39E')
            self.progress_bar['value'] = 0
            thread = threading.Thread(
                target=self._convert_pdf,
                args=(pdf_path, output_path, ext),
                daemon=True
            )
            thread.start()

    def run(self):
        """Pornește bucla principală a aplicației."""
        self.root.mainloop()
