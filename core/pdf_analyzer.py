"""
Modul pentru analiza PDF-urilor.
Detectează dacă un PDF este nativ (cu text selectabil) sau scanat (imagini).
"""
import fitz

from utils.config import NATIVE_TEXT_THRESHOLD


class PDFAnalyzer:
    """Analizează un PDF și determină tipul fiecărei pagini."""

    # Tipurile posibile de pagină
    TYPE_NATIVE = "native"
    TYPE_SCANNED = "scanned"
    TYPE_MIXED = "mixed"

    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.doc = None
        self.page_types = []
        self.total_pages = 0

    def open(self):
        """Deschide documentul PDF."""
        self.doc = fitz.open(self.pdf_path)
        self.total_pages = len(self.doc)
        return self.total_pages

    def close(self):
        """Închide documentul PDF."""
        if self.doc:
            self.doc.close()
            self.doc = None

    def analyze_page(self, page_number):
        """
        Analizează o pagină și returnează tipul ei.

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Tipul paginii: TYPE_NATIVE, TYPE_SCANNED, sau TYPE_MIXED
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis. Apelați open() mai întâi.")

        page = self.doc[page_number]
        text = page.get_text("text").strip()
        images = page.get_images(full=True)

        has_text = len(text) > NATIVE_TEXT_THRESHOLD
        has_images = len(images) > 0

        if has_text and not has_images:
            return self.TYPE_NATIVE
        elif has_text and has_images:
            # Text și imagini: dacă textul e consistent, pagina e nativă
            # (imaginile sunt doar ilustrații)
            if len(text) > 100:
                return self.TYPE_NATIVE
            return self.TYPE_MIXED
        elif not has_text and has_images:
            return self.TYPE_SCANNED

        # Fără text și fără imagini: pagină goală, tratată ca nativă (fără OCR)
        return self.TYPE_NATIVE

    def analyze_all(self, progress_callback=None):
        """
        Analizează toate paginile documentului.

        Args:
            progress_callback: Funcție opțională callback(page_num, total_pages, page_type)
            
        Returns:
            Lista cu tipul fiecărei pagini
        """
        if not self.doc:
            self.open()

        self.page_types = []
        for i in range(self.total_pages):
            page_type = self.analyze_page(i)
            self.page_types.append(page_type)
            if progress_callback:
                progress_callback(i + 1, self.total_pages, page_type)

        return self.page_types

    def get_document_type(self):
        """
        Returnează tipul general al documentului.

        Returns:
            Tuple (tip_general, procent_native, procent_scanat)
        """
        if not self.page_types:
            self.analyze_all()

        native_count = sum(1 for t in self.page_types if t == self.TYPE_NATIVE)
        scanned_count = sum(1 for t in self.page_types
                            if t in (self.TYPE_SCANNED, self.TYPE_MIXED))

        total = len(self.page_types) or 1
        pct_native = round(native_count / total * 100, 1)
        pct_scanned = round(scanned_count / total * 100, 1)

        if scanned_count == 0:
            doc_type = self.TYPE_NATIVE
        elif native_count == 0:
            doc_type = self.TYPE_SCANNED
        else:
            doc_type = self.TYPE_MIXED

        return doc_type, pct_native, pct_scanned

    def get_summary(self):
        """Returnează un sumar al analizei."""
        doc_type, pct_native, pct_scanned = self.get_document_type()
        type_labels = {
            self.TYPE_NATIVE: "PDF Nativ (text selectabil)",
            self.TYPE_SCANNED: "PDF Scanat (necesită OCR)",
            self.TYPE_MIXED: "PDF Mixt (nativ + scanat)",
        }
        return {
            "total_pages": self.total_pages,
            "type": doc_type,
            "type_label": type_labels.get(doc_type, "Necunoscut"),
            "percent_native": pct_native,
            "percent_scanned": pct_scanned,
            "page_types": self.page_types,
        }
