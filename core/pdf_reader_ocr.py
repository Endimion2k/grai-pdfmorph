"""
Modul pentru citirea PDF-urilor scanate folosind OCR (Tesseract).
Convertește paginile scanate în imagini și aplică OCR.
"""
import fitz
from PIL import Image
import pytesseract
import io

from utils.config import find_tesseract, get_ocr_languages


class OCRPDFReader:
    """Cititor OCR pentru PDF-uri scanate sau imagini transformate în PDF."""

    def __init__(self, pdf_path, language=None):
        self.pdf_path = pdf_path
        self.doc = None
        self.language = language or get_ocr_languages()
        self._setup_tesseract()

    def _setup_tesseract(self):
        """Configurează calea către Tesseract."""
        tesseract_path = find_tesseract()
        if tesseract_path:
            pytesseract.pytesseract.tesseract_cmd = tesseract_path

    def is_tesseract_available(self):
        """Verifică dacă Tesseract este instalat și funcțional."""
        try:
            version = pytesseract.get_tesseract_version()
            return True, str(version)
        except Exception as e:
            return False, str(e)

    def open(self):
        """Deschide documentul PDF."""
        self.doc = fitz.open(self.pdf_path)
        return len(self.doc)

    def close(self):
        """Închide documentul."""
        if self.doc:
            self.doc.close()
            self.doc = None

    def page_to_image(self, page_number, dpi=300):
        """
        Convertește o pagină PDF într-o imagine PIL.

        Args:
            page_number: Numărul paginii (0-indexed)
            dpi: Rezoluția imaginii (default 300 DPI pentru OCR bun)
            
        Returns:
            Obiect PIL.Image
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        # PDF-ul are 72 DPI nativ; zoom-ul aduce pagina la rezoluția cerută
        zoom = dpi / 72
        matrix = fitz.Matrix(zoom, zoom)
        pixmap = page.get_pixmap(matrix=matrix)

        # Pixmap -> PNG în memorie -> imagine PIL
        img_data = pixmap.tobytes("png")
        image = Image.open(io.BytesIO(img_data))
        return image

    def ocr_page(self, page_number, dpi=300):
        """
        Aplică OCR pe o pagină și returnează textul recunoscut.

        Args:
            page_number: Numărul paginii (0-indexed)
            dpi: Rezoluția pentru OCR
            
        Returns:
            Textul recunoscut
        """
        image = self.page_to_image(page_number, dpi)
        text = pytesseract.image_to_string(image, lang=self.language)
        return text

    def ocr_all_pages(self, progress_callback=None, dpi=300):
        """
        Aplică OCR pe toate paginile.

        Args:
            progress_callback: Funcție callback(page_num, total_pages)
            dpi: Rezoluția pentru OCR
            
        Returns:
            Lista de texte recunoscute, câte un element per pagină
        """
        if not self.doc:
            self.open()

        total = len(self.doc)
        pages_text = []

        for i in range(total):
            text = self.ocr_page(i, dpi)
            pages_text.append(text)
            if progress_callback:
                progress_callback(i + 1, total)

        return pages_text

    def get_available_languages(self):
        """Returnează limbile OCR disponibile."""
        try:
            langs = pytesseract.get_languages()
            return langs
        except Exception:
            return []
