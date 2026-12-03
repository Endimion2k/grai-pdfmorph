"""
Modul pentru citirea PDF-urilor native (cu text selectabil).
Folosește PyMuPDF (fitz) pentru extragere text cu layout.
"""
import fitz


class NativePDFReader:
    """Cititor pentru PDF-uri native (text selectabil)."""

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

    def extract_page_text(self, page_number):
        """
        Extrage textul de pe o pagină.

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Textul paginii ca string
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        return page.get_text("text")

    def extract_page_blocks(self, page_number):
        """
        Extrage blocurile de text de pe o pagină (cu informații de layout).

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Lista de blocuri: [(x0, y0, x1, y1, text, block_no, block_type)]
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        blocks = page.get_text("blocks")
        # block_type 0 = text, 1 = imagine
        text_blocks = [b for b in blocks if b[6] == 0]
        return text_blocks

    def extract_page_dict(self, page_number):
        """
        Extrage structura detaliată a paginii (blocuri, linii, span-uri cu font info).

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Dict cu structura paginii
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        return page.get_text("dict")

    def extract_page_images(self, page_number):
        """
        Extrage imaginile de pe o pagină.

        Args:
            page_number: Numărul paginii (0-indexed)
            
        Returns:
            Lista de imagini ca bytes
        """
        if not self.doc:
            raise RuntimeError("Documentul nu este deschis.")

        page = self.doc[page_number]
        images = []
        image_list = page.get_images(full=True)

        for img_info in image_list:
            xref = img_info[0]
            try:
                base_image = self.doc.extract_image(xref)
                if base_image:
                    images.append({
                        "data": base_image["image"],
                        "ext": base_image["ext"],
                        "width": base_image["width"],
                        "height": base_image["height"],
                    })
            except Exception:
                continue

        return images

    def extract_all_text(self, progress_callback=None):
        """
        Extrage tot textul din document.

        Args:
            progress_callback: Funcție opțională callback(page_num, total_pages)
            
        Returns:
            Lista de texte, câte un element per pagină
        """
        if not self.doc:
            self.open()

        total = len(self.doc)
        pages_text = []

        for i in range(total):
            text = self.extract_page_text(i)
            pages_text.append(text)
            if progress_callback:
                progress_callback(i + 1, total)

        return pages_text
