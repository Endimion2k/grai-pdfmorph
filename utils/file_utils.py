"""
Utilități pentru operații cu fișiere.
"""

import os
import re


def sanitize_text(text):
    """
    Curăță textul de caractere de control invalide pentru XML/DOCX.
    Păstrează tab, newline, carriage return. Elimină NULL bytes 
    și alte caractere de control interzise în XML 1.0.
    """
    if not text:
        return text
    # Elimină NULL bytes
    text = text.replace('\x00', '')
    # Elimină caracterele de control interzise în XML 1.0 (păstrează \t, \n, \r)
    text = re.sub(r'[\x01-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)
    return text


def validate_pdf(file_path):
    """Verifică dacă fișierul este un PDF valid."""
    if not file_path:
        return False, "Nu a fost selectat niciun fișier."

    if not os.path.isfile(file_path):
        return False, f"Fișierul nu există: {file_path}"

    if not file_path.lower().endswith(".pdf"):
        return False, "Fișierul selectat nu este un PDF."

    # Verifică header-ul PDF
    try:
        with open(file_path, "rb") as f:
            header = f.read(5)
            if header != b"%PDF-":
                return False, "Fișierul nu pare a fi un PDF valid (header incorect)."
    except Exception as e:
        return False, f"Eroare la citirea fișierului: {str(e)}"

    return True, "OK"


def get_file_size_mb(file_path):
    """Returnează dimensiunea fișierului în MB."""
    try:
        size = os.path.getsize(file_path)
        return round(size / (1024 * 1024), 2)
    except Exception:
        return 0


def get_output_path(input_path, output_format=".docx"):
    """Generează calea de output sugerată pe baza fișierului input."""
    base = os.path.splitext(input_path)[0]
    return base + output_format


def ensure_unique_filename(file_path):
    """Dacă fișierul există deja, adaugă un număr la nume."""
    if not os.path.exists(file_path):
        return file_path

    base, ext = os.path.splitext(file_path)
    counter = 1
    while os.path.exists(f"{base}_{counter}{ext}"):
        counter += 1
    return f"{base}_{counter}{ext}"
