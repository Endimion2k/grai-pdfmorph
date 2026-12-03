"""
Aplică modificările făcute în ecranul de previzualizare (rotire / ștergere pagini)
și produce un PDF temporar care este apoi trimis mai departe la conversie.
"""
import os
import tempfile

import fitz


def has_edits(rotations, excluded):
    """Verifică dacă există modificări de aplicat."""
    if excluded:
        return True
    return any(angle % 360 for angle in (rotations or {}).values())


def page_count(pdf_path):
    """Numărul de pagini al unui PDF."""
    doc = fitz.open(pdf_path)
    try:
        return doc.page_count
    finally:
        doc.close()


def build_edited_pdf(pdf_path, rotations=None, excluded=None, output_path=None):
    """
    Creează un PDF nou cu paginile rotite și fără paginile excluse.

    Args:
        pdf_path: PDF-ul sursă
        rotations: dict {index_pagina: unghi_relativ} (0/90/180/270)
        excluded: set cu indicii paginilor de eliminat
        output_path: unde se salvează; implicit un fișier temporar

    Returns:
        Calea către PDF-ul rezultat.

    Raises:
        ValueError: dacă toate paginile au fost excluse.
    """
    rotations = rotations or {}
    excluded = set(excluded or ())

    if output_path is None:
        fd, output_path = tempfile.mkstemp(prefix='documorph_edit_', suffix='.pdf')
        os.close(fd)

    doc = fitz.open(pdf_path)
    try:
        keep = [i for i in range(doc.page_count) if i not in excluded]
        if not keep:
            raise ValueError('Toate paginile au fost excluse din conversie.')

        # select() păstrează paginile în ordinea dată și le renumerotează 0..n-1
        doc.select(keep)

        for new_index, original_index in enumerate(keep):
            delta = rotations.get(original_index, 0) % 360
            if delta:
                page = doc[new_index]
                page.set_rotation((page.rotation + delta) % 360)

        doc.save(output_path, garbage=3, deflate=True)
    finally:
        doc.close()

    return output_path


def cleanup(path):
    """Șterge un PDF temporar, ignorând erorile."""
    if not path:
        return
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass
