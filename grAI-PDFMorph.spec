# -*- mode: python ; coding: utf-8 -*-
"""Spec PyInstaller pentru gr.AI PDF Morph."""

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

datas = [('tesseract', 'tesseract')]
datas += collect_data_files('tkinterdnd2')
datas += collect_data_files('pdf2docx')

# modele si fisiere auxiliare pentru motoarele optionale
for _pkg in ('rapidocr', 'pymupdf4llm', 'onnxruntime'):
    try:
        datas += collect_data_files(_pkg, include_py_files=False)
    except Exception:
        pass

# pymupdf-layout se instaleaza ca subpachet 'pymupdf.layout' si isi tine
# modelele ONNX + fisierele .yaml in 'resources' â€” collect_data_files pe numele
# distributiei nu le gaseste, asa ca le luam explicit.
import os as _os
try:
    import pymupdf as _pymupdf
    _layout_dir = _os.path.join(_os.path.dirname(_pymupdf.__file__), 'layout')
    if _os.path.isdir(_layout_dir):
        for _root, _dirs, _files in _os.walk(_layout_dir):
            for _name in _files:
                if _name.endswith('.py') or _name.endswith('.pyc'):
                    continue
                _full = _os.path.join(_root, _name)
                _rel = _os.path.relpath(_root, _os.path.dirname(_pymupdf.__file__))
                datas.append((_full, _os.path.join('pymupdf', _rel)))
except Exception:
    pass

hiddenimports = [
    'tkinterdnd2',
    'openpyxl',
    'openpyxl.styles',
    'openpyxl.utils',
    'xlwt',
    'xlsxwriter',
    'pytesseract',
    'fitz',
    'docx',
    'pdf2docx',
    'PIL.ImageTk',
    'PIL._tkinter_finder',
    'cv2',
    'numpy',
    'pymupdf4llm',
    'pymupdf.layout',
    'rapidocr',
    'onnxruntime',
    # module ale aplicaÈ›iei importate dinamic / prin .pyc
    'core.doc_writer',
    'core.grid_table_extractor',
    'core.native_table_extractor',
    'core.pdf_analyzer',
    'core.pdf_reader_native',
    'core.pdf_reader_ocr',
    'core.pdf_editor',
    'core.sheet_writer',
    'core.table_detector',
    'core.table_detector_patch',
    'gui.app_window',
    'gui.app_window_excel',
    'gui.page_preview',
    'utils.config',
    'utils.file_utils',
    'utils.tesseract_setup',
]
hiddenimports += collect_submodules('img2table')
for _pkg in ('rapidocr', 'pymupdf.layout'):
    try:
        hiddenimports += collect_submodules(_pkg)
    except Exception:
        pass

a = Analysis(
    ['main.py'],
    pathex=['.'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['torch', 'transformers', 'matplotlib', 'scipy', 'pytest'],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='grAI-PDFMorph_V2.2',
    icon='assets/grai-pdfmorph.ico',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    contents_directory='_internal',
)

