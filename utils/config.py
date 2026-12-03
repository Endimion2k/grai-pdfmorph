"""
Configurări globale pentru aplicația gr.AI PDF Morph.
"""
import os
import sys


def get_base_path():
    """Returnează calea de bază (lângă executabil), funcționează și în EXE PyInstaller."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_data_path():
    """Returnează calea către datele bundled (sys._MEIPASS pentru onefile PyInstaller)."""
    if getattr(sys, 'frozen', False):
        # PyInstaller onefile despachetează datele în sys._MEIPASS
        return getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


# Căi
BASE_PATH = get_base_path()
DATA_PATH = get_data_path()
ASSETS_PATH = os.path.join(DATA_PATH, "assets")


# Tesseract integrat în EXE (bundled)
TESSERACT_BUNDLED_DIR = os.path.join(DATA_PATH, "tesseract")
TESSERACT_BUNDLED_EXE = os.path.join(TESSERACT_BUNDLED_DIR, "tesseract.exe")

# Tesseract portabil, lângă executabil
TESSERACT_PORTABLE_DIR = os.path.join(BASE_PATH, "tesseract")
TESSERACT_PORTABLE_EXE = os.path.join(TESSERACT_PORTABLE_DIR, "tesseract.exe")

# Ordinea de căutare a executabilului Tesseract
TESSERACT_DEFAULT_PATHS = [
    TESSERACT_BUNDLED_EXE,
    TESSERACT_PORTABLE_EXE,
    os.path.join(BASE_PATH, "Tesseract-OCR", "tesseract.exe"),
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    os.path.join(os.environ.get("LOCALAPPDATA", ""), "Tesseract-OCR", "tesseract.exe"),
    os.path.join(os.environ.get("APPDATA", ""), "Tesseract-OCR", "tesseract.exe"),
]

# Pagina de descărcare a Tesseract pentru Windows
TESSERACT_DOWNLOAD_URL = "https://github.com/UB-Mannheim/tesseract/wiki"

# Limba OCR implicită (suprascrisă de get_ocr_languages)
OCR_LANGUAGES = "eng"

# Formate de export
EXPORT_FORMATS = {
    "DOCX (.docx)": ".docx",
    "DOC (.doc)": ".doc",
}

# Versiune
APP_VERSION = "2.2"

# Fereastră
APP_TITLE = f"gr.AI PDF Morph V{APP_VERSION}"
APP_MIN_WIDTH = 700
APP_MIN_HEIGHT = 500
APP_ICON = os.path.join(ASSETS_PATH, "icon.ico")


# Sub acest număr de caractere pe pagină, pagina e tratată ca scanată (OCR)
NATIVE_TEXT_THRESHOLD = 10


def find_tesseract():
    """Caută executabilul Tesseract (bundled, portabil sau pe sistem)."""
    # Variabila de mediu are prioritate
    env_path = os.environ.get("TESSERACT_PATH")
    if env_path and os.path.isfile(env_path):
        return env_path

    # Căile cunoscute
    for path in TESSERACT_DEFAULT_PATHS:
        if os.path.isfile(path):
            return path

    # PATH-ul sistemului
    import shutil
    tesseract_in_path = shutil.which("tesseract")
    if tesseract_in_path:
        return tesseract_in_path

    return None


def is_tesseract_bundled():
    """Verifică dacă Tesseract este integrat (bundled) în aplicație."""
    return os.path.isfile(TESSERACT_BUNDLED_EXE)


def get_ocr_languages():
    """Detectează automat limbile OCR disponibile și returnează string-ul optim."""
    tesseract = find_tesseract()
    if not tesseract:
        return OCR_LANGUAGES

    try:
        import subprocess
        result = subprocess.run(
            [tesseract, "--list-langs"],
            capture_output=True, text=True, timeout=10
        )
        output = result.stdout + result.stderr
        available = []
        for line in output.strip().split("\n"):
            line = line.strip()
            if line and not line.startswith("List of") and line not in ("osd",):
                available.append(line)

        # Preferă română + engleză
        langs = []
        if "ron" in available:
            langs.append("ron")
        if "eng" in available:
            langs.append("eng")
        if not langs:
            langs = available[:2] if available else ["eng"]

        return "+".join(langs)
    except Exception:
        return OCR_LANGUAGES
