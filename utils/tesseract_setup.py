"""
Modul pentru descărcarea și instalarea portabilă a Tesseract OCR.
Descarcă installerul oficial de la UB-Mannheim și îl instalează
în directorul aplicației, fără a necesita drepturi de administrator.
"""
import os
import sys
import subprocess
import urllib.request
import tempfile
import threading
import time

from utils.config import get_base_path, get_data_path

# Versiunea și sursa installerului
TESSERACT_VERSION = "5.5.0"
TESSERACT_INSTALLER_FILENAME = f"tesseract-ocr-w64-setup-{TESSERACT_VERSION}.20241111.exe"
TESSERACT_INSTALLER_URL = (
    "https://github.com/tesseract-ocr/tesseract/releases/download/"
    f"{TESSERACT_VERSION}/{TESSERACT_INSTALLER_FILENAME}"
)

# Modelele de limbă „fast” (mai mici)
TESSDATA_FAST_URL = "https://github.com/tesseract-ocr/tessdata_fast/raw/main"

EXTRA_LANGUAGES = {
    "ron": "Română",
}

# Mărimea aproximativă a installerului, dacă serverul nu trimite Content-Length
INSTALLER_SIZE_MB = 35


def get_portable_dir():
    """Returnează calea către directorul Tesseract (bundled sau portabil)."""
    # Întâi varianta inclusă în pachet
    bundled = os.path.join(get_data_path(), "tesseract")
    if os.path.isdir(bundled) and os.path.isfile(os.path.join(bundled, "tesseract.exe")):
        return bundled
    # Altfel, directorul portabil de lângă aplicație
    return os.path.join(get_base_path(), "tesseract")


def get_portable_exe():
    """Returnează calea către executabilul Tesseract portabil."""
    return os.path.join(get_portable_dir(), "tesseract.exe")


def is_portable_installed():
    """Verifică dacă Tesseract portabil este instalat."""
    exe = get_portable_exe()
    if not os.path.isfile(exe):
        return False

    tessdata = os.path.join(get_portable_dir(), "tessdata")
    eng = os.path.join(tessdata, "eng.traineddata")
    return os.path.isdir(tessdata) and os.path.isfile(eng)


def download_file(url, dest_path, progress_callback=None):
    """
    Descarcă un fișier cu raportare de progres.

    Args:
        url: URL-ul de descărcat
        dest_path: Calea unde se salvează fișierul
        progress_callback: funcție(downloaded_mb, total_mb, percent)
    """
    try:
        req = urllib.request.Request(url, headers={
            "User-Agent": "grAI-PDFMorph/2.2"
        })
        response = urllib.request.urlopen(req, timeout=60)

        total_size = int(response.headers.get("Content-Length", 0))
        total_mb = total_size / (1024 * 1024) if total_size else INSTALLER_SIZE_MB

        downloaded = 0
        block_size = 65536

        with open(dest_path, "wb") as f:
            while True:
                chunk = response.read(block_size)
                if not chunk:
                    break
                f.write(chunk)
                downloaded += len(chunk)
                if progress_callback and total_size:
                    dl_mb = downloaded / (1024 * 1024)
                    pct = min(int(downloaded * 100 / total_size), 100)
                    progress_callback(dl_mb, total_mb, pct)

        return True, dest_path
    except Exception as e:
        return False, str(e)


def run_silent_install(installer_path, target_dir, progress_callback=None):
    """
    Rulează installerul Tesseract în mod silențios.
    Instalează în target_dir fără a necesita drepturi de admin.

    Args:
        installer_path: Calea către installer (.exe)
        target_dir: Directorul de instalare
        progress_callback: funcție(mesaj)
    """
    try:
        # Directorul țintă trebuie să existe
        os.makedirs(target_dir, exist_ok=True)

        if progress_callback:
            progress_callback("Se instalează Tesseract OCR...")

        # Installer NSIS: /S = silențios, /D = directorul de instalare
        # (/D trebuie să fie ultimul argument)
        cmd = [installer_path, "/S", f"/D={target_dir}"]

        result = subprocess.run(
            cmd,
            capture_output=True,
            timeout=300,
            creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
        )

        # Verifică dacă instalarea a reușit
        if os.path.isfile(os.path.join(target_dir, "tesseract.exe")):
            return True, "Instalare reușită"
        else:
            return False, f"Instalarea nu a creat tesseract.exe (cod: {result.returncode})"

    except subprocess.TimeoutExpired:
        return False, "Instalarea a expirat (timeout 5 minute)"
    except Exception as e:
        return False, str(e)


def download_language(lang_code, target_dir, progress_callback=None):
    """
    Descarcă un fișier de limbă suplimentar pentru Tesseract.

    Args:
        lang_code: Codul limbii (ex: 'ron')
        target_dir: Directorul Tesseract
        progress_callback: funcție(mesaj)
    """
    tessdata_dir = os.path.join(target_dir, "tessdata")
    os.makedirs(tessdata_dir, exist_ok=True)

    dest_file = os.path.join(tessdata_dir, f"{lang_code}.traineddata")
    if os.path.isfile(dest_file):
        return True, "Limba este deja instalată"

    url = f"{TESSDATA_FAST_URL}/{lang_code}.traineddata"

    if progress_callback:
        progress_callback(f"Se descarcă limba: {lang_code}...")

    try:
        req = urllib.request.Request(url, headers={
            "User-Agent": "grAI-PDFMorph/2.2"
        })
        response = urllib.request.urlopen(req, timeout=60)
        data = response.read()

        with open(dest_file, "wb") as f:
            f.write(data)

        return True, f"Limba {lang_code} instalată"
    except Exception as e:
        return False, str(e)


def setup_portable_tesseract(progress_callback=None, status_callback=None):
    """
    Proces complet de instalare Tesseract portabil:
    1. Descarcă installerul
    2. Instalează silențios
    3. Descarcă limbi suplimentare (română)
    4. Curăță fișierele temporare

    Args:
        progress_callback: funcție(percent) — progres total 0-100
        status_callback: funcție(mesaj) — mesaje de status

    Returns:
        (success: bool, message: str)
    """
    target_dir = get_portable_dir()

    # Deja instalat: completează doar limbile lipsă
    if is_portable_installed():
        if status_callback:
            status_callback("Tesseract este deja instalat. Verific limbile...")
        _download_extra_languages(target_dir, status_callback)
        if progress_callback:
            progress_callback(100)
        return True, "Tesseract este deja instalat și configurat."

    # Pasul 1: descarcă installerul
    if status_callback:
        status_callback("Se descarcă Tesseract OCR (~35 MB)...")

    temp_dir = tempfile.mkdtemp(prefix="tesseract_setup_")
    installer_path = os.path.join(temp_dir, TESSERACT_INSTALLER_FILENAME)

    def download_progress(dl_mb, total_mb, pct):
        if progress_callback:
            # Descărcarea ocupă 0-60% din progresul total
            progress_callback(int(pct * 0.6))
        if status_callback:
            status_callback(
                f"Se descarcă Tesseract: {dl_mb:.1f} MB / {total_mb:.1f} MB ({pct}%)"
            )

    success, result = download_file(
        TESSERACT_INSTALLER_URL, installer_path, download_progress
    )

    if not success:
        _cleanup(temp_dir)
        return False, f"Eroare la descărcare: {result}"

    # Pasul 2: instalare silențioasă
    if progress_callback:
        progress_callback(60)
    if status_callback:
        status_callback("Se instalează Tesseract OCR (poate dura 1-2 minute)...")

    success, result = run_silent_install(
        installer_path, target_dir,
        progress_callback=status_callback
    )

    if not success:
        _cleanup(temp_dir)
        return False, f"Eroare la instalare: {result}"

    if progress_callback:
        progress_callback(85)

    # Pasul 3: limbi suplimentare
    if status_callback:
        status_callback("Se descarcă limbile suplimentare (Română)...")

    _download_extra_languages(target_dir, status_callback)

    if progress_callback:
        progress_callback(95)

    # Pasul 4: curățenie
    _cleanup(temp_dir)

    # Uninstallerul nu e necesar pentru varianta portabilă
    uninstaller = os.path.join(target_dir, "unins000.exe")
    if os.path.isfile(uninstaller):
        try:
            os.remove(uninstaller)
            dat = os.path.join(target_dir, "unins000.dat")
            if os.path.isfile(dat):
                os.remove(dat)
        except Exception:
            pass

    if progress_callback:
        progress_callback(100)

    if is_portable_installed():
        return True, "Tesseract OCR a fost instalat cu succes!"
    else:
        return False, "Instalarea pare să fi eșuat. Verificați conexiunea la internet."


def _download_extra_languages(target_dir, status_callback=None):
    """Descarcă limbile suplimentare."""
    for lang_code, lang_name in EXTRA_LANGUAGES.items():
        if status_callback:
            status_callback(f"Se descarcă limba: {lang_name}...")
        success, msg = download_language(lang_code, target_dir, status_callback)
        if not success and status_callback:
            status_callback(f"⚠️ Nu s-a putut descărca limba {lang_name}: {msg}")


def _cleanup(temp_dir):
    """Curăță directorul temporar."""
    try:
        import shutil
        shutil.rmtree(temp_dir, ignore_errors=True)
    except Exception:
        pass
