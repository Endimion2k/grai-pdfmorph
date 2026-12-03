"""
Extragerea tabelelor din pagini scanate, pe baza grilei de linii.

Metoda:
  1. pagina este randată la 300 dpi (respectând rotirea aplicată);
  2. se detectează liniile orizontale și verticale prin operații morfologice;
  3. se corectează înclinarea scanului (deskew) din unghiul liniilor orizontale;
  4. liniile sunt șterse din imagine — altfel OCR-ul le citește drept caractere
     ("|", "T", "7") și rezultatul devine inutilizabil;
  5. OCR o singură dată pe toată pagina, cu poziția fiecărui cuvânt;
  6. fiecare cuvânt este atribuit celulei în care îi cade centrul;
  7. celulele rămase goale, dar cu text scris vertical, sunt recitite rotit.

Funcționează pe tabele cu borduri (situații, centralizatoare, tabele CFR),
adică exact acolo unde img2table eșuează la rezoluție mare.
"""
import re

import cv2
import fitz
import numpy as np

from utils.config import find_tesseract, get_ocr_languages

ALNUM = re.compile('[A-Za-z0-9ĂăÂâÎî'
                   'ȘșȚțŞşŢţ]')

# Simboluri care poartă informație și apar singure într-o celulă
# („Detensionare + suduri AT", coloane marcate cu „-" sau „x").
MEANINGFUL_SYMBOLS = frozenset('+&%x×')


def _is_content(text):
    """Un token e păstrat dacă are litere/cifre sau e un simbol cu sens."""
    if ALNUM.search(text):
        return True
    return len(text) <= 2 and any(ch in MEANINGFUL_SYMBOLS for ch in text)

DEFAULT_DPI = 300
MIN_SEPARATORS = 3          # minim linii pe fiecare axă ca să considerăm că e tabel
LINE_DIVISOR = 30           # lungimea minimă a unei linii = dimensiune / divizor
MIN_CONFIDENCE = 35

# Cât din lățimea/înălțimea tabelului trebuie să acopere o linie ca să fie
# considerată separator. Pragul pentru coloane este mai mic: liniile verticale
# ale coloanelor înguste se opresc adesea sub antetul cu celule unite, deci
# acoperă 40-45% din înălțime. Cu 0.5 se pierdeau primele 5 coloane ale
# situațiilor CFR.
ROW_COVERAGE = 0.5
COL_COVERAGE = 0.4

# Praguri pentru a deosebi un tabel real de un simplu chenar în jurul unui text.
# Un tabel are multe celule scurte; o scrisoare încadrată are puține celule,
# fiecare cu paragrafe lungi.
MIN_FILL_RATIO = 0.15
MAX_P90_CELL_LENGTH = 35

# Sub această înălțime a petei de cerneală avem o cifră izolată, nu un antet
# scris vertical (px la 300 dpi).
MIN_VERTICAL_INK_HEIGHT = 60

# Scor peste care considerăm citirea unei celule rotite drept sigură.
GOOD_ROTATION_SCORE = 600


def looks_like_table(rows_data):
    """
    Verifică dacă grila găsită chiar conține un tabel, nu un text încadrat.

    Un tabel de date are celule scurte și uniforme; o scrisoare cu chenar are
    paragrafe lungi. Măsurat pe documente reale: percentila 90 a lungimii
    celulelor este 14-22 pentru tabele și 57 pentru text încadrat.
    """
    if not rows_data:
        return False
    n_rows = len(rows_data)
    n_cols = max(len(r) for r in rows_data)
    if n_rows < 3 or n_cols < 3:
        return False

    lengths = sorted(len(c) for row in rows_data for c in row if c)
    if not lengths:
        return False

    fill_ratio = len(lengths) / float(n_rows * n_cols)
    p90 = lengths[min(int(len(lengths) * 0.9), len(lengths) - 1)]
    return fill_ratio >= MIN_FILL_RATIO and p90 <= MAX_P90_CELL_LENGTH


# ----------------------------------------------------------------------
# Detectarea grilei
# ----------------------------------------------------------------------
def _binarize(gray):
    return cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                                 cv2.THRESH_BINARY_INV, 15, -2)


def _line_masks(binary, divisor=LINE_DIVISOR):
    """Măști separate pentru liniile orizontale și verticale."""
    height, width = binary.shape
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(width // divisor, 10), 1))
    horizontal = cv2.dilate(cv2.erode(binary, hk), hk)
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(height // divisor, 10)))
    vertical = cv2.dilate(cv2.erode(binary, vk), vk)
    return horizontal, vertical


def _estimate_skew(horizontal):
    """Unghiul median al liniilor orizontale lungi (grade)."""
    contours, _ = cv2.findContours(horizontal, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    angles = []
    for contour in contours:
        _x, _y, w, _h = cv2.boundingRect(contour)
        if w < horizontal.shape[1] * 0.25:
            continue
        (_center, (rw, rh), angle) = cv2.minAreaRect(contour)
        if rw < rh:
            angle += 90
        if -10 < angle < 10:
            angles.append(angle)
    return float(np.median(angles)) if angles else 0.0


def _rotate(image, angle, border=255):
    if abs(angle) < 0.05:
        return image
    height, width = image.shape[:2]
    matrix = cv2.getRotationMatrix2D((width / 2, height / 2), angle, 1.0)
    return cv2.warpAffine(image, matrix, (width, height), flags=cv2.INTER_CUBIC,
                          borderMode=cv2.BORDER_CONSTANT, borderValue=border)


def _cluster(values, tolerance):
    """Grupează poziții apropiate (o linie groasă dă mai mulți pixeli)."""
    if len(values) == 0:
        return []
    values = sorted(int(v) for v in values)
    groups = [[values[0]]]
    for value in values[1:]:
        if value - groups[-1][-1] <= tolerance:
            groups[-1].append(value)
        else:
            groups.append([value])
    return [int(sum(g) / len(g)) for g in groups]


def _trim_bands_outside_table(ys, max_height_factor=5.0):
    """
    Elimină benzile disproporționat de înalte de la începutul și sfârșitul grilei.

    Marginea foii scanate este adesea detectată ca linie de tabel, așa că tot ce
    se află deasupra tabelului — antetul de firmă, sigla, numărul de înregistrare
    — ajunge tratat drept primul rând. O bandă de 217 px într-un tabel cu rânduri
    de 31 px nu este un rând; un antet scris vertical are 2-4 rânduri obișnuite,
    deci rămâne sub prag.
    """
    if len(ys) < 4:
        return ys

    heights = [ys[i + 1] - ys[i] for i in range(len(ys) - 1)]
    median_height = sorted(heights)[len(heights) // 2]
    if median_height <= 0:
        return ys
    limit = median_height * max_height_factor

    first = 0
    while first < len(heights) - 2 and heights[first] > limit:
        first += 1

    last = len(heights) - 1
    while last > first + 1 and heights[last] > limit:
        last -= 1

    return ys[first:last + 2]


def analyse_page_image(gray):
    """
    Găsește grila unei imagini de pagină.

    Returns:
        (gray_corectat, imagine_fara_linii, ys, xs) sau None dacă nu e tabel.
    """
    binary = _binarize(gray)
    horizontal, vertical = _line_masks(binary)

    skew = _estimate_skew(horizontal)
    if abs(skew) >= 0.05:
        gray = _rotate(gray, skew)
        binary = _binarize(gray)
        horizontal, vertical = _line_masks(binary)

    grid_mask = cv2.bitwise_or(horizontal, vertical)
    contours, _ = cv2.findContours(grid_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not contours:
        return None

    x0, y0, table_w, table_h = max(
        (cv2.boundingRect(c) for c in contours), key=lambda r: r[2] * r[3]
    )
    x1, y1 = x0 + table_w, y0 + table_h
    if table_w < 50 or table_h < 50:
        return None

    row_hits = np.where(
        (horizontal[y0:y1, x0:x1] > 0).sum(axis=1) > table_w * ROW_COVERAGE)[0]
    col_hits = np.where(
        (vertical[y0:y1, x0:x1] > 0).sum(axis=0) > table_h * COL_COVERAGE)[0]
    ys = [int(v) + y0 for v in _cluster(row_hits, max(table_h // 300, 3))]
    xs = [int(v) + x0 for v in _cluster(col_hits, max(table_w // 300, 3))]

    ys = _trim_bands_outside_table(ys)

    if len(ys) < MIN_SEPARATORS or len(xs) < MIN_SEPARATORS:
        return None

    # ștergem liniile ca să nu fie interpretate ca text
    thick = cv2.dilate(grid_mask, np.ones((3, 3), np.uint8), iterations=2)
    without_lines = gray.copy()
    without_lines[thick > 0] = 255

    return gray, without_lines, ys, xs


def _render_gray(page, dpi):
    pixmap = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72))
    image = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(
        pixmap.height, pixmap.width, pixmap.n)
    if pixmap.n == 1:
        return image[:, :, 0], pixmap.width, pixmap.height
    if pixmap.n == 4:
        image = cv2.cvtColor(image, cv2.COLOR_RGBA2RGB)
    return cv2.cvtColor(image, cv2.COLOR_RGB2GRAY), pixmap.width, pixmap.height


# ----------------------------------------------------------------------
# OCR
# ----------------------------------------------------------------------
def _tesseract_words(image, language, psm=6):
    import pytesseract
    from PIL import Image

    path = find_tesseract()
    if path:
        pytesseract.pytesseract.tesseract_cmd = path

    data = pytesseract.image_to_data(
        Image.fromarray(image), lang=language, config='--psm {}'.format(psm),
        output_type=pytesseract.Output.DICT)

    words = []
    for i, text in enumerate(data['text']):
        text = (text or '').strip()
        if not text or not _is_content(text):
            continue
        try:
            confidence = float(data['conf'][i])
        except (TypeError, ValueError):
            continue
        if confidence < MIN_CONFIDENCE:
            continue
        words.append((data['left'][i], data['top'][i],
                      data['width'][i], data['height'][i], text))
    return words


_RAPID_ENGINE = None


def _rapidocr_words(image):
    """OCR alternativ (RapidOCR / ONNX). Returnează cutii pe linie de text."""
    global _RAPID_ENGINE
    from rapidocr import RapidOCR

    if _RAPID_ENGINE is None:
        _RAPID_ENGINE = RapidOCR()

    rgb = cv2.cvtColor(image, cv2.COLOR_GRAY2BGR) if image.ndim == 2 else image
    result = _RAPID_ENGINE(rgb)
    boxes = getattr(result, 'boxes', None)
    texts = getattr(result, 'txts', None)
    if boxes is None or texts is None:
        return []

    words = []
    for box, text in zip(boxes, texts):
        text = (text or '').strip()
        if not text or not _is_content(text):
            continue
        points = np.asarray(box, dtype=float)
        x0, y0 = points[:, 0].min(), points[:, 1].min()
        x1, y1 = points[:, 0].max(), points[:, 1].max()
        words.append((x0, y0, x1 - x0, y1 - y0, text))
    return words


# ----------------------------------------------------------------------
# Text scris vertical
# ----------------------------------------------------------------------
def _looks_vertical(image, y0, y1, x0, x1, min_ratio=0.02):
    """
    Decide dacă merită să încercăm citirea zonei ca text vertical.

    Se uită la forma petei de cerneală: textul scris vertical ocupă o zonă mai
    înaltă decât lată. Astfel evităm sute de apeluri OCR inutile pe celule goale
    sau cu text orizontal deja citit.
    """
    region = image[y0:y1, x0:x1]
    if region.size == 0:
        return False

    dark = region < 160
    if float(dark.sum()) / dark.size < min_ratio:
        return False

    rows = np.where(dark.any(axis=1))[0]
    cols = np.where(dark.any(axis=0))[0]
    if len(rows) == 0 or len(cols) == 0:
        return False

    ink_h = rows[-1] - rows[0] + 1
    ink_w = cols[-1] - cols[0] + 1
    return ink_h >= ink_w * 1.5 and ink_h >= MIN_VERTICAL_INK_HEIGHT


def _ocr_rotated_cell(image, y0, y1, x0, x1, language, preferred=None):
    """
    Citește o zonă cu text scris vertical, încercând ambele sensuri de rotire.

    Într-un document textul vertical are un singur sens; prima citire reușită
    îl fixează în `preferred`, iar restul celulelor se rezolvă dintr-un singur
    apel OCR.
    """
    import pytesseract
    from PIL import Image

    pad = 2
    y0 = max(y0 - pad, 0)
    x0 = max(x0 - pad, 0)
    cell = image[y0:y1 + pad, x0:x1 + pad]
    if cell.size == 0 or cell.shape[0] < 12 or cell.shape[1] < 6:
        return ''

    # Strângem decupajul pe zona cu cerneală. Antetele au adesea spațiu alb
    # generos deasupra, iar Tesseract citește vizibil mai prost cu el inclus.
    dark = cell < 160
    rows = np.where(dark.any(axis=1))[0]
    cols = np.where(dark.any(axis=0))[0]
    if len(rows) and len(cols):
        margin = 6
        cell = cell[max(rows[0] - margin, 0):rows[-1] + margin + 1,
                    max(cols[0] - margin, 0):cols[-1] + margin + 1]
    if cell.size == 0 or cell.shape[0] < 12 or cell.shape[1] < 6:
        return ''

    # mărim, altfel textul mic devine ilizibil după rotire
    cell = cv2.resize(cell, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)

    rotations = [cv2.ROTATE_90_CLOCKWISE, cv2.ROTATE_90_COUNTERCLOCKWISE]
    if preferred is not None and preferred.get('rotation') in rotations:
        rotations.remove(preferred['rotation'])
        rotations.insert(0, preferred['rotation'])

    best_text, best_score, best_rotation = '', 0.0, None
    for rotation in rotations:
        if best_score >= GOOD_ROTATION_SCORE:
            break
        rotated = cv2.rotate(cell, rotation)
        try:
            data = pytesseract.image_to_data(
                Image.fromarray(rotated), lang=language, config='--psm 7',
                output_type=pytesseract.Output.DICT)
        except Exception:
            continue

        parts, confidences = [], []
        for i, text in enumerate(data['text']):
            text = (text or '').strip()
            if not text or not ALNUM.search(text):
                continue
            try:
                confidence = float(data['conf'][i])
            except (TypeError, ValueError):
                continue
            if confidence < MIN_CONFIDENCE:
                continue
            parts.append(text)
            confidences.append(confidence)

        if not parts:
            continue
        joined = ' '.join(parts)
        score = (sum(confidences) / len(confidences)) * min(len(joined), 20)
        if score > best_score:
            best_score, best_text, best_rotation = score, joined, rotation

    if (preferred is not None and best_rotation is not None
            and best_score >= GOOD_ROTATION_SCORE):
        preferred['rotation'] = best_rotation
    return best_text


def _header_region(ys, tolerance=1.4, run=3):
    """
    Determină câte benzi de la început formează antetul tabelului.

    Antetul are rânduri neregulate (etichete pe mai multe niveluri, text
    vertical), corpul are rânduri de înălțime constantă. Căutăm primul loc unde
    urmează `run` benzi consecutive de înălțime apropiată de mediană.
    """
    heights = [ys[i + 1] - ys[i] for i in range(len(ys) - 1)]
    if len(heights) < run + 1:
        return 0
    median_height = sorted(heights)[len(heights) // 2]
    if median_height <= 0:
        return 0

    low, high = median_height / tolerance, median_height * tolerance
    for i in range(len(heights) - run + 1):
        if all(low <= heights[i + k] <= high for k in range(run)):
            return i
    return 0


def _fill_header_vertical(grid, image, ys, xs, kept_rows, kept_cols,
                          language, preferred=None):
    """
    Citește etichetele scrise vertical din antet.

    Antetul este adesea împărțit de linii interioare, care taie literele în
    două. De aceea decupăm toată zona de antet dintr-o bucată, nu bandă cu bandă.
    """
    header_end = _header_region(ys)
    if header_end < 1:
        return 0

    y_top, y_bottom = ys[0], ys[header_end]
    if y_bottom - y_top < 30:
        return 0

    target_row = None
    for grid_index, original_row in enumerate(kept_rows):
        if original_row < header_end:
            target_row = grid_index
            break
    if target_row is None:
        return 0

    filled = 0
    for col_index, original_col in enumerate(kept_cols):
        x0, x1 = xs[original_col], xs[original_col + 1]
        if x1 - x0 < 6:
            continue
        if not _looks_vertical(image, y_top, y_bottom, x0, x1):
            continue
        text = _ocr_rotated_cell(image, y_top, y_bottom, x0, x1, language, preferred)
        if text and len(text) > len(grid[target_row][col_index]):
            grid[target_row][col_index] = text
            filled += 1
    return filled


def _fill_vertical_cells(grid, image, ys, xs, kept_rows, kept_cols,
                         language, max_cells=40, preferred=None):
    """Completează celulele rămase goale, încercând citirea ca text vertical."""
    filled = 0
    for row_index, row in enumerate(grid):
        for col_index, value in enumerate(row):
            if value:
                continue
            if filled >= max_cells:
                return filled
            original_row = kept_rows[row_index]
            original_col = kept_cols[col_index]
            y0, y1 = ys[original_row], ys[original_row + 1]
            x0, x1 = xs[original_col], xs[original_col + 1]
            if y1 - y0 < 12 or x1 - x0 < 6:
                continue
            if not _looks_vertical(image, y0, y1, x0, x1):
                continue
            text = _ocr_rotated_cell(image, y0, y1, x0, x1, language, preferred)
            if text:
                row[col_index] = text
                filled += 1
    return filled


# ----------------------------------------------------------------------
# Asamblare
# ----------------------------------------------------------------------
def _words_to_grid(words, ys, xs):
    """
    Așază cuvintele în celule.

    Returns:
        (grid, kept_rows, kept_cols) — indicii păstrați permit revenirea la
        coordonatele în pixeli pentru celulele rămase goale.
    """
    n_rows, n_cols = len(ys) - 1, len(xs) - 1
    full = [['' for _ in range(n_cols)] for _ in range(n_rows)]

    for (x, y, w, h, text) in words:
        row = int(np.searchsorted(ys, y + h / 2) - 1)
        col = int(np.searchsorted(xs, x + w / 2) - 1)
        if 0 <= row < n_rows and 0 <= col < n_cols:
            full[row][col] = (full[row][col] + ' ' + text).strip()

    kept_rows = [i for i in range(n_rows) if any(full[i])]
    if not kept_rows:
        return [], [], []
    kept_cols = [j for j in range(n_cols) if any(full[i][j] for i in kept_rows)]
    if not kept_cols:
        return [], [], []

    grid = [[full[i][j] for j in kept_cols] for i in kept_rows]
    return grid, kept_rows, kept_cols


def extract_page_grid(page, dpi=DEFAULT_DPI, engine='tesseract', language=None):
    """
    Extrage tabelul unei pagini scanate.

    Args:
        page: obiect fitz.Page (rotirea aplicată este respectată)
        dpi: rezoluția de randare
        engine: 'tesseract' (implicit) sau 'rapidocr'
        language: limbile OCR; implicit cele detectate automat

    Returns:
        (rows_data, bbox_in_puncte_pdf) sau None.
    """
    gray, pix_w, pix_h = _render_gray(page, dpi)
    analysis = analyse_page_image(gray)
    if not analysis:
        return None
    _gray, without_lines, ys, xs = analysis

    lang = language or get_ocr_languages()
    if engine == 'rapidocr':
        words = _rapidocr_words(without_lines)
    else:
        words = _tesseract_words(without_lines, lang)

    if not words:
        return None

    rows_data, kept_rows, kept_cols = _words_to_grid(words, ys, xs)
    if not rows_data:
        return None

    # Antetele tabelelor de situație sunt scrise vertical; le citim separat.
    if engine != 'rapidocr':
        preferred = {}
        try:
            _fill_header_vertical(rows_data, without_lines, ys, xs,
                                  kept_rows, kept_cols, lang, preferred)
            _fill_vertical_cells(rows_data, without_lines, ys, xs,
                                 kept_rows, kept_cols, lang, preferred=preferred)
        except Exception as e:
            print('Eroare citire celule verticale: {}'.format(e))

    if not looks_like_table(rows_data):
        return None

    rect = page.rect
    scale_x = rect.width / pix_w
    scale_y = rect.height / pix_h
    bbox = (xs[0] * scale_x, ys[0] * scale_y, xs[-1] * scale_x, ys[-1] * scale_y)
    return rows_data, bbox
