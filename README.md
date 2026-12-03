# gr.AI PDF Morph 2.2

Transformă un PDF în Word (`.docx`, `.doc`) sau în Excel (`.xlsx`, `.xls`),
inclusiv PDF-urile scanate, prin OCR. Tabelele ies ca tabele, cu rânduri și
coloane, nu ca text lipit.

Rulează pe Windows, fără instalare și fără cont. Tot ce face, face pe
calculatorul tău: documentele nu pleacă nicăieri.

## Descărcare

Executabilul portabil pentru Windows 10 și 11 (64 de biți) e la
[Releases](https://github.com/Endimion2k/grai-pdfmorph/releases/latest).
Se dezarhivează oriunde și se pornește `grAI-PDFMorph_V2.2.exe`.

Programul e gratuit. Executabilul nu e semnat digital, așa că la prima pornire
Windows SmartScreen poate afișa „Windows protected your PC”. Apăsați
„More info”, apoi „Run anyway”. Executabilul e construit din sursa din acest
repo.

Pachetul e un singur fișier mare (Tesseract, modelele de OCR și de analiză a
paginii sunt înăuntru). La fiecare pornire se despachetează într-un folder
temporar, deci primele secunde durează mai mult.

---

## Ce face

| | |
|---|---|
| **Intrare** | PDF cu text (generat din Word, Excel etc.) sau PDF scanat |
| **Ieșire** | Word `.docx` / `.doc`, Excel `.xlsx` / `.xls` |
| **PDF cu text** | Conversie cu păstrarea paginării, fonturilor și tabelelor (pdf2docx); tabelele pentru Excel se reconstruiesc din structura PDF-ului (analiza de layout PyMuPDF) |
| **PDF scanat** | OCR cu Tesseract (română și engleză) sau RapidOCR; tabelele cu borduri se refac din grila de linii, celulă cu celulă |
| **Previzualizare** | Miniaturi ale paginilor; poți roti sau exclude pagini înainte de conversie |
| **Fără interfață** | `grAI-PDFMorph_V2.2.exe --convert intrare.pdf iesire.xlsx [raport.txt]` |

---

## Rulare din sursă

Cu Python 3.13 pe Windows:

```bat
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python main.py
```

Pentru OCR, programul caută Tesseract în folderul `tesseract\` de lângă
`main.py`, apoi în locurile obișnuite de instalare. Dacă nu-l găsește, se
oferă să-l descarce.

## Construirea executabilului

```bat
.venv\Scripts\pip install pyinstaller
.venv\Scripts\python make_icon.py
.venv\Scripts\python -m PyInstaller --noconfirm --clean grAI-PDFMorph.spec
```

Înainte de build, puneți în `tesseract\` o instalare de Tesseract pentru
Windows (de exemplu cea de la
[UB Mannheim](https://github.com/UB-Mannheim/tesseract/wiki)), cu
`ron.traineddata` și `eng.traineddata` în `tesseract\tessdata\`. Rezultatul:
`dist\grAI-PDFMorph_V2.2.exe`.

---

## Despre sursă

O parte din module (citirea PDF-ului, OCR-ul, scrierea Word, detectarea
tabelelor, fereastra principală și setările) existau doar compilate. Sursa lor
a fost reconstruită în decembrie 2026 din bytecode-ul Python 3.13 și verificată
automat: recompilată, dă aceleași instrucțiuni ca originalul, funcție cu
funcție. Conversiile de test au ieșit identice cu ale versiunii vechi.
Comentariile originale din aceste module s-au pierdut; cele de acum sunt
adăugate la reconstrucție.

---

## Licență

Copyright © 2026 Cătălin Popa, gr.AI ([gr-ai.ro](https://gr-ai.ro)).

Programul e liber și gratuit, publicat sub
[GNU Affero General Public License v3.0](LICENSE). Îl puteți folosi, copia,
modifica și redistribui, cu condiția ca orice versiune distribuită să vină tot
cu sursa și tot sub AGPL-3.0.

Componente terțe incluse în pachet, fiecare cu licența proprie:

| Componentă | Licență |
|---|---|
| PyMuPDF (MuPDF), inclusiv analiza de layout | AGPL-3.0 |
| Tesseract OCR, pytesseract și datele de limbă | Apache-2.0 |
| RapidOCR, ONNX Runtime | Apache-2.0 / MIT |
| OpenCV | Apache-2.0 |
| pdf2docx, python-docx, openpyxl, img2table, tkinterdnd2 | MIT |
| xlwt, XlsxWriter, NumPy, pandas, Pillow | BSD / HPND |
| certifi, tqdm | MPL-2.0 |
| Python | PSF License |
