"""
Ecran de previzualizare a paginilor PDF.

Afișează miniaturi pentru fiecare pagină și permite rotirea individuală
sau excluderea paginilor înainte de conversie.
"""
import queue
import threading
import tkinter as tk
from tkinter import messagebox, ttk

import fitz
from PIL import Image, ImageTk

BG_COLOR = '#F2F2F0'
CARD_BG = '#FFFFFF'
CARD_EXCLUDED_BG = '#F3D9DE'
TEXT_PRIMARY = '#111111'
TEXT_MUTED = '#5E5E5E'
ACCENT = '#C41E3A'

THUMB_WIDTH = 150
THUMB_HEIGHT = 200
COLUMNS = 5


class PagePreviewWindow(tk.Toplevel):
    """Fereastră modală pentru gestionarea paginilor înainte de conversie."""

    def __init__(self, master, pdf_path, rotations=None, excluded=None):
        super().__init__(master)
        self.pdf_path = pdf_path
        self.rotations = dict(rotations or {})
        self.excluded = set(excluded or ())
        self.result = None

        self._base_images = {}     # index -> PIL.Image (nerotită)
        self._photos = {}          # index -> ImageTk.PhotoImage (referință vie)
        self._thumb_labels = {}
        self._cards = {}
        self._caption_labels = {}
        self._closing = False

        self.title('Previzualizare pagini — rotire și eliminare')
        self.configure(bg=BG_COLOR)
        self.geometry('980x680')
        self.minsize(720, 480)
        self.transient(master)

        try:
            self.total_pages = fitz.open(pdf_path).page_count
        except Exception as e:
            messagebox.showerror('Eroare', f'Nu am putut deschide PDF-ul:\n{e}', parent=master)
            self.destroy()
            return

        self._build_ui()
        self._create_cards()

        self.protocol('WM_DELETE_WINDOW', self._on_cancel)
        self.bind('<Escape>', lambda e: self._on_cancel())

        # Miniaturile se randează într-un thread și ajung în interfață prin coadă
        # (tkinter nu poate fi apelat direct din alt thread).
        self._render_queue = queue.Queue()
        self._render_thread = threading.Thread(target=self._render_all, daemon=True)
        self._render_thread.start()
        self._drain_render_queue()

        self.grab_set()

    # ------------------------------------------------------------------
    # Construcția interfeței
    # ------------------------------------------------------------------
    def _build_ui(self):
        toolbar = tk.Frame(self, bg=BG_COLOR)
        toolbar.pack(fill=tk.X, padx=14, pady=(12, 6))

        tk.Label(
            toolbar, text=f'{self.total_pages} pagini',
            font=('Segoe UI', 11, 'bold'), fg=TEXT_PRIMARY, bg=BG_COLOR,
        ).pack(side=tk.LEFT)

        self.summary_label = tk.Label(
            toolbar, text='', font=('Segoe UI', 9), fg=TEXT_MUTED, bg=BG_COLOR
        )
        self.summary_label.pack(side=tk.LEFT, padx=12)

        for text, command in (
            ('↺ Rotește tot', lambda: self._rotate_all(-90)),
            ('↻ Rotește tot', lambda: self._rotate_all(90)),
            ('Include tot', self._include_all),
        ):
            ttk.Button(toolbar, text=text, command=command).pack(side=tk.RIGHT, padx=4)

        # zonă derulabilă cu miniaturi
        container = tk.Frame(self, bg=BG_COLOR)
        container.pack(fill=tk.BOTH, expand=True, padx=14, pady=4)

        self.canvas = tk.Canvas(container, bg=BG_COLOR, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.grid_frame = tk.Frame(self.canvas, bg=BG_COLOR)
        self._grid_window = self.canvas.create_window(
            (0, 0), window=self.grid_frame, anchor='nw'
        )

        self.grid_frame.bind(
            '<Configure>',
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')),
        )
        self.canvas.bind(
            '<Configure>',
            lambda e: self.canvas.itemconfigure(self._grid_window, width=e.width),
        )
        self.canvas.bind_all('<MouseWheel>', self._on_mousewheel)

        # butoane jos
        footer = tk.Frame(self, bg=BG_COLOR)
        footer.pack(fill=tk.X, padx=14, pady=(6, 12))

        self.status_label = tk.Label(
            footer, text='Se generează miniaturile...',
            font=('Segoe UI', 9), fg=TEXT_MUTED, bg=BG_COLOR,
        )
        self.status_label.pack(side=tk.LEFT)

        tk.Button(
            footer, text='Anulează', font=('Segoe UI', 10),
            relief='flat', cursor='hand2', padx=18, pady=6,
            command=self._on_cancel,
        ).pack(side=tk.RIGHT, padx=(8, 0))

        tk.Button(
            footer, text='✔  Aplică', font=('Segoe UI', 10, 'bold'),
            fg='#FFFFFF', bg=ACCENT, activebackground='#9E1830',
            activeforeground='#FFFFFF', relief='flat', cursor='hand2',
            padx=22, pady=6, command=self._on_apply,
        ).pack(side=tk.RIGHT)

    def _create_cards(self):
        """Creează câte un card gol pentru fiecare pagină (miniaturile vin ulterior)."""
        for column in range(COLUMNS):
            self.grid_frame.columnconfigure(column, weight=1)

        for index in range(self.total_pages):
            row, column = divmod(index, COLUMNS)
            card = tk.Frame(
                self.grid_frame, bg=CARD_BG, bd=1, relief='solid',
                highlightthickness=0,
            )
            card.grid(row=row, column=column, padx=6, pady=6, sticky='n')

            thumb = tk.Label(
                card, bg=CARD_BG, width=THUMB_WIDTH, height=THUMB_HEIGHT,
                text='...', fg=TEXT_MUTED,
            )
            thumb.pack(padx=6, pady=(6, 2))

            caption = tk.Label(
                card, text=f'Pagina {index + 1}',
                font=('Segoe UI', 9, 'bold'), fg=TEXT_PRIMARY, bg=CARD_BG,
            )
            caption.pack()

            controls = tk.Frame(card, bg=CARD_BG)
            controls.pack(pady=(2, 8))

            tk.Button(
                controls, text='↺', font=('Segoe UI', 10), relief='flat',
                cursor='hand2', bg=CARD_BG, width=2,
                command=lambda i=index: self._rotate_page(i, -90),
            ).pack(side=tk.LEFT, padx=1)

            tk.Button(
                controls, text='↻', font=('Segoe UI', 10), relief='flat',
                cursor='hand2', bg=CARD_BG, width=2,
                command=lambda i=index: self._rotate_page(i, 90),
            ).pack(side=tk.LEFT, padx=1)

            tk.Button(
                controls, text='🗑', font=('Segoe UI', 10), relief='flat',
                cursor='hand2', bg=CARD_BG, width=2,
                command=lambda i=index: self._toggle_page(i),
            ).pack(side=tk.LEFT, padx=1)

            self._cards[index] = card
            self._thumb_labels[index] = thumb
            self._caption_labels[index] = caption

        self._refresh_summary()

    # ------------------------------------------------------------------
    # Randarea miniaturilor
    # ------------------------------------------------------------------
    def _render_all(self):
        """Randează miniaturile într-un thread separat (fără apeluri tkinter)."""
        try:
            doc = fitz.open(self.pdf_path)
        except Exception as e:
            self._render_queue.put(('status', f'Eroare la deschiderea PDF-ului: {e}'))
            self._render_queue.put(('done', None))
            return

        try:
            for index in range(doc.page_count):
                if self._closing:
                    return
                try:
                    page = doc[index]
                    rect = page.rect
                    zoom = THUMB_WIDTH / rect.width if rect.width else 1
                    pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                    mode = 'RGBA' if pixmap.alpha else 'RGB'
                    image = Image.frombytes(
                        mode, (pixmap.width, pixmap.height), pixmap.samples
                    )
                    if mode == 'RGBA':
                        image = image.convert('RGB')
                except Exception as e:
                    print(f'Eroare randare pagina {index}: {e}')
                    continue

                self._render_queue.put(('thumb', (index, image)))
        finally:
            doc.close()
            self._render_queue.put(('done', None))

    def _drain_render_queue(self):
        """Preia miniaturile gata randate și le afișează (rulează pe thread-ul UI)."""
        if self._closing:
            return

        finished = False
        try:
            while True:
                kind, payload = self._render_queue.get_nowait()
                if kind == 'thumb':
                    index, image = payload
                    self._set_thumbnail(index, image)
                elif kind == 'status':
                    self._set_status(payload)
                elif kind == 'done':
                    finished = True
        except queue.Empty:
            pass

        if finished:
            rendered = len(self._base_images)
            self._set_status(
                'Miniaturi generate.' if rendered == self.total_pages
                else f'Miniaturi generate: {rendered}/{self.total_pages}'
            )
            return

        remaining = self.total_pages - len(self._base_images)
        self._set_status(f'Se generează miniaturile... ({remaining} rămase)')
        try:
            self.after(50, self._drain_render_queue)
        except tk.TclError:
            pass

    def _set_thumbnail(self, index, image):
        if self._closing or index not in self._thumb_labels:
            return
        self._base_images[index] = image
        self._draw_thumbnail(index)
        self._refresh_card(index)

    def _draw_thumbnail(self, index):
        image = self._base_images.get(index)
        if image is None:
            return

        angle = self.rotations.get(index, 0) % 360
        if angle:
            # PIL rotește antiorar; unghiurile noastre sunt orare
            image = image.rotate(-angle, expand=True)

        image = image.copy()
        image.thumbnail((THUMB_WIDTH, THUMB_HEIGHT), Image.LANCZOS)

        if index in self.excluded:
            image = image.convert('L').convert('RGB')

        photo = ImageTk.PhotoImage(image)
        self._photos[index] = photo

        label = self._thumb_labels[index]
        label.configure(image=photo, text='', width=image.width, height=image.height)

    # ------------------------------------------------------------------
    # Acțiuni
    # ------------------------------------------------------------------
    def _rotate_page(self, index, delta):
        self.rotations[index] = (self.rotations.get(index, 0) + delta) % 360
        self._draw_thumbnail(index)
        self._refresh_card(index)
        self._refresh_summary()

    def _rotate_all(self, delta):
        for index in range(self.total_pages):
            if index in self.excluded:
                continue
            self.rotations[index] = (self.rotations.get(index, 0) + delta) % 360
            self._draw_thumbnail(index)
            self._refresh_card(index)
        self._refresh_summary()

    def _toggle_page(self, index):
        if index in self.excluded:
            self.excluded.discard(index)
        else:
            self.excluded.add(index)
        self._draw_thumbnail(index)
        self._refresh_card(index)
        self._refresh_summary()

    def _include_all(self):
        self.excluded.clear()
        for index in range(self.total_pages):
            self._draw_thumbnail(index)
            self._refresh_card(index)
        self._refresh_summary()

    def _refresh_card(self, index):
        excluded = index in self.excluded
        bg = CARD_EXCLUDED_BG if excluded else CARD_BG
        self._cards[index].configure(bg=bg)
        self._thumb_labels[index].configure(bg=bg)

        angle = self.rotations.get(index, 0) % 360
        text = f'Pagina {index + 1}'
        if excluded:
            text += ' — eliminată'
        elif angle:
            text += f' — {angle}°'
        self._caption_labels[index].configure(text=text, bg=bg)

    def _refresh_summary(self):
        kept = self.total_pages - len(self.excluded)
        rotated = sum(
            1 for i, a in self.rotations.items()
            if a % 360 and i not in self.excluded
        )
        self.summary_label.configure(
            text=f'{kept} de convertit · {len(self.excluded)} eliminate · {rotated} rotite'
        )

    def _set_status(self, text):
        if not self._closing:
            self.status_label.configure(text=text)

    def _on_mousewheel(self, event):
        try:
            self.canvas.yview_scroll(int(-event.delta / 120), 'units')
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # Închidere
    # ------------------------------------------------------------------
    def _on_apply(self):
        if len(self.excluded) >= self.total_pages:
            messagebox.showwarning(
                'Atenție',
                'Toate paginile sunt eliminate. Păstrați cel puțin una.',
                parent=self,
            )
            return
        self.result = (dict(self.rotations), set(self.excluded))
        self._close()

    def _on_cancel(self):
        self.result = None
        self._close()

    def _close(self):
        self._closing = True
        try:
            self.canvas.unbind_all('<MouseWheel>')
        except tk.TclError:
            pass
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()


def open_page_preview(master, pdf_path, rotations=None, excluded=None):
    """
    Deschide ecranul de previzualizare și așteaptă închiderea lui.

    Returns:
        (rotations, excluded) dacă utilizatorul a apăsat „Aplică”, altfel None.
    """
    window = PagePreviewWindow(master, pdf_path, rotations, excluded)
    if not window.winfo_exists():
        return None
    master.wait_window(window)
    return window.result
