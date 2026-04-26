"""
MD Converter — converts various document formats to Markdown files.
Entry point: python converter.py
"""

import os
import sys
import queue
import threading
import platform
import subprocess
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ---------------------------------------------------------------------------
# Drag-and-drop support (optional — gracefully disabled if not installed)
# ---------------------------------------------------------------------------
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    DND_AVAILABLE = True
except ImportError:
    DND_AVAILABLE = False

# ---------------------------------------------------------------------------
# Supported extensions
# ---------------------------------------------------------------------------
SUPPORTED_EXTENSIONS = {".docx", ".txt", ".html", ".htm", ".rtf", ".odt",
                        ".pdf", ".epub", ".csv", ".xlsx"}

FILE_DIALOG_FILTER = [
    ("Supported files",
     "*.docx *.txt *.html *.htm *.rtf *.odt *.pdf *.epub *.csv *.xlsx"),
    ("All files", "*.*"),
]

# ---------------------------------------------------------------------------
# Color palette
# ---------------------------------------------------------------------------
C_BG        = "#1E1E2E"   # main window background
C_SURFACE   = "#2A2A3E"   # panels / widgets
C_DEEP      = "#1A1A2E"   # deepest surface (log)
C_ACCENT    = "#7C6AF7"   # primary accent (purple)
C_ACCENT_H  = "#9B8BFF"   # accent hover
C_SUCCESS   = "#50FA7B"   # green
C_WARNING   = "#FFB86C"   # orange
C_ERROR     = "#FF5555"   # red
C_TEXT      = "#CDD6F4"   # primary text
C_MUTED     = "#6E6E8E"   # secondary text / labels

# Pick best available font family for the current platform
def _ui_font(size: int = 10, weight: str = "normal") -> tuple:
    if sys.platform == "win32":
        family = "Segoe UI"
    elif sys.platform == "darwin":
        family = "SF Pro Display"
    else:
        family = "Arial"
    return (family, size, weight)


# ---------------------------------------------------------------------------
# Conversion functions — one per format
# ---------------------------------------------------------------------------

def convert_docx(path: Path) -> str:
    """Convert a .docx file to Markdown, preserving headings, lists, and run formatting."""
    import docx
    doc = docx.Document(str(path))
    lines = []

    for para in doc.paragraphs:
        style = para.style.name  # preserve original case for matching

        # Build the inline-formatted text from runs
        parts = []
        for run in para.runs:
            text = run.text
            if not text:
                continue
            b = run.bold
            i = run.italic
            u = run.underline
            if b and i:
                text = f"***{text}***"
            elif b:
                text = f"**{text}**"
            elif i:
                text = f"*{text}*"
            if u:
                text = f"<u>{text}</u>"
            parts.append(text)

        inline = "".join(parts).rstrip()

        if not inline:
            lines.append("")
            continue

        # Map paragraph style to Markdown prefix
        if "Heading 1" in style:
            lines.append(f"# {inline}")
        elif "Heading 2" in style:
            lines.append(f"## {inline}")
        elif "Heading 3" in style:
            lines.append(f"### {inline}")
        elif "Heading 4" in style:
            lines.append(f"#### {inline}")
        elif "List Bullet" in style:
            lines.append(f"- {inline}")
        elif "List Number" in style:
            lines.append(f"1. {inline}")
        else:
            lines.append(inline)

    return "\n".join(lines)


def convert_txt(path: Path) -> str:
    """Read a plain-text file, trying utf-8 then latin-1."""
    try:
        return path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        return path.read_text(encoding="latin-1")


def convert_html(path: Path) -> str:
    """Convert HTML to Markdown using html2text."""
    import html2text
    try:
        raw = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        raw = path.read_text(encoding="latin-1")
    h = html2text.HTML2Text()
    h.ignore_links = False
    h.body_width = 0  # no line wrapping
    return h.handle(raw)


def convert_rtf(path: Path) -> str:
    """Strip RTF markup and return plain text."""
    from striprtf.striprtf import rtf_to_text
    try:
        raw = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        raw = path.read_text(encoding="latin-1")
    return rtf_to_text(raw)


def convert_odt(path: Path) -> str:
    """Extract text from an ODT file using odfpy."""
    from odf.opendocument import load as odf_load
    from odf import teletype

    doc = odf_load(str(path))
    lines = []
    for el in doc.text.childNodes:
        name = el.__class__.__name__
        if name == "H":
            level = int(el.getAttribute("outlinelevel") or 1)
            prefix = "#" * max(1, min(level, 6))
            lines.append(f"{prefix} {teletype.extractText(el)}")
        elif name == "P":
            text = teletype.extractText(el)
            lines.append(text if text.strip() else "")
        else:
            text = teletype.extractText(el)
            if text.strip():
                lines.append(text)
    return "\n".join(lines)


def convert_pdf(path: Path) -> tuple:
    """
    Extract text from a text-based PDF via pdfminer.six.
    Returns (text, possibly_scanned).
    text is None when nothing was extracted (scanned/image-only PDF).
    """
    from pdfminer.high_level import extract_text as pdf_extract
    from pdfminer.layout import LAParams
    text = pdf_extract(str(path), laparams=LAParams()) or ""

    if not text.strip():
        return None, True  # no text layer at all

    # Heuristic: very few chars per page → likely mostly scanned
    try:
        from pdfminer.high_level import extract_pages
        page_count = sum(1 for _ in extract_pages(str(path)))
    except Exception:
        page_count = 1
    possibly_scanned = len(text.strip()) < page_count * 50
    return text, possibly_scanned


def convert_epub(path: Path) -> str:
    """Extract text from an EPUB via ebooklib + html2text."""
    import ebooklib
    from ebooklib import epub
    import html2text

    book = epub.read_epub(str(path))
    h = html2text.HTML2Text()
    h.ignore_links = False
    h.body_width = 0
    parts = []
    for item in book.get_items_of_type(ebooklib.ITEM_DOCUMENT):
        content = item.get_content().decode("utf-8", errors="replace")
        parts.append(h.handle(content))
    return "\n\n---\n\n".join(parts)


def convert_csv(path: Path) -> str:
    """Convert a CSV file to a Markdown table using pandas."""
    import pandas as pd
    try:
        df = pd.read_csv(path, encoding="utf-8")
    except UnicodeDecodeError:
        df = pd.read_csv(path, encoding="latin-1")
    return df.to_markdown(index=False)


def convert_xlsx(path: Path) -> str:
    """Convert the first sheet of an XLSX file to a Markdown table using openpyxl."""
    import openpyxl
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return ""

    def cell(v):
        return str(v) if v is not None else ""

    header = rows[0]
    lines = ["| " + " | ".join(cell(c) for c in header) + " |"]
    lines.append("| " + " | ".join("---" for _ in header) + " |")
    for row in rows[1:]:
        lines.append("| " + " | ".join(cell(c) for c in row) + " |")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Output path helpers
# ---------------------------------------------------------------------------

def make_output_path(source: Path) -> Path:
    """
    Determine the output .md path inside a 'MarkDown' subfolder next to the
    source file. Adds _N suffix if the file already exists.
    """
    out_dir = source.parent / "MarkDown"
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = source.stem
    candidate = out_dir / f"{stem}.md"
    counter = 1
    while candidate.exists():
        candidate = out_dir / f"{stem}_{counter}.md"
        counter += 1
    return candidate


def open_folder(path: Path):
    """Open a folder in the system file explorer (cross-platform)."""
    if not path.exists():
        return
    if sys.platform == "win32":
        os.startfile(str(path))
    elif sys.platform == "darwin":
        subprocess.run(["open", str(path)])
    else:
        subprocess.run(["xdg-open", str(path)])


# ---------------------------------------------------------------------------
# Core conversion dispatcher
# ---------------------------------------------------------------------------
# Return values for status:
#   'ok'          — converted successfully
#   'warn'        — converted but with a quality warning
#   'skipped_pdf' — PDF had no extractable text; file not written
#   'unsupported' — extension not in supported list
#   'not_found'   — file does not exist
# Raises on unexpected conversion errors (caller logs them as 'error').

def convert_file(path: Path) -> tuple:
    """Convert a single file. Returns (status, warning_msg_or_None)."""
    if not path.exists():
        return "not_found", None

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        return "unsupported", None

    warning = None

    if ext == ".docx":
        text = convert_docx(path)
    elif ext == ".txt":
        text = convert_txt(path)
    elif ext in (".html", ".htm"):
        text = convert_html(path)
    elif ext == ".rtf":
        text = convert_rtf(path)
    elif ext == ".odt":
        text = convert_odt(path)
    elif ext == ".pdf":
        text, possibly_scanned = convert_pdf(path)
        if text is None:
            # No text layer at all — skip without writing a file
            return "skipped_pdf", None
        if possibly_scanned:
            warning = "possibly scanned PDF, text may be incomplete"
    elif ext == ".epub":
        text = convert_epub(path)
    elif ext == ".csv":
        text = convert_csv(path)
    elif ext == ".xlsx":
        text = convert_xlsx(path)
    else:
        return "unsupported", None

    out_path = make_output_path(path)
    out_path.write_text(text, encoding="utf-8")
    return ("warn" if warning else "ok"), warning


# ---------------------------------------------------------------------------
# GUI Application
# ---------------------------------------------------------------------------

class MDConverterApp:
    """Main tkinter application window."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("MD Converter")
        self.root.minsize(600, 500)
        self.root.resizable(True, True)
        self.root.configure(bg=C_BG)

        self.queued_files: list = []
        self.msg_queue: queue.Queue = queue.Queue()
        self._last_output_folder = None

        self._apply_ttk_style()
        self._build_ui()
        self._poll_queue()

    # ---- theming ------------------------------------------------------------

    def _apply_ttk_style(self):
        """Configure ttk widget styles for the dark theme."""
        style = ttk.Style(self.root)
        style.theme_use("clam")

        style.configure("TFrame", background=C_BG)
        style.configure("Surface.TFrame", background=C_SURFACE)

        # Default button
        style.configure(
            "TButton",
            background=C_ACCENT, foreground="white",
            relief="flat", borderwidth=0,
            padding=(12, 6),
            font=_ui_font(10, "bold"),
        )
        style.map("TButton",
                  background=[("active", C_ACCENT_H), ("pressed", C_ACCENT)],
                  relief=[("pressed", "flat")])

        # Convert All — green
        style.configure(
            "Convert.TButton",
            background=C_SUCCESS, foreground=C_BG,
            relief="flat", borderwidth=0,
            padding=(16, 8),
            font=_ui_font(11, "bold"),
        )
        style.map("Convert.TButton",
                  background=[("active", "#6BFF9A"), ("pressed", C_SUCCESS)])

        # Clear List — red
        style.configure(
            "Clear.TButton",
            background=C_ERROR, foreground="white",
            relief="flat", borderwidth=0,
            padding=(12, 6),
            font=_ui_font(10, "bold"),
        )
        style.map("Clear.TButton",
                  background=[("active", "#FF7777"), ("pressed", C_ERROR)])

        # Progress bar
        style.configure(
            "Accent.Horizontal.TProgressbar",
            troughcolor=C_SURFACE,
            background=C_ACCENT,
            bordercolor=C_SURFACE,
            lightcolor=C_ACCENT,
            darkcolor=C_ACCENT,
        )

        # Scrollbar
        style.configure(
            "TScrollbar",
            background=C_SURFACE,
            troughcolor=C_BG,
            arrowcolor=C_MUTED,
            bordercolor=C_BG,
        )

    # ---- UI construction ----------------------------------------------------

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=0)  # title
        self.root.rowconfigure(1, weight=0)  # drop zone
        self.root.rowconfigure(2, weight=1)  # file list
        self.root.rowconfigure(3, weight=0)  # progress
        self.root.rowconfigure(4, weight=1)  # log
        self.root.rowconfigure(5, weight=0)  # bottom bar

        self._build_title()
        self._build_drop_zone()
        self._build_file_list()
        self._build_progress()
        self._build_log()
        self._build_bottom_bar()

    def _section_label(self, parent, text: str) -> tk.Label:
        """Small muted uppercase section header."""
        return tk.Label(
            parent, text=text.upper(),
            bg=C_BG, fg=C_MUTED,
            font=_ui_font(8),
            anchor="w",
        )

    # ---- title --------------------------------------------------------------

    def _build_title(self):
        frame = tk.Frame(self.root, bg=C_BG, padx=14, pady=10)
        frame.grid(row=0, column=0, sticky="ew")
        tk.Label(
            frame, text="MD Converter",
            bg=C_BG, fg=C_TEXT,
            font=_ui_font(18, "bold"),
            anchor="w",
        ).pack(side="left")
        tk.Label(
            frame, text="Convert documents to Markdown",
            bg=C_BG, fg=C_MUTED,
            font=_ui_font(10),
            anchor="w",
        ).pack(side="left", padx=(10, 0), pady=(4, 0))

    # ---- drop zone ----------------------------------------------------------

    def _build_drop_zone(self):
        outer = tk.Frame(self.root, bg=C_BG, padx=14, pady=2)
        outer.grid(row=1, column=0, sticky="ew")
        outer.columnconfigure(0, weight=1)

        self._section_label(outer, "Drop files").grid(row=0, column=0, sticky="w")

        # Canvas-based dashed border drop zone
        self.drop_canvas = tk.Canvas(
            outer, height=70, bg=C_SURFACE,
            highlightthickness=0, cursor="hand2",
        )
        self.drop_canvas.grid(row=1, column=0, sticky="ew", pady=(2, 6))
        self.drop_canvas.bind("<Configure>", self._draw_drop_border)

        if DND_AVAILABLE:
            drop_text = "Drag & Drop files here"
            drop_fg = C_TEXT
            self.drop_canvas.drop_target_register(DND_FILES)
            self.drop_canvas.dnd_bind("<<Drop>>", self._on_drop)
        else:
            drop_text = "Drag & Drop unavailable  —  install tkinterdnd2\nUse 'Select Files' below"
            drop_fg = C_MUTED

        self._drop_text = drop_text
        self._drop_fg = drop_fg
        # Text is drawn inside _draw_drop_border after first Configure event

    def _draw_drop_border(self, event=None):
        """Redraw the dashed purple border and label inside the drop canvas."""
        c = self.drop_canvas
        c.delete("all")
        w = c.winfo_width()
        h = c.winfo_height()
        if w < 4 or h < 4:
            return
        # Dashed rectangle
        c.create_rectangle(
            3, 3, w - 3, h - 3,
            outline=C_ACCENT, dash=(6, 4), width=2,
        )
        c.create_text(
            w // 2, h // 2,
            text=self._drop_text,
            fill=self._drop_fg,
            font=_ui_font(11),
            justify="center",
        )

    # ---- file list ----------------------------------------------------------

    def _build_file_list(self):
        frame = tk.Frame(self.root, bg=C_BG, padx=14, pady=2)
        frame.grid(row=2, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        self._section_label(frame, "Queued files").grid(row=0, column=0, sticky="w")

        list_frame = tk.Frame(frame, bg=C_BG)
        list_frame.grid(row=1, column=0, sticky="nsew", pady=(2, 4))
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        self.file_listbox = tk.Listbox(
            list_frame,
            yscrollcommand=scrollbar.set,
            selectmode="extended",
            font=("Courier New", 9),
            bg=C_SURFACE, fg=C_TEXT,
            selectbackground=C_ACCENT,
            selectforeground="white",
            activestyle="none",
            relief="flat",
            borderwidth=0,
            highlightthickness=1,
            highlightbackground=C_SURFACE,
            highlightcolor=C_ACCENT,
            height=5,
        )
        scrollbar.config(command=self.file_listbox.yview)
        self.file_listbox.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

    # ---- progress -----------------------------------------------------------

    def _build_progress(self):
        frame = tk.Frame(self.root, bg=C_BG, padx=14, pady=4)
        frame.grid(row=3, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        self.status_label = tk.Label(
            frame, text="Ready",
            bg=C_BG, fg=C_MUTED,
            font=_ui_font(9), anchor="w",
            width=26,
        )
        self.status_label.grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.progress_bar = ttk.Progressbar(
            frame,
            style="Accent.Horizontal.TProgressbar",
            mode="determinate",
            maximum=100,
        )
        self.progress_bar.grid(row=0, column=1, sticky="ew")

    # ---- log area -----------------------------------------------------------

    def _build_log(self):
        frame = tk.Frame(self.root, bg=C_BG, padx=14, pady=2)
        frame.grid(row=4, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        self._section_label(frame, "Conversion log").grid(row=0, column=0, sticky="w")

        log_frame = tk.Frame(frame, bg=C_BG)
        log_frame.grid(row=1, column=0, sticky="nsew", pady=(2, 4))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        scrollbar = ttk.Scrollbar(log_frame, orient="vertical")
        self.log_text = tk.Text(
            log_frame,
            state="disabled",
            yscrollcommand=scrollbar.set,
            font=("Courier New", 9),
            bg=C_DEEP, fg=C_TEXT,
            insertbackground=C_TEXT,
            relief="flat",
            borderwidth=0,
            highlightthickness=1,
            highlightbackground=C_SURFACE,
            highlightcolor=C_ACCENT,
            height=7,
            wrap="word",
        )
        scrollbar.config(command=self.log_text.yview)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        # Colour tags
        self.log_text.tag_config("ok",   foreground=C_SUCCESS)
        self.log_text.tag_config("warn", foreground=C_WARNING)
        self.log_text.tag_config("error", foreground=C_ERROR)
        self.log_text.tag_config("info", foreground=C_TEXT)

    # ---- bottom bar ---------------------------------------------------------

    def _build_bottom_bar(self):
        frame = tk.Frame(self.root, bg=C_BG, padx=14, pady=10)
        frame.grid(row=5, column=0, sticky="ew")

        # Left group: Select Files | Select Folder | Clear List
        left = tk.Frame(frame, bg=C_BG)
        left.pack(side="left")

        ttk.Button(left, text="Select Files",
                   command=self._select_files).pack(side="left", padx=(0, 6))
        ttk.Button(left, text="Select Folder",
                   command=self._select_folder).pack(side="left", padx=(0, 6))
        ttk.Button(left, text="Clear List", style="Clear.TButton",
                   command=self._clear_list).pack(side="left")

        # Right group: Convert All | Open Output Folder
        right = tk.Frame(frame, bg=C_BG)
        right.pack(side="right")

        ttk.Button(right, text="Open Output Folder",
                   command=self._open_output_folder).pack(side="right", padx=(6, 0))
        self.convert_btn = ttk.Button(
            right, text="Convert All", style="Convert.TButton",
            command=self._start_conversion,
        )
        self.convert_btn.pack(side="right")

    # ---- file management ----------------------------------------------------

    def _add_files(self, paths: list):
        """Add file paths to the queue, skipping duplicates."""
        for raw in paths:
            p = Path(str(raw).strip())
            if p not in self.queued_files:
                self.queued_files.append(p)
                tag = p.suffix.upper() or "?"
                self.file_listbox.insert("end", f"[{tag:5s}] {p.name}  —  {p}")

    def _on_drop(self, event):
        """Handle drag-and-drop event from tkinterdnd2."""
        files = self.root.tk.splitlist(event.data)
        self._add_files(list(files))

    def _select_files(self):
        paths = filedialog.askopenfilenames(
            title="Select files to convert",
            filetypes=FILE_DIALOG_FILTER,
        )
        self._add_files(list(paths))

    def _select_folder(self):
        """Scan a chosen folder (non-recursive) and add all supported files."""
        folder = filedialog.askdirectory(title="Select folder to scan")
        if not folder:
            return
        folder_path = Path(folder)
        found = [
            p for p in folder_path.iterdir()
            if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS
        ]
        if not found:
            messagebox.showinfo(
                "MD Converter",
                "No supported files found in the selected folder.",
            )
            return
        self._add_files([str(p) for p in found])

    def _clear_list(self):
        self.queued_files.clear()
        self.file_listbox.delete(0, "end")
        self._set_status("Ready")
        self.progress_bar["value"] = 0

    # ---- logging helpers ----------------------------------------------------

    def _log(self, message: str, kind: str = "info"):
        """Enqueue a log line (thread-safe)."""
        self.msg_queue.put(("log", message, kind))

    def _set_status(self, text: str):
        self.msg_queue.put(("status", text, None))

    def _set_progress(self, value: float):
        self.msg_queue.put(("progress", value, None))

    def _poll_queue(self):
        """Drain the message queue on the main thread (called every 50 ms)."""
        try:
            while True:
                item = self.msg_queue.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._append_log(item[1], item[2])
                elif kind == "status":
                    self.status_label.config(text=item[1])
                elif kind == "progress":
                    self.progress_bar["value"] = item[1]
                elif kind == "done":
                    messagebox.showinfo("MD Converter", item[1])
        except queue.Empty:
            pass
        self.root.after(50, self._poll_queue)

    def _append_log(self, message: str, tag: str):
        self.log_text.config(state="normal")
        self.log_text.insert("end", message + "\n", tag)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    # ---- conversion ---------------------------------------------------------

    def _start_conversion(self):
        """Kick off the worker thread."""
        if not self.queued_files:
            messagebox.showinfo("MD Converter", "No files queued.")
            return
        self.convert_btn.config(state="disabled")
        threading.Thread(target=self._conversion_worker, daemon=True).start()

    def _conversion_worker(self):
        """Worker thread: convert all queued files sequentially."""
        files = list(self.queued_files)
        total = len(files)
        ok_count = failed_count = skipped_count = 0

        self._log(f"Starting conversion of {total} file(s)…", "info")

        for idx, path in enumerate(files, start=1):
            self._set_status(f"Converting {idx} of {total}: {path.name}")
            self._set_progress((idx - 1) / total * 100)

            try:
                status, warning = convert_file(path)
            except Exception as exc:
                msg = str(exc)[:120]
                self._log(f"❌ {path.name} → error: {msg}", "error")
                failed_count += 1
                continue

            if status == "not_found":
                self._log(f"❌ {path.name} → File not found", "error")
                failed_count += 1
            elif status == "unsupported":
                self._log(f"❌ {path.name} → Unsupported format: {path.suffix}", "error")
                skipped_count += 1
            elif status == "skipped_pdf":
                self._log(
                    f"⚠️  {path.name} → skipped: no text layer found (possibly scanned PDF)",
                    "warn",
                )
                skipped_count += 1
            elif status == "warn":
                self._log(
                    f"⚠️  {path.name} → converted with warning: {warning}",
                    "warn",
                )
                ok_count += 1
                self._last_output_folder = path.parent / "MarkDown"
            else:
                self._log(f"✅ {path.name} → converted successfully", "ok")
                ok_count += 1
                self._last_output_folder = path.parent / "MarkDown"

        self._set_progress(100)
        self._set_status("Done")
        summary = (
            f"Conversion complete:\n"
            f"  ✅ {ok_count} succeeded\n"
            f"  ❌ {failed_count} failed\n"
            f"  ⏭  {skipped_count} skipped"
        )
        self._log(summary, "info")
        self.msg_queue.put(("done", summary, None))
        self.root.after(0, lambda: self.convert_btn.config(state="normal"))

    def _open_output_folder(self):
        """Open the most recent MarkDown output folder in the system explorer."""
        if self._last_output_folder and self._last_output_folder.exists():
            open_folder(self._last_output_folder)
        elif self.queued_files:
            folder = self.queued_files[0].parent / "MarkDown"
            if folder.exists():
                open_folder(folder)
            else:
                messagebox.showinfo("MD Converter",
                                    "No output folder found yet. Convert some files first.")
        else:
            messagebox.showinfo("MD Converter",
                                "No output folder found yet. Convert some files first.")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    if DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    try:
        root.iconbitmap(default="icon.ico")
    except Exception:
        pass

    MDConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
