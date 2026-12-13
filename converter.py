"""
MD Converter — converts various document formats to Markdown files.
Entry point: python converter.py
"""

import os
import re
import sys
import queue
import threading
import subprocess
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from studio_tk import SPACING, TYPE_SIZE, palette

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
# Shared Studio roles; warning is the local log semantic.
# ---------------------------------------------------------------------------
S4, S8, S12, S16, S24, S32 = SPACING
THEMES = ("System", "Light", "Dark")
VERSION = "0.1.0"


def _system_dark(root):
    if sys.platform == "darwin":
        try:
            return bool(int(root.tk.call("tk::unsupported::MacWindowStyle", "isdark", ".")))
        except (tk.TclError, ValueError):
            try:
                mode = subprocess.run(
                    ["/usr/bin/defaults", "read", "-g", "AppleInterfaceStyle"],
                    stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=1,
                    text=True, check=False,
                )
                return mode.stdout.strip() == "Dark"
            except (OSError, subprocess.SubprocessError):
                return False
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as key:
                return winreg.QueryValueEx(key, "AppsUseLightTheme")[0] == 0
        except OSError:
            return False
    return "dark" in os.environ.get("GTK_THEME", "").lower()


# Compact Studio typography without resizing the window or changing system scaling.
def _ui_font(size: int = TYPE_SIZE["body"], weight: str = "normal") -> tuple:
    if sys.platform == "win32":
        family = "Segoe UI"
    elif sys.platform == "darwin":
        family = "SF Pro Display"
    else:
        family = "Arial"
    return (family, size, weight)


def _resource_path(*parts) -> Path:
    """Resolve a file from the project directory or a PyInstaller bundle."""
    if getattr(sys, "_MEIPASS", None):
        candidate = Path(sys._MEIPASS).joinpath(*parts)
        if candidate.exists():
            return candidate
    candidate = Path(__file__).resolve().parent.joinpath(*parts)
    if candidate.exists():
        return candidate
    return Path(*parts)


def _apply_app_icon(root: tk.Tk):
    """Set an app icon for the window, preferring a bundled PNG image."""
    candidates = []
    png_icon = _resource_path("assets", "icon.png")
    if png_icon.exists():
        candidates.append(png_icon)

    for candidate in candidates:
        try:
            photo = tk.PhotoImage(file=str(candidate))
            root.iconphoto(True, photo)
            root._app_icon = photo
            return photo
        except Exception:
            continue

    try:
        root.iconbitmap(default=str(_resource_path("assets", "icon.ico")))
    except Exception:
        pass
    return None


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


_CID_RE = re.compile(r"\(cid:\d+\)")


def _pdf_text_quality(text: str):
    """
    Judge whether extracted PDF text is actually usable.

    Returns None if the text is fine, otherwise a human-readable reason string
    explaining why the file should be skipped (no .md written).

    Two failure modes are caught:
      * empty            — no text layer at all (scanned / image-only PDF)
      * (cid:NN) garbage — the fonts have no Unicode (ToUnicode) mapping, so
                           pdfminer emits '(cid:42)(cid:17)…' placeholder tokens
                           instead of real characters. Writing that out produces
                           unreadable junk, so we treat it like a scanned PDF.
    """
    if not text.strip():
        return "no extractable text layer (scanned or image-only PDF)"

    cid_count = len(_CID_RE.findall(text))
    if cid_count:
        # Count readable characters left once the cid placeholders are removed.
        readable = _CID_RE.sub("", text)
        readable_alnum = sum(ch.isalnum() for ch in readable)
        # If placeholders rival or outnumber the real characters, the text layer
        # is effectively unmapped — nothing meaningful can be recovered.
        if cid_count > max(5, readable_alnum):
            return ("text is not extractable — the PDF's fonts have no Unicode "
                    "mapping (cid-encoded); output would be unreadable")
    return None


def convert_pdf(path: Path) -> tuple:
    """
    Extract text from a text-based PDF via pdfminer.six.
    Returns (text, note).
      * text is None  → skip the file; note is the reason (string).
      * text is str   → note is None, or a non-fatal warning string.
    """
    from pdfminer.high_level import extract_text as pdf_extract
    from pdfminer.layout import LAParams
    text = pdf_extract(str(path), laparams=LAParams()) or ""

    reason = _pdf_text_quality(text)
    if reason:
        return None, reason

    # Drop any stray cid placeholders so they never leak into good output.
    text = _CID_RE.sub("", text)

    # Heuristic: very few chars per page → likely mostly scanned
    try:
        from pdfminer.high_level import extract_pages
        page_count = sum(1 for _ in extract_pages(str(path)))
    except Exception:
        page_count = 1
    if len(text.strip()) < page_count * 50:
        return text, "possibly scanned PDF, text may be incomplete"
    return text, None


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
        text, note = convert_pdf(path)
        if text is None:
            # No usable text layer — skip without writing a file.
            # `note` carries the reason (scanned, or cid-encoded fonts).
            return "skipped_pdf", note
        if note:
            warning = note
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
        self.root.title(f"MD Converter {VERSION}")
        sw, sh = self.root.winfo_screenwidth() - 40, self.root.winfo_screenheight() - 90
        self.root.minsize(min(sw, 640), min(sh, 530))
        self.root.geometry(f"{min(sw, 910)}x{min(sh, 650)}")
        self.root.resizable(True, True)
        self.theme = "System"
        self.dark = _system_dark(root)
        self.colors = palette(self.dark)
        self.root.configure(bg=self.colors["background"])

        self.queued_files: list = []
        self.msg_queue: queue.Queue = queue.Queue()
        self._last_output_folder = None

        self._classic_roles = []
        self._apply_ttk_style()
        self._build_ui()
        self._poll_queue()

    # ---- theming ------------------------------------------------------------

    def _apply_ttk_style(self):
        """Use neutral secondary controls and one Studio primary action."""
        c = self.colors
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("TFrame", background=c["background"])
        style.configure(
            "TButton", background=c["surface"], foreground=c["text"],
            bordercolor=c["field-border"], lightcolor=c["surface"], darkcolor=c["surface"],
            focuscolor=c["focus"], highlightcolor=c["focus"], relief="flat",
            padding=(S12, S4), font=_ui_font(TYPE_SIZE["control"]),
        )
        style.map(
            "TButton",
            background=[("disabled", c["surface-alt"]), ("active", c["accent-soft"])],
            foreground=[("disabled", c["muted"])],
            bordercolor=[("focus", c["focus"])],
        )
        style.configure(
            "Convert.TButton", background=c["accent"], foreground=c["on-accent"],
            lightcolor=c["accent"], darkcolor=c["accent"], bordercolor=c["accent"],
            focuscolor=c["on-accent"], padding=(S16, S8), font=_ui_font(TYPE_SIZE["control"], "bold"),
        )
        style.map(
            "Convert.TButton",
            background=[("disabled", c["surface-alt"]), ("active", c["accent"])],
            foreground=[("disabled", c["muted"]), ("!disabled", c["on-accent"])],
            bordercolor=[("focus", c["focus"])],
        )
        style.configure(
            "Studio.TCombobox", fieldbackground=c["surface"], background=c["surface-alt"],
            foreground=c["text"], selectforeground=c["text"], selectbackground=c["accent-soft"],
            bordercolor=c["field-border"], arrowcolor=c["text"], focuscolor=c["focus"],
            padding=(S4, S4), font=_ui_font(TYPE_SIZE["control"]),
        )
        style.map(
            "Studio.TCombobox", fieldbackground=[("readonly", c["surface"])],
            foreground=[("readonly", c["text"])], bordercolor=[("focus", c["focus"])],
        )
        style.configure(
            "Accent.Horizontal.TProgressbar", troughcolor=c["surface-alt"],
            background=c["accent"], bordercolor=c["border"],
            lightcolor=c["accent"], darkcolor=c["accent"],
        )
        style.configure(
            "TScrollbar", background=c["surface-alt"],
            troughcolor=c["background"], arrowcolor=c["muted"],
            bordercolor=c["border"],
        )

    def _apply_theme(self, theme):
        if theme not in THEMES:
            return
        self.theme = theme
        self.theme_menu.set(theme)
        dark = _system_dark(self.root) if theme == "System" else theme == "Dark"
        if dark == self.dark:
            return
        self.dark = dark
        self.colors = palette(dark)
        self._apply_ttk_style()
        c = self.colors
        self.root.configure(bg=c["background"])
        for widget, options in self._classic_roles:
            widget.configure(**{key: c[role] for key, role in options.items()})
        self._style_log_tags()
        self._draw_drop_border()

    def _styled(self, widget, **roles):
        self._classic_roles.append((widget, roles))
        widget.configure(**{key: self.colors[role] for key, role in roles.items()})
        return widget

    def _frame(self, parent, **kwargs):
        return self._styled(tk.Frame(parent, **kwargs), bg="background")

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

    def _label(self, parent, text, size=TYPE_SIZE["caption"], role="muted", weight="normal", **kwargs):
        label = tk.Label(parent, text=text, font=_ui_font(size, weight), anchor="w", **kwargs)
        return self._styled(label, bg="background", fg=role)

    def _build_title(self):
        frame = self._frame(self.root, padx=S24, pady=S16)
        frame.grid(row=0, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        self._label(frame, "MD Converter", TYPE_SIZE["heading"], "text", "bold").grid(row=0, column=0, sticky="w")
        self._label(frame, "Convert documents to Markdown").grid(row=1, column=0, sticky="w", pady=(S4, 0))
        theme = self._frame(frame)
        theme.grid(row=0, column=1, rowspan=2, sticky="e")
        self._label(theme, "Theme").pack(side="left", padx=(0, S8))
        self.theme_menu = ttk.Combobox(theme, values=THEMES, state="readonly", width=9, takefocus=True,
                                       style="Studio.TCombobox", font=_ui_font(TYPE_SIZE["control"]))
        self.theme_menu.set(self.theme)
        self.theme_menu.pack(side="left")
        self.theme_menu.bind("<<ComboboxSelected>>", lambda _: self._apply_theme(self.theme_menu.get()))

    def _build_drop_zone(self):
        outer = self._frame(self.root, padx=S24, pady=S4)
        outer.grid(row=1, column=0, sticky="ew")
        outer.columnconfigure(0, weight=1)
        self.drop_canvas = tk.Canvas(
            outer, height=62, highlightthickness=2, cursor="hand2", takefocus=True,
        )
        self._styled(self.drop_canvas, bg="surface", highlightbackground="background", highlightcolor="focus")
        self.drop_canvas.grid(row=0, column=0, sticky="ew", pady=(0, S4))
        self.drop_canvas.bind("<Configure>", self._draw_drop_border)
        for event in ("<Button-1>", "<Return>", "<space>"):
            self.drop_canvas.bind(event, lambda _: self._select_files())

        if DND_AVAILABLE:
            self._drop_text = "Drop files here or choose files"
            self.drop_canvas.drop_target_register(DND_FILES)
            self.drop_canvas.dnd_bind("<<Drop>>", self._on_drop)
        else:
            self._drop_text = "Choose files"

        actions = self._frame(outer)
        actions.grid(row=1, column=0, sticky="w", pady=(S4, 0))
        ttk.Button(actions, text="Select Files", command=self._select_files).pack(side="left", padx=(0, S8))
        ttk.Button(actions, text="Select Folder", command=self._select_folder).pack(side="left")

    def _draw_drop_border(self, event=None):
        c = self.drop_canvas
        c.delete("all")
        w, h = c.winfo_width(), c.winfo_height()
        if w < 8 or h < 8:
            return
        c.create_rectangle(4, 4, w - 4, h - 4, outline=self.colors["field-border"], dash=(6, 4))
        c.create_text(w // 2, h // 2, text=self._drop_text, fill=self.colors["text"],
                      font=_ui_font(TYPE_SIZE["body"]), justify="center")

    def _build_file_list(self):
        frame = self._frame(self.root, padx=S24, pady=S8)
        frame.grid(row=2, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        self._label(frame, "Queued files", size=TYPE_SIZE["body"], role="text", weight="bold").grid(row=0, column=0, sticky="w")
        body = self._frame(frame)
        body.grid(row=1, column=0, sticky="nsew", pady=(S4, 0))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        scrollbar = ttk.Scrollbar(body, orient="vertical")
        self.file_listbox = tk.Listbox(
            body, yscrollcommand=scrollbar.set, selectmode="extended",
            font=_ui_font(TYPE_SIZE["control"]), activestyle="none", relief="flat", borderwidth=0,
            highlightthickness=1, height=4,
        )
        self._styled(self.file_listbox, bg="surface", fg="text", selectbackground="accent-soft",
                     selectforeground="text", highlightbackground="field-border", highlightcolor="focus")
        scrollbar.config(command=self.file_listbox.yview)
        self.file_listbox.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

    def _build_progress(self):
        frame = self._frame(self.root, padx=S24, pady=S4)
        frame.grid(row=3, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)
        self.status_label = self._label(frame, "Ready", role="text")
        self.status_label.grid(row=0, column=0, sticky="ew", pady=(0, S4))
        self.status_label.bind("<Configure>", lambda event: self.status_label.configure(wraplength=event.width))
        self.progress_bar = ttk.Progressbar(
            frame, style="Accent.Horizontal.TProgressbar", mode="determinate", maximum=100,
        )
        self.progress_bar.grid(row=1, column=0, sticky="ew")

    def _build_log(self):
        frame = self._frame(self.root, padx=S24, pady=S8)
        frame.grid(row=4, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        self._label(frame, "Conversion log", size=TYPE_SIZE["body"], role="text", weight="bold").grid(row=0, column=0, sticky="w")
        body = self._frame(frame)
        body.grid(row=1, column=0, sticky="nsew", pady=(S4, 0))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        scrollbar = ttk.Scrollbar(body, orient="vertical")
        self.log_text = tk.Text(
            body, state="disabled", yscrollcommand=scrollbar.set, font=_ui_font(TYPE_SIZE["control"]),
            relief="flat", borderwidth=0, highlightthickness=1, height=5,
            padx=S8, pady=S4, wrap="word",
        )
        self._styled(self.log_text, bg="surface", fg="text", insertbackground="text",
                     highlightbackground="field-border", highlightcolor="focus")
        scrollbar.config(command=self.log_text.yview)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        self._style_log_tags()

    def _style_log_tags(self):
        c = self.colors
        for tag, color in {
            "ok": c["success"], "warn": "#e3b25a" if self.dark else "#775100",
            "error": c["danger"], "info": c["text"],
        }.items():
            self.log_text.tag_config(tag, foreground=color)

    def _build_bottom_bar(self):
        frame = self._frame(self.root, padx=S24, pady=S12)
        frame.grid(row=5, column=0, sticky="ew")
        ttk.Button(frame, text="Clear List", command=self._clear_list).pack(side="left")
        self.convert_btn = ttk.Button(
            frame, text="Convert All", style="Convert.TButton", command=self._start_conversion,
        )
        self.convert_btn.pack(side="right")
        ttk.Button(frame, text="Open Output Folder", command=self._open_output_folder).pack(
            side="right", padx=(0, S8)
        )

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
                reason = warning or "no extractable text layer"
                self._log(
                    f"⚠️  {path.name} → skipped: {reason}",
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

    _apply_app_icon(root)

    MDConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
