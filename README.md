# MD Converter

A cross-platform desktop application that converts various document formats to Markdown (`.md`) files.

---

## Requirements

- **Python 3.8+**
- Works on Windows and macOS (and Linux)

---

## Installation

```bash
pip install -r requirements.txt
```

> **Note (Windows — drag & drop):** If `tkinterdnd2` fails to install normally, try:
> ```bash
> pip install tkinterdnd2 --extra-index-url https://pypi.org/simple
> ```
> Drag-and-drop is optional; the app works fully without it via the **Select Files** button.

---

## Running the App

```bash
python converter.py
```

---

## Building a Standalone Executable

Run the build script **on the target platform** (PyInstaller produces platform-specific binaries):

```bash
python build.py
```

| Platform | Output |
|----------|--------|
| Windows  | `dist/MDConverter.exe` |
| macOS    | `dist/MDConverter.app` |
| Linux    | `dist/MDConverter` |

> **Important:** You must run `python build.py` separately on each target platform.
> A Windows machine produces the `.exe`; a Mac produces the `.app`.

---

## Supported Formats

| Extension | Format | Library Used |
|-----------|--------|--------------|
| `.docx`   | Microsoft Word | `python-docx` |
| `.txt`    | Plain Text | built-in |
| `.html` / `.htm` | HTML | `html2text` |
| `.rtf`    | Rich Text Format | `striprtf` |
| `.odt`    | OpenDocument Text | `odfpy` |
| `.pdf`    | PDF (text-based) | `pdfminer.six` |
| `.epub`   | E-Book | `ebooklib` + `html2text` |
| `.csv`    | Comma-Separated Values | `pandas` |
| `.xlsx`   | Microsoft Excel (first sheet) | `openpyxl` |

> **PDF note:** Only text-based PDFs are supported. Scanned/image-only PDFs (no extractable text layer) are **skipped** — no `.md` file is created and a ⚠️ warning is shown in the log.

---

## Output Folder Structure

For every converted file, the Markdown output is saved in a `MarkDown` subfolder **inside the same directory as the source file**:

```
/documents/
├── report.docx          ← input
├── data.xlsx            ← input
└── MarkDown/
    ├── report.md        ← output
    └── data.md          ← output
```

- The `MarkDown` folder is created automatically if it does not exist.
- If a file with the same name already exists, a numeric suffix is added:  
  `report.md` → `report_1.md` → `report_2.md` …

---

## Using the App

1. **Drag & drop** files onto the drop zone, **or** use the buttons below it.
2. **Select Files** — pick individual files via a file dialog.  
   **Select Folder** — scan a folder (top-level only) and add all supported files it contains.
3. The file list shows all queued items.
4. Click **Convert All** to start.
5. Watch the progress bar and log area for status updates (✅ success, ⚠️ warnings, ❌ errors).
6. Click **Open Output Folder** to view the results in your file explorer.
7. Use **Clear List** to start fresh.

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| `tkinterdnd2` import error | `pip install tkinterdnd2 --extra-index-url https://pypi.org/simple` |
| PDF skipped with ⚠️ warning | PDF is likely scanned (image-only); no `.md` file is written |
| `No module named 'docx'` | Run `pip install python-docx` |
| App window doesn't open | Ensure `tkinter` is installed — on Linux: `sudo apt install python3-tk` |
| PyInstaller build fails | Make sure all dependencies are installed: `pip install -r requirements.txt` |

## Интерфейс «Студия» (0.1.1)

В режиме **Theme** можно выбрать **System**, **Light** или **Dark** без сброса очереди и журнала. Начальная тема следует за системой. Кнопки и основной текст используют компактные размеры «Студии»; формат Markdown не изменился.

Проверка с временными тестовыми данными: `python tests/check_studio.py`.
Для сборки без замены рабочего пакета запустите `python build.py --output-dir <выходная-папка> --work-dir <временная-папка>`.
