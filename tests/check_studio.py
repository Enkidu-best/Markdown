"""Model-free UI smoke test. Run with the project's desktop Python."""
from pathlib import Path
import sys
import tempfile
import tkinter as tk
from tkinter import ttk

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import converter as md


def main():
    with tempfile.TemporaryDirectory(prefix="md-studio-test-") as directory:
        sandbox = Path(directory)
        txt = sandbox / "example.txt"
        txt.write_text("Студия / smoke\n", encoding="utf-8")
        unsupported = sandbox / "unsupported.ini"
        unsupported.write_text("x", encoding="utf-8")
        assert md.convert_file(sandbox / "missing.txt") == ("not_found", None)
        assert md.convert_file(unsupported) == ("unsupported", None)
        root = md.TkinterDnD.Tk() if md.DND_AVAILABLE else tk.Tk()
        root.withdraw()
        original = md.messagebox.showinfo
        try:
            app = md.MDConverterApp(root)
            app._add_files([txt, txt])
            app._append_log("before theme adjustment", "info")
            for theme in ("Light", "Dark", "System"):
                app._apply_theme(theme)
                root.update_idletasks()
                colors = md.palette(app.dark)
                assert root["bg"] == colors["background"]
                assert app.file_listbox["bg"] == colors["surface"]
                assert app.drop_canvas["highlightcolor"] == colors["focus"]
                assert ttk.Style(root).lookup("Convert.TButton", "background") == colors["accent"]
                assert int(app.drop_canvas["takefocus"]) == 1
                assert app.theme_menu.get() == theme and len(app.queued_files) == app.file_listbox.size() == 1
                assert "before theme adjustment" in app.log_text.get("1.0", "end")
            result = []

            def on_result(_title, msg):
                result.append(msg)
                root.after(100, root.quit)

            md.messagebox.showinfo = on_result
            root.after(50, app._start_conversion)
            root.after(5000, root.quit)
            root.mainloop()
            out = sandbox / "MarkDown/example.md"
            assert out.read_text() == "Студия / smoke\n" and "1 succeeded" in result[0]
            assert app.status_label["text"] == "Done" and app.progress_bar["value"] == 100
            app._clear_list()
            root.update()
            assert not app.file_listbox.size()
            assert md.convert_file(txt) == ("ok", None) and (out.parent / "example_1.md").exists()
        finally:
            md.messagebox.showinfo = original
            root.destroy()
    print("MD Converter Studio smoke passed: 3 modes, focus, queue, conversion, output and clear")


if __name__ == "__main__":
    main()
