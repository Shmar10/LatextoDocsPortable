# latextodocx_portable.py
# Portable LaTeX → DOCX (for Google Docs) converter with menu bar + batch mode
# Runs from a USB drive. Stores settings in config.json beside the .exe/.py.
# Requirements: Python 3.9+, Pandoc 3.x (pandoc.exe) either on PATH or in ./pandoc/

import os
import re
import sys
import json
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

APP_TITLE = "LaTeX → Google Docs (via .docx) Converter — Portable"
CONFIG_NAME = "config.json"

# ---------- Helpers: app paths & config ----------
def app_base_dir() -> str:
    # For PyInstaller onefile exe, sys.executable is the deployed exe path
    # For normal Python, use this file’s folder
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        # exe is the deployed path on disk (what we want for portable config/pandoc)
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR = app_base_dir()
CONFIG_PATH = os.path.join(BASE_DIR, CONFIG_NAME)

def load_config():
    default = {
        "default_folder": BASE_DIR,
        "promote_inline_to_display": True,
        "window_state": "zoomed"  # or "normal"
    }
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            default.update(data or {})
    except Exception:
        pass
    return default

def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception as e:
        messagebox.showwarning("Warning", f"Could not save config: {e}")

CONFIG = load_config()

# ---------- Pandoc detection ----------
def find_pandoc() -> str | None:
    # 1) Look for ./pandoc/pandoc.exe beside the app (USB portable)
    local = os.path.join(BASE_DIR, "pandoc", "pandoc.exe")
    if os.path.isfile(local):
        return local

    # 2) On PATH
    try:
        out = subprocess.run(["where", "pandoc"], capture_output=True, text=True, shell=True)
        if out.returncode == 0:
            # first line is full path
            path = out.stdout.strip().splitlines()[0].strip('"')
            if os.path.isfile(path):
                return path
    except Exception:
        pass

    return None

PANDOC_PATH = find_pandoc()

# ---------- LaTeX pre-processing ----------
INLINE_RE = re.compile(r"\$(.+?)\$", flags=re.DOTALL)  # non-greedy, single $…$ spans

def promote_inline_to_display(tex: str, length_threshold: int = 32) -> str:
    """
    Convert long inline $...$ to display blocks:
      $ long or complex stuff $  ->  \n\[ ... \]\n
    Heuristics: length >= threshold OR contains '\\frac' OR '\\begin' OR '\\sum' etc.
    """
    def needs_display(content: str) -> bool:
        c = content.strip()
        if len(c) >= length_threshold:
            return True
        heavy = ("\\frac", "\\begin", "\\sum", "\\int", "\\lim", "\\aligned", "\\matrix")
        return any(h in c for h in heavy)

    # Replace from end to start to keep indices valid
    pieces = []
    last = 0
    for m in INLINE_RE.finditer(tex):
        pieces.append(tex[last:m.start()])
        inner = m.group(1)
        if needs_display(inner):
            # ensure blank lines around display for Word/Google Docs cleanliness
            pieces.append("\n[[]]\n".replace("[[]]", f"\\[\n{inner.strip()}\n\\]"))
        else:
            pieces.append(m.group(0))  # keep as inline
        last = m.end()
    pieces.append(tex[last:])
    return "".join(pieces)

# ---------- Conversion logic ----------
def suggest_output_name(text: str) -> str:
    # First non-empty line, sanitized; else timestamp
    first = ""
    for line in text.splitlines():
        if line.strip():
            first = line.strip()
            break
    if not first:
        return "latex_output"
    # strip common LaTeX markup
    first = re.sub(r"\\(section|subsection|title)\*?\{([^}]*)\}", r"\2", first)
    first = re.sub(r"[\\{}#%^~$]", "", first)
    first = re.sub(r"\s+", "_", first).strip("_")
    if not first:
        first = "latex_output"
    return first[:64]

def run_pandoc(latex_text: str, out_docx_path: str) -> tuple[bool, str]:
    if not PANDOC_PATH:
        return False, ("Pandoc not found.\n\n"
                       "Place pandoc.exe in a folder named 'pandoc' beside this app, "
                       "or install Pandoc and ensure it’s on PATH.")
    try:
        proc = subprocess.run(
            [PANDOC_PATH, "-f", "latex", "-t", "docx", "--standalone", "-o", out_docx_path],
            input=latex_text,
            text=True,
            capture_output=True
        )
        if proc.returncode != 0:
            return False, proc.stderr.strip() or "Pandoc error"
        return True, out_docx_path
    except Exception as e:
        return False, str(e)

# ---------- GUI ----------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1200x800")

        # Maximize window (Windows-friendly)
        try:
            self.state("zoomed")
        except Exception:
            try:
                self.attributes("-zoomed", True)
            except Exception:
                pass

        self.default_folder = CONFIG.get("default_folder", BASE_DIR)
        self.promote_flag = tk.BooleanVar(value=CONFIG.get("promote_inline_to_display", True))
        self.last_output_dir = self.default_folder
        self.last_saved_path = None

        self._build_widgets()
        self._build_menu()
        self._update_status("Ready.")

    # ----- UI construction -----
    def _build_widgets(self):
        top_note = ttk.Label(
            self, text="Paste LaTeX below. Use \\[ ... \\] for display math (no $$).",
            anchor="w"
        )
        top_note.pack(fill="x", padx=6, pady=(6, 2))

        self.text = tk.Text(self, wrap="word", undo=True, font=("Consolas", 11))
        self.text.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        btns = ttk.Frame(self)
        btns.pack(side="bottom", fill="x", padx=6, pady=4)

        self.btn_convert_choose = ttk.Button(btns, text="Convert → Choose Folder",
                                             command=self.convert_choose_folder)
        self.btn_convert_choose.pack(side="left", padx=(0, 6))

        self.btn_convert_default = ttk.Button(btns, text="Convert → Default Folder",
                                              command=self.convert_default_folder)
        self.btn_convert_default.pack(side="left", padx=(0, 6))

        self.btn_set_default = ttk.Button(btns, text="Set Default Folder...",
                                          command=self.set_default_folder)
        self.btn_set_default.pack(side="left", padx=(0, 6))

        self.btn_open_output = ttk.Button(btns, text="Open Output Folder",
                                          command=self.open_output_folder)
        self.btn_open_output.pack(side="left", padx=(0, 6))

        self.btn_clear = ttk.Button(btns, text="Clear", command=self.clear_text)
        self.btn_clear.pack(side="left", padx=(0, 6))

        self.chk_promote = ttk.Checkbutton(
            btns, text="Promote long inline $…$ to display (prevents overflow)",
            variable=self.promote_flag)
        self.chk_promote.pack(side="left", padx=10)

        self.status = ttk.Label(self, text="", anchor="w", relief="sunken")
        self.status.pack(side="bottom", fill="x")

        # Seed text (optional)
        if not self.text.get("1.0", "end-1c").strip():
            self.text.insert("1.0",
                "% Paste LaTeX here. Minimal example:\n"
                "\\section{Intro}\n"
                "Inline math: \\(a^2 + b^2 = c^2\\).\n\n"
                "Display math:\n"
                "\\[\n"
                "\\int_0^1 x^2\\,dx = \\frac{1}{3}.\n"
                "\\]\n"
            )

    def _build_menu(self):
        mbar = tk.Menu(self)

        # File
        m_file = tk.Menu(mbar, tearoff=False)
        m_file.add_command(label="Open LaTeX File...", command=self.open_tex_file)
        m_file.add_command(label="Save LaTeX File As...", command=self.save_tex_as)
        m_file.add_separator()
        m_file.add_command(label="Exit", command=self.quit_app)
        mbar.add_cascade(label="File", menu=m_file)

        # Convert
        m_conv = tk.Menu(mbar, tearoff=False)
        m_conv.add_command(label="Convert → Choose Folder", command=self.convert_choose_folder)
        m_conv.add_command(label="Convert → Default Folder", command=self.convert_default_folder)
        m_conv.add_separator()
        m_conv.add_command(label="Batch: Convert All .tex in Folder...", command=self.batch_convert_folder)
        m_conv.add_separator()
        m_conv.add_command(label="Copy Last Output Path", command=self.copy_last_output_path)
        mbar.add_cascade(label="Convert", menu=m_conv)

        # Settings
        m_set = tk.Menu(mbar, tearoff=False)
        m_set.add_command(label="Set Default Folder...", command=self.set_default_folder)
        m_set.add_checkbutton(label="Promote long inline $…$ to display",
                              variable=self.promote_flag, onvalue=True, offvalue=False)
        mbar.add_cascade(label="Settings", menu=m_set)

        # Help
        m_help = tk.Menu(mbar, tearoff=False)
        m_help.add_command(label="About", command=self.show_about)
        mbar.add_cascade(label="Help", menu=m_help)

        self.config(menu=mbar)

    # ----- Menu handlers -----
    def open_tex_file(self):
        path = filedialog.askopenfilename(
            title="Open LaTeX file", filetypes=[("LaTeX", "*.tex"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            self.text.delete("1.0", "end")
            self.text.insert("1.0", content)
            self.last_saved_path = path
            self._update_status(f"Loaded: {path}")
        except Exception as e:
            messagebox.showerror("Error", f"Could not open file:\n{e}")

    def save_tex_as(self):
        path = filedialog.asksaveasfilename(
            title="Save LaTeX file as...", defaultextension=".tex",
            filetypes=[("LaTeX", "*.tex")]
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.text.get("1.0", "end-1c"))
            self.last_saved_path = path
            self._update_status(f"Saved: {path}")
        except Exception as e:
            messagebox.showerror("Error", f"Could not save file:\n{e}")

    def quit_app(self):
        CONFIG["default_folder"] = self.default_folder
        CONFIG["promote_inline_to_display"] = bool(self.promote_flag.get())
        save_config(CONFIG)
        self.destroy()

    # ----- Buttons / actions -----
    def clear_text(self):
        self.text.delete("1.0", "end")
        self._update_status("Cleared.")

    def open_output_folder(self):
        folder = self.last_output_dir if os.path.isdir(self.last_output_dir) else self.default_folder
        try:
            os.startfile(folder)  # Windows
        except Exception as e:
            messagebox.showwarning("Open Folder", f"Unable to open folder:\n{e}")

    def set_default_folder(self):
        folder = filedialog.askdirectory(title="Choose default output folder")
        if not folder:
            return
        self.default_folder = folder
        CONFIG["default_folder"] = folder
        save_config(CONFIG)
        self._update_status(f"Default folder set: {folder}")

    def convert_choose_folder(self):
        out_dir = filedialog.askdirectory(title="Choose output folder")
        if not out_dir:
            return
        self._convert(out_dir)

    def convert_default_folder(self):
        if not self.default_folder or not os.path.isdir(self.default_folder):
            messagebox.showinfo("Default Folder", "No default folder set. Choose one now.")
            self.set_default_folder()
            if not self.default_folder:
                return
        self._convert(self.default_folder)

    def copy_last_output_path(self):
        path = getattr(self, "_last_output_docx", None)
        if not path:
            messagebox.showinfo("Copy Path", "No output yet.")
            return
        self.clipboard_clear()
        self.clipboard_append(path)
        self._update_status("Copied output path to clipboard.")

    def _convert(self, out_dir: str):
        if not PANDOC_PATH:
            messagebox.showerror("Pandoc not found",
                                 "Place pandoc.exe in ./pandoc/ beside this app or install Pandoc and add to PATH.")
            return

        latex_text = self.text.get("1.0", "end-1c")
        if not latex_text.strip():
            messagebox.showinfo("No content", "There is no LaTeX to convert.")
            return

        if self.promote_flag.get():
            latex_text = promote_inline_to_display(latex_text)

        name = suggest_output_name(latex_text)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_docx = os.path.join(out_dir, f"{name}_{ts}.docx")

        self._update_status("Converting with Pandoc…")
        ok, msg = run_pandoc(latex_text, out_docx)
        if ok:
            self.last_output_dir = out_dir
            self._last_output_docx = out_docx
            self._update_status(f"Done: {out_docx}")
        else:
            messagebox.showerror("Conversion error", msg)
            self._update_status("Error during conversion.")

    def batch_convert_folder(self):
        if not PANDOC_PATH:
            messagebox.showerror("Pandoc not found",
                                 "Place pandoc.exe in ./pandoc/ beside this app or install Pandoc and add to PATH.")
            return

        in_dir = filedialog.askdirectory(title="Select folder containing .tex files")
        if not in_dir:
            return
        out_dir = filedialog.askdirectory(title="Select output folder for DOCX")
        if not out_dir:
            return

        count_ok, count_err = 0, 0
        for fname in os.listdir(in_dir):
            if not fname.lower().endswith(".tex"):
                continue
            path = os.path.join(in_dir, fname)
            try:
                with open(path, "r", encoding="utf-8") as f:
                    content = f.read()
                if self.promote_flag.get():
                    content = promote_inline_to_display(content)
                base = os.path.splitext(fname)[0]
                out_docx = os.path.join(out_dir, f"{base}.docx")
                ok, msg = run_pandoc(content, out_docx)
                if ok:
                    count_ok += 1
                else:
                    count_err += 1
            except Exception:
                count_err += 1

        self.last_output_dir = out_dir
        self._update_status(f"Batch complete — OK: {count_ok}, Errors: {count_err}")
        messagebox.showinfo("Batch complete", f"Converted: {count_ok}\nErrors: {count_err}")

    def show_about(self):
        txt = (
            f"{APP_TITLE}\n"
            "Portable Tkinter front-end for Pandoc.\n\n"
            "Usage tips:\n"
            " • Use \\[ ... \\] for display math (no $$).\n"
            " • Settings are saved in config.json (portable).\n"
            " • Put pandoc.exe in a folder named 'pandoc' beside this app for offline use."
        )
        messagebox.showinfo("About", txt)

    def _update_status(self, msg: str):
        path = self.default_folder if self.default_folder else "(not set)"
        self.status.config(text=f"Default folder: {path}   |   {msg}")

if __name__ == "__main__":
    if not PANDOC_PATH:
        # Friendly heads-up right away, but still open the UI
        print("NOTE: Pandoc not found. Place pandoc.exe in ./pandoc/ beside this app or install Pandoc and put on PATH.")
    app = App()
    app.mainloop()
