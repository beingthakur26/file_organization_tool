#!/usr/bin/env python3
"""
File Organizer Pro v2.0
A powerful file organization tool with AI capabilities powered by Google Gemini.
"""

import os
import shutil
import json
import hashlib
import threading
import time
import re
import queue
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext

# ================================================================
# OPTIONAL IMPORTS (graceful degradation if not installed)
# ================================================================
try:
    from google import genai as _genai
    GEMINI_AVAILABLE = True
except ImportError:
    GEMINI_AVAILABLE = False

try:
    import fitz  # PyMuPDF
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    import docx  # python-docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
    WATCHDOG_AVAILABLE = True
except ImportError:
    WATCHDOG_AVAILABLE = False

# ================================================================
# CONSTANTS
# ================================================================
APP_VERSION = "2.0"
UNDO_LOG_FILE = Path(__file__).parent / "undo_log.json"
SETTINGS_FILE = Path(__file__).parent / "settings.json"

FILE_CATEGORIES = {
    "Images":    [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".svg", ".webp", ".ico", ".tiff", ".raw"],
    "Documents": [".pdf", ".docx", ".doc", ".txt", ".pptx", ".xlsx", ".xls", ".odt", ".rtf", ".csv", ".md"],
    "Videos":    [".mp4", ".mkv", ".flv", ".avi", ".mov", ".wmv", ".webm", ".m4v"],
    "Music":     [".mp3", ".wav", ".aac", ".flac", ".ogg", ".wma", ".m4a"],
    "Archives":  [".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz"],
    "Programs":  [".exe", ".msi", ".apk", ".dmg", ".pkg"],
    "Code":      [".py", ".js", ".ts", ".html", ".css", ".java", ".cpp", ".c", ".h",
                  ".json", ".xml", ".yaml", ".yml", ".sh", ".bat", ".ps1", ".rb",
                  ".go", ".rs", ".php", ".swift", ".kt"],
    "Fonts":     [".ttf", ".otf", ".woff", ".woff2"],
    "Others":    [],
}

CONTENT_CATEGORIES = {
    "Invoices":  ["invoice", "receipt", "bill", "payment", "total amount", "due date", "tax"],
    "Reports":   ["report", "summary", "analysis", "findings", "conclusion", "recommendation"],
    "Notes":     ["note", "meeting", "minutes", "agenda", "todo", "reminder"],
    "Resumes":   ["resume", "curriculum vitae", "cv", "work experience", "education", "skills"],
    "Contracts": ["contract", "agreement", "terms and conditions", "signed", "party"],
    "Research":  ["research", "abstract", "methodology", "hypothesis", "experiment", "results"],
}

BLOCKED_FOLDERS = [
    "C:\\", "C:\\Windows", "C:\\Program Files",
    "C:\\Program Files (x86)", "C:\\Users",
]

# ================================================================
# THEME COLORS
# ================================================================
DARK = {
    "bg":                  "#0d1117",
    "sidebar":             "#161b22",
    "card":                "#21262d",
    "border":              "#30363d",
    "accent":              "#58a6ff",
    "accent_hover":        "#79b8ff",
    "success":             "#3fb950",
    "danger":              "#f85149",
    "warning":             "#d29922",
    "text":                "#e6edf3",
    "text_muted":          "#8b949e",
    "input_bg":            "#0d1117",
    "button_primary":      "#238636",
    "button_primary_hover":"#2ea043",
    "sidebar_active":      "#1f6feb",
    "purple":              "#6f42c1",
    "orange":              "#e3b341",
}

LIGHT = {
    "bg":                  "#ffffff",
    "sidebar":             "#f6f8fa",
    "card":                "#f0f2f4",
    "border":              "#d0d7de",
    "accent":              "#0969da",
    "accent_hover":        "#0860ca",
    "success":             "#1a7f37",
    "danger":              "#cf222e",
    "warning":             "#9a6700",
    "text":                "#1f2328",
    "text_muted":          "#656d76",
    "input_bg":            "#ffffff",
    "button_primary":      "#1f883d",
    "button_primary_hover":"#1c7f38",
    "sidebar_active":      "#0969da",
    "purple":              "#8250df",
    "orange":              "#953800",
}

# ================================================================
# SETTINGS PERSISTENCE
# ================================================================
def load_settings():
    if SETTINGS_FILE.exists():
        try:
            with open(SETTINGS_FILE, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return {"api_key": "", "theme": "dark"}

def save_settings(settings):
    with open(SETTINGS_FILE, "w") as f:
        json.dump(settings, f, indent=2)

# ================================================================
# UNDO LOG
# ================================================================
def load_undo_log():
    if UNDO_LOG_FILE.exists():
        try:
            with open(UNDO_LOG_FILE, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return []

def save_undo_log(log):
    with open(UNDO_LOG_FILE, "w") as f:
        json.dump(log, f, indent=2)

def log_move(original, destination):
    log = load_undo_log()
    log.append({
        "time": datetime.now().isoformat(),
        "from": str(original),
        "to":   str(destination),
    })
    save_undo_log(log)

# ================================================================
# SAFETY
# ================================================================
def is_safe_path(path):
    norm = os.path.normpath(path).lower()
    for b in BLOCKED_FOLDERS:
        if norm == os.path.normpath(b).lower():
            return False
    return True

# ================================================================
# TEXT EXTRACTION
# ================================================================
def extract_text(file_path, max_chars=3000):
    """Extract readable text from TXT, PDF, DOCX, CSV, MD."""
    ext = Path(file_path).suffix.lower()
    try:
        if ext in (".txt", ".md", ".csv"):
            with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                return f.read()[:max_chars]
        elif ext == ".pdf" and PDF_AVAILABLE:
            doc = fitz.open(file_path)
            text = "".join(page.get_text() for page in doc[:5])
            doc.close()
            return text[:max_chars]
        elif ext == ".docx" and DOCX_AVAILABLE:
            d = docx.Document(file_path)
            return " ".join(p.text for p in d.paragraphs)[:max_chars]
    except Exception:
        pass
    return ""

# ================================================================
# AI INTEGRATION — Google Gemini
# ================================================================
_gemini_client = None
GEMINI_MODEL = "gemini-2.0-flash"

def init_gemini(api_key):
    global _gemini_client
    if not GEMINI_AVAILABLE or not api_key:
        return False
    try:
        client = _genai.Client(api_key=api_key)
        # Lightweight validation: list available models (no token usage)
        models = [m.name for m in client.models.list()]
        # Find a usable flash model
        global GEMINI_MODEL
        preferred = ["gemini-2.0-flash", "gemini-1.5-flash", "gemini-1.5-flash-latest"]
        for name in preferred:
            matches = [m for m in models if name in m]
            if matches:
                GEMINI_MODEL = matches[0]
                break
        _gemini_client = client
        return True
    except Exception as ex:
        print(f"[Gemini init error] {ex}")
        _gemini_client = None
        return False

def ai_categorize_file(filename, content):
    """Ask Gemini for a folder category name."""
    if not _gemini_client:
        return "Others"
    prompt = (
        "You are a file organizer AI. Suggest a single short folder category (1–3 words) "
        "for the file below. Common examples: Invoices, Reports, Notes, Resumes, "
        "Code Projects, Study Notes, Personal, Research, Contracts, Templates, Others. "
        "You may suggest any fitting category.\n\n"
        f"Filename: {filename}\n"
        f"Content preview: {content[:800] if content else 'No readable content'}\n\n"
        "Reply with ONLY the category name. No explanation."
    )
    try:
        resp = _gemini_client.models.generate_content(
            model="gemini-2.0-flash", contents=prompt)
        cat = resp.text.strip().strip("\"'")
        cat = re.sub(r'[<>:"/\\|?*]', '', cat)[:50]
        return cat if cat else "Others"
    except Exception:
        return "Others"

def ai_suggest_filename(filename, content):
    """Ask Gemini for a better filename."""
    if not _gemini_client:
        return filename
    ext = Path(filename).suffix
    prompt = (
        "Suggest a better, descriptive filename for this file. "
        "Rules: keep the same extension, use underscores instead of spaces, "
        "max 50 characters (excluding extension), no special characters except _ and -.\n\n"
        f"Original filename: {filename}\n"
        f"Content preview: {content[:500] if content else 'No readable content'}\n\n"
        "Reply with ONLY the new filename (with extension). Example: quarterly_sales_report_2024.pdf"
    )
    try:
        resp = _gemini_client.models.generate_content(
            model="gemini-2.0-flash", contents=prompt)
        new_name = resp.text.strip().strip("\"'")
        new_name = re.sub(r'[<>:"/\\|?*]', '', new_name)
        if not new_name.lower().endswith(ext.lower()):
            new_name = Path(new_name).stem + ext
        return new_name if new_name else filename
    except Exception:
        return filename

# ================================================================
# CORE ORGANIZING FUNCTIONS
# ================================================================
def _safe_move(src, dst, do_log=True):
    """Move file, handling name collisions."""
    # If destination exists, add a counter suffix
    if os.path.exists(dst):
        base = Path(dst).stem
        suffix = Path(dst).suffix
        parent = Path(dst).parent
        counter = 1
        while os.path.exists(dst):
            dst = str(parent / f"{base}_{counter}{suffix}")
            counter += 1
    shutil.move(src, dst)
    if do_log:
        log_move(src, dst)
    return dst

def organise_by_extension(folder_path, progress_cb=None):
    stats = {"moved": 0, "categories": set(), "errors": []}
    files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
    for i, filename in enumerate(files):
        if progress_cb:
            progress_cb(i + 1, len(files), filename)
        src = os.path.join(folder_path, filename)
        moved = False
        for category, exts in FILE_CATEGORIES.items():
            if category == "Others":
                continue
            if any(filename.lower().endswith(e) for e in exts):
                cat_path = os.path.join(folder_path, category)
                os.makedirs(cat_path, exist_ok=True)
                try:
                    _safe_move(src, os.path.join(cat_path, filename))
                    stats["moved"] += 1
                    stats["categories"].add(category)
                    moved = True
                except Exception as e:
                    stats["errors"].append(str(e))
                break
        if not moved:
            other = os.path.join(folder_path, "Others")
            os.makedirs(other, exist_ok=True)
            try:
                _safe_move(src, os.path.join(other, filename))
                stats["moved"] += 1
                stats["categories"].add("Others")
            except Exception as e:
                stats["errors"].append(str(e))
    stats["categories"] = list(stats["categories"])
    return stats

def organise_by_content(folder_path, progress_cb=None):
    stats = {"moved": 0, "categories": set(), "errors": []}
    files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
    for i, filename in enumerate(files):
        if progress_cb:
            progress_cb(i + 1, len(files), filename)
        src = os.path.join(folder_path, filename)
        content = extract_text(src).lower()
        moved = False
        for category, keywords in CONTENT_CATEGORIES.items():
            if any(kw in content for kw in keywords) or any(kw in filename.lower() for kw in keywords):
                cat_path = os.path.join(folder_path, category)
                os.makedirs(cat_path, exist_ok=True)
                try:
                    _safe_move(src, os.path.join(cat_path, filename))
                    stats["moved"] += 1
                    stats["categories"].add(category)
                    moved = True
                except Exception as e:
                    stats["errors"].append(str(e))
                break
        if not moved:
            other = os.path.join(folder_path, "Others_Content")
            os.makedirs(other, exist_ok=True)
            try:
                _safe_move(src, os.path.join(other, filename))
                stats["moved"] += 1
                stats["categories"].add("Others_Content")
            except Exception as e:
                stats["errors"].append(str(e))
    stats["categories"] = list(stats["categories"])
    return stats

def organise_by_ai(folder_path, progress_cb=None):
    if not _gemini_client:
        return {"error": "Gemini API not configured. Please add your API key in Settings."}
    stats = {"moved": 0, "categories": set(), "errors": []}
    files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
    for i, filename in enumerate(files):
        if progress_cb:
            progress_cb(i + 1, len(files), f"AI: {filename}")
        src = os.path.join(folder_path, filename)
        content = extract_text(src)
        try:
            category = ai_categorize_file(filename, content)
            cat_path = os.path.join(folder_path, category)
            os.makedirs(cat_path, exist_ok=True)
            _safe_move(src, os.path.join(cat_path, filename))
            stats["moved"] += 1
            stats["categories"].add(category)
        except Exception as e:
            stats["errors"].append(f"{filename}: {e}")
        time.sleep(0.25)  # polite rate limiting
    stats["categories"] = list(stats["categories"])
    return stats

def organise_by_date(folder_path, progress_cb=None):
    stats = {"moved": 0, "categories": set(), "errors": []}
    files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
    for i, filename in enumerate(files):
        if progress_cb:
            progress_cb(i + 1, len(files), filename)
        src = os.path.join(folder_path, filename)
        try:
            mtime = os.path.getmtime(src)
            dt = datetime.fromtimestamp(mtime)
            folder_name = os.path.join(str(dt.year), dt.strftime("%B"))
            cat_path = os.path.join(folder_path, folder_name)
            os.makedirs(cat_path, exist_ok=True)
            _safe_move(src, os.path.join(cat_path, filename))
            stats["moved"] += 1
            stats["categories"].add(folder_name)
        except Exception as e:
            stats["errors"].append(str(e))
    stats["categories"] = list(stats["categories"])
    return stats

# ================================================================
# DUPLICATE FINDER
# ================================================================
def get_file_hash(path, chunk=8192):
    h = hashlib.md5()
    try:
        with open(path, "rb") as f:
            while chunk_data := f.read(chunk):
                h.update(chunk_data)
        return h.hexdigest()
    except Exception:
        return None

def find_duplicates(folder_path, progress_cb=None):
    hashes = {}
    all_files = [
        os.path.join(root, f)
        for root, _, files in os.walk(folder_path)
        for f in files
    ]
    for i, fp in enumerate(all_files):
        if progress_cb:
            progress_cb(i + 1, len(all_files), os.path.basename(fp))
        h = get_file_hash(fp)
        if h:
            hashes.setdefault(h, []).append(fp)
    return {h: paths for h, paths in hashes.items() if len(paths) > 1}

# ================================================================
# AI RENAME
# ================================================================
def ai_rename_files(folder_path, progress_cb=None):
    if not _gemini_model:
        return {"error": "Gemini API not configured."}
    suggestions = []
    files = [f for f in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, f))]
    for i, filename in enumerate(files):
        if progress_cb:
            progress_cb(i + 1, len(files), filename)
        fp = os.path.join(folder_path, filename)
        content = extract_text(fp)
        new_name = ai_suggest_filename(filename, content)
        if new_name != filename:
            suggestions.append({"old": filename, "new": new_name, "path": fp})
        time.sleep(0.25)
    return suggestions

# ================================================================
# WATCHDOG HANDLER
# ================================================================
if WATCHDOG_AVAILABLE:
    class AutoOrganizerHandler(FileSystemEventHandler):
        def __init__(self, folder_path, log_cb):
            self.folder_path = folder_path
            self.log_cb = log_cb

        def on_created(self, event):
            if event.is_directory:
                return
            time.sleep(1)  # wait for write to finish
            src = event.src_path
            filename = os.path.basename(src)
            if not os.path.exists(src):
                return
            self.log_cb(f"🆕  New file detected: {filename}")
            for category, exts in FILE_CATEGORIES.items():
                if category == "Others":
                    continue
                if any(filename.lower().endswith(e) for e in exts):
                    dest_dir = os.path.join(self.folder_path, category)
                    os.makedirs(dest_dir, exist_ok=True)
                    dest = os.path.join(dest_dir, filename)
                    try:
                        _safe_move(src, dest)
                        self.log_cb(f"✅  Moved {filename}  →  {category}/")
                    except Exception as ex:
                        self.log_cb(f"❌  Error: {ex}")
                    return
            # Others
            dest_dir = os.path.join(self.folder_path, "Others")
            os.makedirs(dest_dir, exist_ok=True)
            try:
                _safe_move(src, os.path.join(dest_dir, filename))
                self.log_cb(f"✅  Moved {filename}  →  Others/")
            except Exception as ex:
                self.log_cb(f"❌  Error: {ex}")

# ================================================================
# MAIN APPLICATION CLASS
# ================================================================
class FileOrganizerApp:

    def __init__(self, root):
        self.root = root
        self.settings = load_settings()
        self.is_dark = (self.settings.get("theme", "dark") == "dark")
        self.C = DARK if self.is_dark else LIGHT
        self.op_queue = queue.Queue()
        self.watch_observer = None
        self._last_btn = None

        # Shared StringVars
        self.current_folder   = tk.StringVar()
        self.stats_folder_var = tk.StringVar()
        self.dupes_folder_var = tk.StringVar()
        self.rename_folder_var = tk.StringVar()
        self.watch_folder_var = tk.StringVar()
        self.api_key_var = tk.StringVar(value=self.settings.get("api_key", ""))

        # Init Gemini if key saved
        if self.settings.get("api_key"):
            init_gemini(self.settings["api_key"])

        self._setup_window()
        self._setup_styles()
        self._build_ui()
        self.root.after(100, self._process_queue)

    # ── Window ────────────────────────────────────────────────
    def _setup_window(self):
        self.root.title(f"File Organizer Pro  v{APP_VERSION}")
        w, h = 1140, 730
        self.root.geometry(f"{w}x{h}")
        self.root.minsize(900, 600)
        self.root.configure(bg=self.C["bg"])
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth()  - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    # ── ttk Styles ────────────────────────────────────────────
    def _setup_styles(self):
        c = self.C
        s = ttk.Style()
        s.theme_use("clam")
        s.configure("TProgressbar",
            background=c["accent"], troughcolor=c["card"], borderwidth=0, thickness=6)
        s.configure("TEntry",
            fieldbackground=c["input_bg"], foreground=c["text"],
            bordercolor=c["border"], insertcolor=c["text"], padding=6)

    # ── Build entire UI ───────────────────────────────────────
    def _build_ui(self):
        c = self.C
        self.root.grid_columnconfigure(1, weight=1)
        self.root.grid_rowconfigure(0, weight=1)

        # ── SIDEBAR ──────────────────────────────────────────
        self.sidebar = tk.Frame(self.root, bg=c["sidebar"], width=220)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        # Logo
        logo = tk.Frame(self.sidebar, bg=c["sidebar"])
        logo.pack(fill="x", padx=15, pady=(22, 5))
        tk.Label(logo, text="📁", bg=c["sidebar"], fg=c["accent"],
                 font=("Segoe UI", 26)).pack(side="left")
        t = tk.Frame(logo, bg=c["sidebar"])
        t.pack(side="left", padx=(10, 0))
        tk.Label(t, text="File Organizer", bg=c["sidebar"], fg=c["text"],
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(t, text=f"Pro  v{APP_VERSION}", bg=c["sidebar"], fg=c["text_muted"],
                 font=("Segoe UI", 8)).pack(anchor="w")

        tk.Frame(self.sidebar, bg=c["border"], height=1).pack(fill="x", padx=12, pady=14)

        # Nav buttons
        self.nav_btns = {}
        nav_items = [
            ("🏠", "Organize",    "home"),
            ("🤖", "AI Organize", "ai"),
            ("📅", "By Date",     "date"),
            ("🔍", "Duplicates",  "dupes"),
            ("🏷️", "AI Rename",   "rename"),
            ("👁️", "Preview",     "preview"),
            ("⏰", "Auto-Watch",  "watch"),
            ("↩️", "Undo",        "undo"),
            ("📊", "Statistics",  "stats"),
            ("⚙️", "Settings",    "settings"),
        ]
        for icon, label, key in nav_items:
            btn = tk.Button(
                self.sidebar,
                text=f"  {icon}  {label}",
                bg=c["sidebar"], fg=c["text"],
                activebackground=c["sidebar_active"], activeforeground="#ffffff",
                font=("Segoe UI", 11), relief="flat",
                anchor="w", padx=15, pady=9, cursor="hand2",
                command=lambda k=key: self.navigate(k),
            )
            btn.pack(fill="x", padx=5, pady=1)
            self.nav_btns[key] = btn

        # Bottom: theme toggle
        tk.Frame(self.sidebar, bg=c["border"], height=1).pack(
            fill="x", padx=12, side="bottom", pady=(0, 5))
        self.theme_btn = tk.Button(
            self.sidebar,
            text="  ☀️  Light Mode" if self.is_dark else "  🌙  Dark Mode",
            bg=c["sidebar"], fg=c["text_muted"],
            activebackground=c["border"], activeforeground=c["text"],
            font=("Segoe UI", 10), relief="flat",
            anchor="w", padx=15, pady=8, cursor="hand2",
            command=self._toggle_theme,
        )
        self.theme_btn.pack(fill="x", padx=5, side="bottom")

        # ── CONTENT AREA ─────────────────────────────────────
        self.content_area = tk.Frame(self.root, bg=c["bg"])
        self.content_area.grid(row=0, column=1, sticky="nsew")
        self.content_area.grid_rowconfigure(1, weight=1)
        self.content_area.grid_columnconfigure(0, weight=1)

        # Shared progress strip (row 0 placeholder; actual pages in row 1)
        prog_strip = tk.Frame(self.content_area, bg=c["bg"], height=42)
        prog_strip.grid(row=0, column=0, sticky="ew", padx=20, pady=(10, 0))
        prog_strip.grid_propagate(False)
        self.progress_var = tk.DoubleVar()
        self.progress_label_var = tk.StringVar(value="")
        tk.Label(prog_strip, textvariable=self.progress_label_var,
                 bg=c["bg"], fg=c["text_muted"], font=("Segoe UI", 9),
                 anchor="w").pack(fill="x")
        ttk.Progressbar(prog_strip, variable=self.progress_var,
                        maximum=100).pack(fill="x", pady=(3, 0))

        # Status bar (row 2)
        status = tk.Frame(self.content_area, bg=c["border"], height=28)
        status.grid(row=2, column=0, sticky="ew")
        self.status_var = tk.StringVar(value="Ready")
        tk.Label(status, textvariable=self.status_var,
                 bg=c["border"], fg=c["text_muted"],
                 font=("Segoe UI", 9), anchor="w", padx=12).pack(side="left")

        # Build all frames
        self.frames = {}
        self._build_home()
        self._build_ai()
        self._build_date()
        self._build_dupes()
        self._build_rename()
        self._build_preview()
        self._build_watch()
        self._build_undo()
        self._build_stats()
        self._build_settings()

        self.navigate("home")

    # ── Navigation ────────────────────────────────────────────
    def navigate(self, key):
        c = self.C
        for k, btn in self.nav_btns.items():
            btn.configure(
                bg=c["sidebar_active"] if k == key else c["sidebar"],
                fg="#ffffff"            if k == key else c["text"],
            )
        for frame in self.frames.values():
            frame.grid_remove()
        self.frames[key].grid(row=1, column=0, sticky="nsew", padx=20, pady=(5, 10))

    # ── Shared helpers ────────────────────────────────────────
    def _hdr(self, parent, title, subtitle=""):
        c = self.C
        hdr = tk.Frame(parent, bg=c["bg"])
        hdr.pack(fill="x", pady=(6, 12))
        tk.Label(hdr, text=title, bg=c["bg"], fg=c["text"],
                 font=("Segoe UI", 21, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(hdr, text=subtitle, bg=c["bg"], fg=c["text_muted"],
                     font=("Segoe UI", 9)).pack(anchor="w")
        tk.Frame(parent, bg=c["border"], height=1).pack(fill="x", pady=(0, 12))

    def _folder_picker(self, parent, var):
        c = self.C
        card = tk.Frame(parent, bg=c["card"], padx=14, pady=12)
        card.pack(fill="x", pady=(0, 14))
        tk.Label(card, text="📂  Select Folder", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 7))
        e = tk.Entry(card, textvariable=var, bg=c["input_bg"], fg=c["text"],
                     insertbackground=c["text"], relief="flat", font=("Segoe UI", 10),
                     highlightthickness=1, highlightbackground=c["border"],
                     highlightcolor=c["accent"])
        e.grid(row=1, column=0, sticky="ew", padx=(0, 8))
        tk.Button(card, text="Browse", bg=c["accent"], fg="#ffffff",
                  activebackground=c["accent_hover"], relief="flat",
                  font=("Segoe UI", 10), padx=12, pady=4, cursor="hand2",
                  command=lambda: self._browse(var)).grid(row=1, column=1)
        card.grid_columnconfigure(0, weight=1)

    def _browse(self, var):
        d = filedialog.askdirectory()
        if d:
            var.set(d)

    def _pri_btn(self, parent, text, cmd, color=None):
        c = self.C
        bg = color or c["button_primary"]
        return tk.Button(parent, text=text, bg=bg, fg="#ffffff",
                         activebackground=c["button_primary_hover"], activeforeground="#ffffff",
                         relief="flat", font=("Segoe UI", 11, "bold"),
                         padx=18, pady=9, cursor="hand2", command=cmd)

    def _update_progress(self, cur, total, name=""):
        pct = (cur / total * 100) if total else 0
        self.progress_var.set(pct)
        short = name[:65] + "…" if len(name) > 65 else name
        self.progress_label_var.set(f"{cur}/{total}  {short}")
        self.status_var.set(f"Working…  {pct:.0f}%")

    def _process_queue(self):
        try:
            while True:
                msg = self.op_queue.get_nowait()
                if msg["type"] == "done":
                    self._on_done(msg)
                elif msg["type"] == "error":
                    messagebox.showerror("Error", msg["msg"])
                elif msg["type"] == "log":
                    self._append_watch_log(msg["text"])
        except queue.Empty:
            pass
        self.root.after(100, self._process_queue)

    def _on_done(self, msg):
        self.progress_var.set(0)
        self.progress_label_var.set("")
        self.status_var.set("✅  Done")
        if self._last_btn:
            try:
                self._last_btn.configure(state="normal")
            except Exception:
                pass
            self._last_btn = None
        stats = msg.get("stats")
        if isinstance(stats, dict):
            if "error" in stats:
                messagebox.showerror("Error", stats["error"])
            else:
                moved = stats.get("moved", 0)
                cats  = len(stats.get("categories", []))
                errs  = len(stats.get("errors", []))
                messagebox.showinfo("Done ✅",
                    f"Organization complete!\n\n"
                    f"📦  Files moved:        {moved}\n"
                    f"📁  Categories created: {cats}\n"
                    f"⚠️   Errors:             {errs}")
        extra = msg.get("extra")
        if extra:
            extra()

    def _run_thread(self, fn, *args, btn=None, extra=None):
        if btn:
            btn.configure(state="disabled")
            self._last_btn = btn

        def worker():
            try:
                result = fn(*args)
                self.op_queue.put({"type": "done", "stats": result, "extra": extra})
            except Exception as ex:
                self.op_queue.put({"type": "error", "msg": str(ex)})

        threading.Thread(target=worker, daemon=True).start()

    # ── Warning banner ────────────────────────────────────────
    def _api_warn(self, parent):
        if self.settings.get("api_key"):
            return
        c = self.C
        w = tk.Frame(parent, bg="#3d2200", padx=14, pady=10)
        w.pack(fill="x", pady=(0, 12))
        tk.Label(w, text="⚠️  No API key set — go to Settings to add your free Gemini key.",
                 bg="#3d2200", fg="#ffb347", font=("Segoe UI", 10)).pack(anchor="w")
        tk.Button(w, text="Open Settings →", bg="#3d2200", fg="#ffb347",
                  relief="flat", font=("Segoe UI", 10, "underline"), cursor="hand2",
                  command=lambda: self.navigate("settings")).pack(anchor="w")

    # ================================================================
    # PAGE: HOME
    # ================================================================
    def _build_home(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        f.grid_columnconfigure(0, weight=1)
        self.frames["home"] = f

        self._hdr(f, "🏠  Organize Files", "Sort by file extension or keyword content matching")
        self._folder_picker(f, self.current_folder)

        # Two-column card row
        row = tk.Frame(f, bg=c["bg"])
        row.pack(fill="x", pady=(0, 12))
        row.grid_columnconfigure(0, weight=1)
        row.grid_columnconfigure(1, weight=1)

        for col, (icon, title, desc, cats, mode) in enumerate([
            ("📂", "By Extension",
             "Moves files into folders based on\nfile type (Images, Videos, Code…)",
             " · ".join(list(FILE_CATEGORIES.keys())[:7]) + "…",
             "extension"),
            ("📄", "By Content",
             "Reads file text and matches keywords\n(Invoice, Report, Resume…)",
             " · ".join(list(CONTENT_CATEGORIES.keys())),
             "content"),
        ]):
            card = tk.Frame(row, bg=c["card"], padx=20, pady=18)
            card.grid(row=0, column=col, sticky="nsew", padx=(0 if col else 0, 8 if col == 0 else 0))
            tk.Label(card, text=f"{icon}  {title}", bg=c["card"], fg=c["text"],
                     font=("Segoe UI", 13, "bold")).pack(anchor="w")
            tk.Label(card, text=desc, bg=c["card"], fg=c["text_muted"],
                     font=("Segoe UI", 9), justify="left").pack(anchor="w", pady=(5, 10))
            tk.Label(card, text=cats, bg=c["card"], fg=c["accent"],
                     font=("Segoe UI", 8), wraplength=260).pack(anchor="w", pady=(0, 14))
            btn = tk.Button(card, text=f"Organize →",
                            bg=c["button_primary"], fg="#ffffff",
                            activebackground=c["button_primary_hover"],
                            relief="flat", font=("Segoe UI", 10, "bold"),
                            padx=14, pady=7, cursor="hand2")
            btn.configure(command=lambda m=mode, b=btn: self._do_organize(m, b, self.current_folder))
            btn.pack(anchor="w")

    def _do_organize(self, mode, btn, folder_var):
        path = folder_var.get()
        if not path:
            messagebox.showwarning("No Folder", "Please select a folder first!")
            return
        if not os.path.isdir(path):
            messagebox.showerror("Error", "Folder does not exist.")
            return
        if not is_safe_path(path):
            messagebox.showerror("Protected", "⚠  This folder is protected.")
            return

        def pcb(cur, total, name):
            self.root.after(0, lambda: self._update_progress(cur, total, name))

        dispatch = {
            "extension": organise_by_extension,
            "content":   organise_by_content,
            "ai":        organise_by_ai,
            "date":      organise_by_date,
        }
        self._run_thread(dispatch[mode], path, pcb, btn=btn)

    # ================================================================
    # PAGE: AI ORGANIZE
    # ================================================================
    def _build_ai(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        f.grid_columnconfigure(0, weight=1)
        self.frames["ai"] = f

        self._hdr(f, "🤖  AI-Powered Organize",
                  "Gemini reads each file and creates intelligent categories automatically")
        self._api_warn(f)
        self._folder_picker(f, self.current_folder)

        info = tk.Frame(f, bg=c["card"], padx=20, pady=14)
        info.pack(fill="x", pady=(0, 14))
        tk.Label(info, text="🧠  How it works", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 11, "bold")).pack(anchor="w")
        for step in [
            "1.  Reads text from TXT, PDF, DOCX files",
            "2.  Sends filename + content snippet to Google Gemini AI",
            "3.  AI returns a smart category  (e.g. 'Study Notes', 'Invoice')",
            "4.  File is moved into that AI-suggested folder",
        ]:
            tk.Label(info, text=step, bg=c["card"], fg=c["text_muted"],
                     font=("Segoe UI", 9)).pack(anchor="w", pady=1)

        ai_btn = self._pri_btn(f, "🤖  Start AI Organization", None, color=c["purple"])
        ai_btn.configure(command=lambda: self._do_organize("ai", ai_btn, self.current_folder))
        ai_btn.pack(anchor="w")

    # ================================================================
    # PAGE: BY DATE
    # ================================================================
    def _build_date(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        f.grid_columnconfigure(0, weight=1)
        self.frames["date"] = f

        self._hdr(f, "📅  Organize by Date",
                  "Sort files into Year → Month folders using their last-modified date")
        self._folder_picker(f, self.current_folder)

        preview = tk.Frame(f, bg=c["card"], padx=20, pady=14)
        preview.pack(fill="x", pady=(0, 14))
        tk.Label(preview, text="📁  Example output", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 8))
        tk.Label(preview, text=(
            "📁 YourFolder/\n"
            "  ├── 📁 2024/\n"
            "  │    ├── 📁 January/\n"
            "  │    │    └── document.pdf\n"
            "  │    └── 📁 March/\n"
            "  │         └── report.docx\n"
            "  └── 📁 2025/\n"
            "       └── 📁 April/\n"
            "            └── notes.txt"
        ), bg=c["card"], fg=c["accent"], font=("Courier New", 9), justify="left").pack(anchor="w")

        date_btn = self._pri_btn(f, "📅  Organize by Date", None)
        date_btn.configure(command=lambda: self._do_organize("date", date_btn, self.current_folder))
        date_btn.pack(anchor="w")

    # ================================================================
    # PAGE: DUPLICATES
    # ================================================================
    def _build_dupes(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["dupes"] = f

        self._hdr(f, "🔍  Duplicate File Finder",
                  "Find identical files using MD5 hashing — across all subfolders")
        self._folder_picker(f, self.dupes_folder_var)

        btns = tk.Frame(f, bg=c["bg"])
        btns.pack(fill="x", pady=(0, 12))
        self.dupes_scan_btn = tk.Button(btns, text="🔍  Scan for Duplicates",
            bg=c["warning"], fg="#000", activebackground="#b8860b",
            relief="flat", font=("Segoe UI", 11, "bold"),
            padx=14, pady=8, cursor="hand2", command=self._scan_dupes)
        self.dupes_scan_btn.pack(side="left")
        self.dupes_del_btn = tk.Button(btns, text="🗑️  Delete Duplicates",
            bg=c["danger"], fg="#fff",
            relief="flat", font=("Segoe UI", 11),
            padx=14, pady=8, cursor="hand2",
            state="disabled", command=self._delete_dupes)
        self.dupes_del_btn.pack(side="left", padx=(10, 0))

        results = tk.Frame(f, bg=c["card"])
        results.pack(fill="both", expand=True)
        tk.Label(results, text="Scan Results", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10, "bold"), padx=10).pack(anchor="w", pady=(8, 0))
        self.dupes_text = scrolledtext.ScrolledText(
            results, bg=c["input_bg"], fg=c["text"],
            font=("Courier New", 9), relief="flat", wrap="none", state="disabled")
        self.dupes_text.pack(fill="both", expand=True, padx=10, pady=8)
        self._dupes_data = {}

    def _scan_dupes(self):
        path = self.dupes_folder_var.get()
        if not path:
            messagebox.showwarning("No Folder", "Please select a folder first!")
            return
        self.dupes_scan_btn.configure(state="disabled")
        self._write_text(self.dupes_text, "Scanning…\n")

        def worker():
            def pcb(cur, tot, name):
                self.root.after(0, lambda: self.status_var.set(
                    f"Hashing  {cur}/{tot}  {name[:40]}"))
            result = find_duplicates(path, pcb)
            self.root.after(0, lambda: self._show_dupes(result))

        threading.Thread(target=worker, daemon=True).start()

    def _show_dupes(self, dupes):
        self._dupes_data = dupes
        lines = []
        if not dupes:
            lines.append("✅  No duplicate files found!")
        else:
            total = sum(len(v) - 1 for v in dupes.values())
            lines.append(f"Found {len(dupes)} groups,  {total} redundant files:\n")
            for i, (h, paths) in enumerate(dupes.items(), 1):
                sz = os.path.getsize(paths[0]) if os.path.exists(paths[0]) else 0
                lines.append(f"Group {i}  |  hash: {h[:8]}…  |  {sz/1024:.1f} KB")
                for j, p in enumerate(paths):
                    tag = "  ✅ KEEP  " if j == 0 else "  ❌ DUPE  "
                    lines.append(f"{tag}{p}")
                lines.append("")
        self._write_text(self.dupes_text, "\n".join(lines))
        self.dupes_del_btn.configure(state="normal" if dupes else "disabled")
        self.dupes_scan_btn.configure(state="normal")
        self.status_var.set(f"Found {len(dupes)} duplicate groups")

    def _delete_dupes(self):
        if not self._dupes_data:
            return
        count = sum(len(v) - 1 for v in self._dupes_data.values())
        if not messagebox.askyesno("Confirm Delete",
                f"Permanently delete {count} duplicate files?\n"
                "(The first copy of each group will be kept.)"):
            return
        deleted, errors = 0, []
        for paths in self._dupes_data.values():
            for p in paths[1:]:
                try:
                    os.remove(p)
                    deleted += 1
                except Exception as ex:
                    errors.append(str(ex))
        messagebox.showinfo("Done", f"Deleted {deleted} files.  Errors: {len(errors)}")
        self._dupes_data = {}
        self.dupes_del_btn.configure(state="disabled")
        self._scan_dupes()

    # ================================================================
    # PAGE: AI RENAME
    # ================================================================
    def _build_rename(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["rename"] = f

        self._hdr(f, "🏷️  AI File Rename",
                  "AI reads your files and suggests descriptive, clean filenames")
        self._api_warn(f)
        self._folder_picker(f, self.rename_folder_var)

        btns = tk.Frame(f, bg=c["bg"])
        btns.pack(fill="x", pady=(0, 10))
        self.rename_scan_btn = tk.Button(btns, text="🏷️  Analyze Files",
            bg=c["purple"], fg="#fff", activebackground="#5a32a3",
            relief="flat", font=("Segoe UI", 11, "bold"),
            padx=14, pady=8, cursor="hand2", command=self._analyze_rename)
        self.rename_scan_btn.pack(side="left")
        self.rename_apply_btn = tk.Button(btns, text="✅  Apply All Renames",
            bg=c["success"], fg="#fff",
            relief="flat", font=("Segoe UI", 11),
            padx=14, pady=8, cursor="hand2",
            state="disabled", command=self._apply_renames)
        self.rename_apply_btn.pack(side="left", padx=(10, 0))

        results = tk.Frame(f, bg=c["card"])
        results.pack(fill="both", expand=True)
        self.rename_text = scrolledtext.ScrolledText(
            results, bg=c["input_bg"], fg=c["text"],
            font=("Courier New", 9), relief="flat", state="disabled")
        self.rename_text.pack(fill="both", expand=True, padx=10, pady=10)
        self._rename_suggestions = []

    def _analyze_rename(self):
        path = self.rename_folder_var.get()
        if not path:
            messagebox.showwarning("No Folder", "Please select a folder!")
            return
        if not _gemini_client:
            messagebox.showerror("API Error", "Configure Gemini API key in Settings.")
            return
        self.rename_scan_btn.configure(state="disabled")
        self._write_text(self.rename_text, "🤖  Analyzing files with AI…\n\n")

        def worker():
            def pcb(cur, tot, name):
                self.root.after(0, lambda: self.status_var.set(f"Analyzing {cur}/{tot}: {name[:40]}"))
            result = ai_rename_files(path, pcb)
            self.root.after(0, lambda: self._show_renames(result))

        threading.Thread(target=worker, daemon=True).start()

    def _show_renames(self, suggestions):
        self._rename_suggestions = suggestions
        if isinstance(suggestions, dict) and "error" in suggestions:
            self._write_text(self.rename_text, f"❌  {suggestions['error']}")
        elif not suggestions:
            self._write_text(self.rename_text, "✅  All filenames look great — no changes suggested.")
        else:
            lines = [f"AI suggests {len(suggestions)} rename(s):\n"]
            for s in suggestions:
                lines.append(f"📄  {s['old']}")
                lines.append(f"   ↳  {s['new']}\n")
            self._write_text(self.rename_text, "\n".join(lines))
            self.rename_apply_btn.configure(state="normal")
        self.rename_scan_btn.configure(state="normal")
        self.status_var.set(f"{len(suggestions) if isinstance(suggestions, list) else 0} rename suggestions")

    def _apply_renames(self):
        if not self._rename_suggestions:
            return
        if not messagebox.askyesno("Apply?", f"Apply {len(self._rename_suggestions)} renames?"):
            return
        done = 0
        for s in self._rename_suggestions:
            new_path = os.path.join(os.path.dirname(s["path"]), s["new"])
            if not os.path.exists(new_path):
                try:
                    os.rename(s["path"], new_path)
                    log_move(s["path"], new_path)
                    done += 1
                except Exception:
                    pass
        messagebox.showinfo("Done", f"✅  Renamed {done} files.")
        self.rename_apply_btn.configure(state="disabled")
        self._rename_suggestions = []

    # ================================================================
    # PAGE: PREVIEW
    # ================================================================
    def _build_preview(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["preview"] = f

        self._hdr(f, "👁️  File Preview", "Browse any file — images, PDFs, text — right here")

        picker = tk.Frame(f, bg=c["card"], padx=14, pady=12)
        picker.pack(fill="x", pady=(0, 12))
        self.preview_path_var = tk.StringVar()
        tk.Label(picker, text="📄  Select File", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 7))
        tk.Entry(picker, textvariable=self.preview_path_var,
                 bg=c["input_bg"], fg=c["text"], insertbackground=c["text"],
                 relief="flat", font=("Segoe UI", 10),
                 highlightthickness=1, highlightbackground=c["border"]).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        tk.Button(picker, text="Browse File", bg=c["accent"], fg="#ffffff",
                  relief="flat", font=("Segoe UI", 10), padx=12, pady=4, cursor="hand2",
                  command=self._browse_preview).grid(row=1, column=1)
        picker.grid_columnconfigure(0, weight=1)

        # Preview area
        self.preview_area = tk.Frame(f, bg=c["card"])
        self.preview_area.pack(fill="both", expand=True)
        self.preview_placeholder = tk.Label(
            self.preview_area,
            text="Select a file to preview it here\n\nSupports:  Images · TXT · PDF · DOCX · CSV · MD",
            bg=c["card"], fg=c["text_muted"], font=("Segoe UI", 12))
        self.preview_placeholder.pack(expand=True)
        self.preview_text_widget = scrolledtext.ScrolledText(
            self.preview_area, bg=c["input_bg"], fg=c["text"],
            font=("Segoe UI", 10), relief="flat", state="disabled")
        self.preview_image_label = tk.Label(self.preview_area, bg=c["card"])

    def _browse_preview(self):
        fp = filedialog.askopenfilename()
        if fp:
            self.preview_path_var.set(fp)
            self._show_preview(fp)

    def _show_preview(self, path):
        c = self.C
        self.preview_placeholder.pack_forget()
        self.preview_text_widget.pack_forget()
        self.preview_image_label.pack_forget()

        ext = Path(path).suffix.lower()
        size = os.path.getsize(path) if os.path.exists(path) else 0
        self.status_var.set(f"Preview: {os.path.basename(path)}  ({size/1024:.1f} KB)")

        if ext in (".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp") and PIL_AVAILABLE:
            try:
                img = Image.open(path)
                img.thumbnail((780, 450), Image.LANCZOS)
                self._preview_img_ref = ImageTk.PhotoImage(img)
                self.preview_image_label.configure(image=self._preview_img_ref)
                self.preview_image_label.pack(expand=True)
                return
            except Exception:
                pass

        text = extract_text(path, max_chars=6000)
        if text:
            self.preview_text_widget.configure(state="normal")
            self.preview_text_widget.delete("1.0", "end")
            self.preview_text_widget.insert("end",
                f"File: {os.path.basename(path)}\n"
                f"Size: {size/1024:.1f} KB   |   Type: {ext}\n"
                + "─" * 60 + "\n\n" + text)
            self.preview_text_widget.configure(state="disabled")
            self.preview_text_widget.pack(fill="both", expand=True, padx=10, pady=10)
        else:
            self.preview_placeholder.configure(
                text=f"📄  {os.path.basename(path)}\n\n"
                     f"No text preview available for this file type.\n"
                     f"Size: {size/1024:.1f} KB")
            self.preview_placeholder.pack(expand=True)

    # ================================================================
    # PAGE: AUTO-WATCH
    # ================================================================
    def _build_watch(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["watch"] = f

        self._hdr(f, "⏰  Auto-Watch Folder",
                  "Automatically organize new files as they drop into a folder")

        if not WATCHDOG_AVAILABLE:
            w = tk.Frame(f, bg="#3d2200", padx=14, pady=10)
            w.pack(fill="x", pady=(0, 12))
            tk.Label(w, text="⚠️  watchdog not installed.  Run:  pip install watchdog",
                     bg="#3d2200", fg="#ffb347", font=("Segoe UI", 10)).pack(anchor="w")

        self._folder_picker(f, self.watch_folder_var)

        btns = tk.Frame(f, bg=c["bg"])
        btns.pack(fill="x", pady=(0, 12))
        self.watch_start_btn = tk.Button(btns, text="▶  Start Watching",
            bg=c["success"], fg="#fff", relief="flat",
            font=("Segoe UI", 11, "bold"), padx=14, pady=8,
            cursor="hand2", command=self._start_watch)
        self.watch_start_btn.pack(side="left")
        self.watch_stop_btn = tk.Button(btns, text="⏹  Stop Watching",
            bg=c["danger"], fg="#fff", relief="flat",
            font=("Segoe UI", 11), padx=14, pady=8,
            cursor="hand2", state="disabled", command=self._stop_watch)
        self.watch_stop_btn.pack(side="left", padx=(10, 0))
        self.watch_status_lbl = tk.Label(btns, text="●  Not watching",
            bg=c["bg"], fg=c["text_muted"], font=("Segoe UI", 10))
        self.watch_status_lbl.pack(side="left", padx=(20, 0))

        log_frame = tk.Frame(f, bg=c["card"])
        log_frame.pack(fill="both", expand=True)
        tk.Label(log_frame, text="Activity Log", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10, "bold"), padx=10).pack(anchor="w", pady=(8, 0))
        self.watch_log_widget = scrolledtext.ScrolledText(
            log_frame, bg=c["input_bg"], fg=c["success"],
            font=("Courier New", 9), relief="flat", state="disabled")
        self.watch_log_widget.pack(fill="both", expand=True, padx=10, pady=8)

    def _start_watch(self):
        if not WATCHDOG_AVAILABLE:
            messagebox.showerror("Missing Library", "Install watchdog:\npip install watchdog")
            return
        path = self.watch_folder_var.get()
        if not path:
            messagebox.showwarning("No Folder", "Please select a folder to watch!")
            return

        def log_cb(msg):
            self.op_queue.put({"type": "log", "text": msg})

        handler = AutoOrganizerHandler(path, log_cb)
        self.watch_observer = Observer()
        self.watch_observer.schedule(handler, path, recursive=False)
        self.watch_observer.start()

        self.watch_start_btn.configure(state="disabled")
        self.watch_stop_btn.configure(state="normal")
        self.watch_status_lbl.configure(text=f"●  Watching: {os.path.basename(path)}",
                                         fg=self.C["success"])
        self._append_watch_log(f"✅  Started watching:  {path}")

    def _stop_watch(self):
        if self.watch_observer:
            self.watch_observer.stop()
            self.watch_observer.join()
            self.watch_observer = None
        self.watch_start_btn.configure(state="normal")
        self.watch_stop_btn.configure(state="disabled")
        self.watch_status_lbl.configure(text="●  Not watching", fg=self.C["text_muted"])
        self._append_watch_log("⏹  Stopped watching.")

    def _append_watch_log(self, text):
        try:
            self.watch_log_widget.configure(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self.watch_log_widget.insert("end", f"[{ts}]  {text}\n")
            self.watch_log_widget.see("end")
            self.watch_log_widget.configure(state="disabled")
        except Exception:
            pass

    # ================================================================
    # PAGE: UNDO
    # ================================================================
    def _build_undo(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["undo"] = f

        self._hdr(f, "↩️  Undo Organization", "Reverse individual or all file moves")

        btns = tk.Frame(f, bg=c["bg"])
        btns.pack(fill="x", pady=(0, 12))
        tk.Button(btns, text="↩️  Undo Last Move",
            bg=c["warning"], fg="#000", relief="flat",
            font=("Segoe UI", 11, "bold"), padx=14, pady=8,
            cursor="hand2", command=self._undo_last).pack(side="left")
        tk.Button(btns, text="↩️  Undo ALL Moves",
            bg=c["danger"], fg="#fff", relief="flat",
            font=("Segoe UI", 11), padx=14, pady=8,
            cursor="hand2", command=self._undo_all).pack(side="left", padx=(10, 0))
        tk.Button(btns, text="🔄  Refresh",
            bg=c["card"], fg=c["text"], relief="flat",
            font=("Segoe UI", 11), padx=14, pady=8,
            cursor="hand2", command=self._refresh_undo).pack(side="left", padx=(10, 0))

        hist = tk.Frame(f, bg=c["card"])
        hist.pack(fill="both", expand=True)
        tk.Label(hist, text="Move History", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10, "bold"), padx=10).pack(anchor="w", pady=(8, 0))
        self.undo_text = scrolledtext.ScrolledText(
            hist, bg=c["input_bg"], fg=c["text"],
            font=("Courier New", 9), relief="flat", state="disabled")
        self.undo_text.pack(fill="both", expand=True, padx=10, pady=8)
        self._refresh_undo()

    def _refresh_undo(self):
        log = load_undo_log()
        lines = []
        if not log:
            lines.append("No move history found.")
        else:
            lines.append(f"Total logged moves: {len(log)}\n")
            for entry in reversed(log[-60:]):
                t   = entry.get("time", "")[:19]
                src = entry.get("from", "")
                dst = entry.get("to", "")
                lines.append(f"[{t}]\n  FROM ▸  {src}\n  TO   ▸  {dst}\n")
        self._write_text(self.undo_text, "\n".join(lines))

    def _undo_last(self):
        log = load_undo_log()
        if not log:
            messagebox.showinfo("Empty", "No moves to undo!"); return
        last = log[-1]
        dst = last.get("to", "")
        src = last.get("from", "")
        if not os.path.exists(dst):
            messagebox.showerror("Not Found", f"File not found:\n{dst}"); return
        try:
            os.makedirs(os.path.dirname(src), exist_ok=True)
            shutil.move(dst, src)
            log.pop()
            save_undo_log(log)
            self._refresh_undo()
            messagebox.showinfo("Undone ✅", f"Moved back:\n{os.path.basename(dst)}")
        except Exception as ex:
            messagebox.showerror("Error", str(ex))

    def _undo_all(self):
        log = load_undo_log()
        if not log:
            messagebox.showinfo("Empty", "No moves to undo!"); return
        if not messagebox.askyesno("Confirm", f"Undo ALL {len(log)} moves?"):
            return
        done, errors = 0, []
        for entry in reversed(log):
            src = entry.get("from", ""); dst = entry.get("to", "")
            if os.path.exists(dst):
                try:
                    os.makedirs(os.path.dirname(src), exist_ok=True)
                    shutil.move(dst, src)
                    done += 1
                except Exception as ex:
                    errors.append(str(ex))
        save_undo_log([])
        self._refresh_undo()
        messagebox.showinfo("Done", f"Undone {done} moves.\nErrors: {len(errors)}")

    # ================================================================
    # PAGE: STATISTICS
    # ================================================================
    def _build_stats(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        self.frames["stats"] = f

        self._hdr(f, "📊  Statistics", "Analyze folder contents before organizing")
        self._folder_picker(f, self.stats_folder_var)
        self._pri_btn(f, "📊  Analyze Folder", self._analyze_stats).pack(anchor="w", pady=(0, 14))

        self.stats_content = tk.Frame(f, bg=c["bg"])
        self.stats_content.pack(fill="both", expand=True)
        self.stats_content.grid_columnconfigure(0, weight=1)
        tk.Label(self.stats_content, text="Select a folder and click Analyze",
                 bg=c["bg"], fg=c["text_muted"], font=("Segoe UI", 12)).pack(pady=30)

    def _analyze_stats(self):
        path = self.stats_folder_var.get()
        if not path:
            messagebox.showwarning("No Folder", "Please select a folder!"); return

        for w in self.stats_content.winfo_children():
            w.destroy()

        c = self.C
        type_counts = {}
        total_size  = 0
        total_files = 0
        for fn in os.listdir(path):
            fp = os.path.join(path, fn)
            if os.path.isfile(fp):
                total_files += 1
                ext = Path(fn).suffix.lower() or "(none)"
                type_counts[ext] = type_counts.get(ext, 0) + 1
                try:
                    total_size += os.path.getsize(fp)
                except Exception:
                    pass

        # Summary cards
        cards_row = tk.Frame(self.stats_content, bg=c["bg"])
        cards_row.pack(fill="x", pady=(0, 18))

        def stat_card(title, value, color):
            card = tk.Frame(cards_row, bg=c["card"], padx=20, pady=14)
            card.pack(side="left", padx=(0, 10), fill="x", expand=True)
            tk.Label(card, text=value, bg=c["card"], fg=color,
                     font=("Segoe UI", 24, "bold")).pack(anchor="w")
            tk.Label(card, text=title, bg=c["card"], fg=c["text_muted"],
                     font=("Segoe UI", 9)).pack(anchor="w")

        stat_card("Total Files",  str(total_files),           c["accent"])
        stat_card("Total Size",   f"{total_size/1024/1024:.1f} MB", c["success"])
        stat_card("Unique Types", str(len(type_counts)),      c["warning"])

        # Breakdown
        bd = tk.Frame(self.stats_content, bg=c["card"], padx=20, pady=14)
        bd.pack(fill="both", expand=True)
        tk.Label(bd, text="File Type Breakdown", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 10))

        for ext, count in sorted(type_counts.items(), key=lambda x: -x[1])[:25]:
            row = tk.Frame(bd, bg=c["card"])
            row.pack(fill="x", pady=2)
            pct = count / total_files * 100 if total_files else 0
            tk.Label(row, text=ext, bg=c["card"], fg=c["accent"],
                     font=("Courier New", 9), width=10, anchor="w").pack(side="left")
            bar_bg = tk.Frame(row, bg=c["border"], height=14, width=220)
            bar_bg.pack(side="left", padx=(6, 0))
            bar_bg.pack_propagate(False)
            fill_w = max(int(pct * 2.2), 2)
            tk.Frame(bar_bg, bg=c["accent"], width=fill_w, height=14).place(x=0, y=0)
            tk.Label(row, text=f"{count} file{'s' if count != 1 else ''}  ({pct:.1f}%)",
                     bg=c["card"], fg=c["text"], font=("Segoe UI", 9)).pack(side="left", padx=(8, 0))

    # ================================================================
    # PAGE: SETTINGS
    # ================================================================
    def _build_settings(self):
        c = self.C
        f = tk.Frame(self.content_area, bg=c["bg"])
        f.grid_columnconfigure(0, weight=1)
        self.frames["settings"] = f

        self._hdr(f, "⚙️  Settings", "API key, theme, and library status")

        # API Key card
        api = tk.Frame(f, bg=c["card"], padx=20, pady=18)
        api.pack(fill="x", pady=(0, 14))
        api.grid_columnconfigure(1, weight=1)
        tk.Label(api, text="🤖  Google Gemini API Key", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))
        tk.Label(api,
                 text="Free key at:  aistudio.google.com/app/apikey  (sign in → Create API Key)",
                 bg=c["card"], fg=c["accent"], font=("Segoe UI", 9)).grid(
                     row=1, column=0, columnspan=2, sticky="w", pady=(0, 10))
        tk.Label(api, text="API Key:", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 10)).grid(row=2, column=0, sticky="w", padx=(0, 10))
        api_entry = tk.Entry(api, textvariable=self.api_key_var, show="*",
                             bg=c["input_bg"], fg=c["text"], insertbackground=c["text"],
                             relief="flat", font=("Segoe UI", 10),
                             highlightthickness=1, highlightbackground=c["border"])
        api_entry.grid(row=2, column=1, sticky="ew")

        def _save_key():
            key = self.api_key_var.get().strip()
            self.settings["api_key"] = key
            save_settings(self.settings)
            if key:
                self.status_var.set("Testing Gemini connection…")
                def test():
                    ok = init_gemini(key)
                    self.root.after(0, lambda: messagebox.showinfo(
                        "✅ Connected" if ok else "❌ Failed",
                        "Gemini API connected!" if ok else "Could not connect. Check API key."
                    ))
                    self.root.after(0, lambda: self.status_var.set("Ready"))
                threading.Thread(target=test, daemon=True).start()
            else:
                messagebox.showinfo("Cleared", "API key cleared.")

        tk.Button(api, text="Save & Test Connection",
                  bg=c["button_primary"], fg="#fff", relief="flat",
                  font=("Segoe UI", 10), padx=12, pady=6, cursor="hand2",
                  command=_save_key).grid(row=3, column=0, columnspan=2, sticky="w", pady=(12, 0))

        # Theme card
        theme_card = tk.Frame(f, bg=c["card"], padx=20, pady=18)
        theme_card.pack(fill="x", pady=(0, 14))
        tk.Label(theme_card, text="🎨  Theme", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 10))
        btn_row = tk.Frame(theme_card, bg=c["card"])
        btn_row.pack(anchor="w")
        for label, val in [("🌙  Dark (default)", "dark"), ("☀️  Light", "light")]:
            is_active = self.settings.get("theme", "dark") == val
            tk.Button(btn_row, text=label,
                      bg=c["sidebar_active"] if is_active else c["border"],
                      fg="#ffffff" if is_active else c["text"],
                      relief="flat", font=("Segoe UI", 10),
                      padx=14, pady=6, cursor="hand2",
                      command=lambda v=val: self._set_theme(v)).pack(side="left", padx=(0, 8))
        tk.Label(theme_card, text="Restart the app after changing the theme.",
                 bg=c["card"], fg=c["text_muted"], font=("Segoe UI", 8)).pack(anchor="w", pady=(8, 0))

        # Library status card
        libs_card = tk.Frame(f, bg=c["card"], padx=20, pady=18)
        libs_card.pack(fill="x")
        tk.Label(libs_card, text="📦  Library Status", bg=c["card"], fg=c["text"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 10))
        libs = [
            ("google-generativeai", GEMINI_AVAILABLE,  "pip install google-generativeai"),
            ("PyMuPDF (PDF read)", PDF_AVAILABLE,       "pip install PyMuPDF"),
            ("python-docx",         DOCX_AVAILABLE,     "pip install python-docx"),
            ("Pillow (images)",     PIL_AVAILABLE,      "pip install pillow"),
            ("watchdog",            WATCHDOG_AVAILABLE, "pip install watchdog"),
        ]
        for lib, ok, cmd in libs:
            row = tk.Frame(libs_card, bg=c["card"])
            row.pack(fill="x", pady=3)
            tk.Label(row, text=f"{'✅' if ok else '❌'}  {lib}",
                     bg=c["card"], fg=c["success"] if ok else c["danger"],
                     font=("Segoe UI", 10), width=28, anchor="w").pack(side="left")
            if not ok:
                tk.Label(row, text=cmd, bg=c["card"], fg=c["text_muted"],
                         font=("Courier New", 8)).pack(side="left", padx=(10, 0))

    def _set_theme(self, name):
        self.settings["theme"] = name
        save_settings(self.settings)
        messagebox.showinfo("Theme saved", f"Theme set to '{name}'.\nPlease restart the app.")

    def _toggle_theme(self):
        self._set_theme("light" if self.is_dark else "dark")

    # ================================================================
    # UTILITY
    # ================================================================
    @staticmethod
    def _write_text(widget, text):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("end", text)
        widget.configure(state="disabled")


# ================================================================
# ENTRY POINT
# ================================================================
def main():
    root = tk.Tk()
    FileOrganizerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
