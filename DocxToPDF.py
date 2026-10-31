#!/usr/bin/env python3
"""
Docx vers PDF  ·  convertisseur + fusion de PDF, interface moderne et épurée.

Fonctionnalités
  • Glisser-déposer de fichiers ou de dossiers (.docx .doc .odt .rtf .pdf)
  • Conversion en lot avec progression et statut par fichier
  • Fusion en un seul PDF (façon iLovePDF) : ordre modifiable, nom au choix,
    signets automatiques (un par document)
  • Jamais d'écrasement : « rapport (1).pdf » si le fichier existe déjà
  • Thème clair / sombre

Moteur de conversion (détecté automatiquement)
  1. Microsoft Word (Windows) : rendu identique à Word, via pywin32
  2. LibreOffice               : solution de repli, gratuite

Dépendances : pip install customtkinter tkinterdnd2 pypdf pywin32 (pywin32 : Windows)
"""

from __future__ import annotations

import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_OK = True
except Exception:  # glisser-déposer optionnel
    DND_OK = False

# --------------------------------------------------------------------------- #
# Constantes
# --------------------------------------------------------------------------- #
APP_NAME = "Docx vers PDF"
WORD_EXT = {".docx", ".doc", ".dotx", ".odt", ".rtf"}
ALL_EXT = WORD_EXT | {".pdf"}

# (clair, sombre)
BG      = ("#F4F5F8", "#0D0E12")
CARD    = ("#FFFFFF", "#16181F")
CARD_HI = ("#F0F1FF", "#1B1E2B")
BORDER  = ("#E2E4EA", "#262A35")
TEXT    = ("#13141A", "#F3F4F7")
MUTED   = ("#6B7280", "#8A90A0")
ACCENT       = "#5B6CFF"
ACCENT_HOVER = "#4958E8"
PDF_RED = "#E5484D"
GREEN = ("#16A34A", "#4ADE80")
RED   = ("#DC2626", "#F87171")

if sys.platform.startswith("win"):
    FONT = "Segoe UI"
elif sys.platform == "darwin":
    FONT = "Helvetica Neue"
else:
    FONT = "DejaVu Sans"


def resource_path(name: str) -> Path:
    """Chemin d'une ressource, en mode script comme en mode PyInstaller."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / name


# --------------------------------------------------------------------------- #
# Utilitaires
# --------------------------------------------------------------------------- #
def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for c in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
    ):
        if os.path.isfile(c):
            return c
    return None


def unique_path(path: Path) -> Path:
    """rapport.pdf -> rapport (1).pdf -> rapport (2).pdf ..."""
    if not path.exists():
        return path
    i = 1
    while True:
        cand = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not cand.exists():
            return cand
        i += 1


def safe_name(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", name).strip().strip(".")
    if name.lower().endswith(".pdf"):
        name = name[:-4].strip()
    return name or "Fusion"


def expand_paths(paths) -> list[Path]:
    """Fichiers pris en charge + contenu (récursif) des dossiers."""
    found: list[Path] = []
    for raw in paths:
        p = Path(raw)
        if p.is_file() and p.suffix.lower() in ALL_EXT and not p.name.startswith("~$"):
            found.append(p)
        elif p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.is_file() and f.suffix.lower() in ALL_EXT and not f.name.startswith("~$"):
                    found.append(f)
    return found


def open_folder(path: Path) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Conversion LibreOffice
# --------------------------------------------------------------------------- #
def convert_file(soffice: str, src: Path, dst: Path, timeout: int = 180) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="docx2pdf_") as tmp:
        tmp = Path(tmp)
        out_dir = tmp / "out"
        out_dir.mkdir()
        cmd = [
            soffice,
            f"-env:UserInstallation={(tmp / 'profile').as_uri()}",
            "--headless", "--norestore",
            "--convert-to", "pdf",
            "--outdir", str(out_dir),
            str(src),
        ]
        flags = subprocess.CREATE_NO_WINDOW if sys.platform.startswith("win") else 0
        try:
            res = subprocess.run(cmd, capture_output=True, text=True,
                                 timeout=timeout, creationflags=flags)
        except subprocess.TimeoutExpired:
            raise RuntimeError("Délai dépassé")
        produced = out_dir / f"{src.stem}.pdf"
        if res.returncode != 0 or not produced.exists():
            raise RuntimeError((res.stderr or res.stdout or "Échec de la conversion").strip()[:200])
        shutil.move(str(produced), str(dst))


# --------------------------------------------------------------------------- #
# Moteurs de conversion
# --------------------------------------------------------------------------- #
class Engine:
    name = ""

    def open(self) -> None: ...
    def convert(self, src: Path, dst: Path) -> None: ...
    def close(self) -> None: ...


class LibreOfficeEngine(Engine):
    name = "LibreOffice"

    def __init__(self, soffice: str):
        self.soffice = soffice

    def convert(self, src: Path, dst: Path) -> None:
        convert_file(self.soffice, src, dst)


class WordEngine(Engine):
    """Pilote Microsoft Word en arrière-plan (COM). Une seule instance Word
    privée est lancée pour tout le lot, puis fermée : votre Word éventuellement
    déjà ouvert n'est pas touché."""
    name = "Microsoft Word"

    def __init__(self):
        self.word = None

    def open(self) -> None:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0
        try:
            self.word.AutomationSecurity = 3   # désactive les macros
        except Exception:
            pass

    def convert(self, src: Path, dst: Path) -> None:
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc = None
        try:
            doc = self.word.Documents.Open(
                FileName=str(src.resolve()),
                ConfirmConversions=False, ReadOnly=True,
                AddToRecentFiles=False, PasswordDocument="-",
                NoEncodingDialog=True, Visible=False)
        except Exception:
            raise RuntimeError("Word n'a pas pu ouvrir ce document "
                               "(protégé par mot de passe ou corrompu ?)")
        try:
            doc.ExportAsFixedFormat(
                OutputFileName=str(dst.resolve()), ExportFormat=17,  # PDF
                OpenAfterExport=False, OptimizeFor=0,
                CreateBookmarks=1, DocStructureTags=True,
                BitmapMissingFonts=True)
        except Exception as exc:
            raise RuntimeError(f"Export PDF impossible : {str(exc)[:120]}")
        finally:
            try:
                doc.Close(False)
            except Exception:
                pass

    def close(self) -> None:
        try:
            if self.word is not None:
                self.word.Quit(0)
        except Exception:
            pass
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass


def word_available() -> bool:
    if not sys.platform.startswith("win"):
        return False
    try:
        import winreg
        import win32com.client  # noqa: F401
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except Exception:
        return False


def pick_engines() -> list[Engine]:
    """Moteurs disponibles, par ordre de préférence."""
    found: list[Engine] = []
    if word_available():
        found.append(WordEngine())
    so = find_soffice()
    if so:
        found.append(LibreOfficeEngine(so))
    return found


# --------------------------------------------------------------------------- #
# Fusion de PDF
# --------------------------------------------------------------------------- #
def merge_pdfs(parts: list[tuple[Path, str]], dst: Path) -> int:
    """Fusionne les PDF dans l'ordre donné ; un signet par document.
    Retourne le nombre total de pages."""
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    for path, title in parts:
        reader = PdfReader(str(path))
        if reader.is_encrypted and not reader.decrypt(""):
            raise RuntimeError(f"« {title} » est protégé par mot de passe")
        writer.append(reader, outline_item=title)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with open(dst, "wb") as fh:
        writer.write(fh)
    return len(writer.pages)


# --------------------------------------------------------------------------- #
# Ligne de fichier
# --------------------------------------------------------------------------- #
class FileRow(ctk.CTkFrame):
    def __init__(self, master, path: Path, on_remove, on_move):
        super().__init__(master, fg_color=CARD, corner_radius=12,
                         border_width=1, border_color=BORDER)
        self.path = path
        self.is_pdf = path.suffix.lower() == ".pdf"
        self.state = "queued"
        self.grid_columnconfigure(2, weight=1)

        self.idx = ctk.CTkLabel(self, text="", width=26, text_color=MUTED,
                                font=ctk.CTkFont(FONT, 12, "bold"))
        self.idx.grid(row=0, column=0, rowspan=2, padx=(10, 0))
        self.idx.grid_remove()

        ctk.CTkLabel(
            self, text=path.suffix.upper().lstrip(".")[:4], width=54, height=30,
            corner_radius=8, fg_color=PDF_RED if self.is_pdf else ACCENT,
            text_color="white", font=ctk.CTkFont(FONT, 11, "bold"),
        ).grid(row=0, column=1, rowspan=2, padx=(8, 10), pady=12)

        ctk.CTkLabel(self, text=path.name, anchor="w", text_color=TEXT,
                     font=ctk.CTkFont(FONT, 13, "bold")
                     ).grid(row=0, column=2, sticky="sw", pady=(10, 0))
        ctk.CTkLabel(self, text=str(path.parent), anchor="w", text_color=MUTED,
                     font=ctk.CTkFont(FONT, 11)
                     ).grid(row=1, column=2, sticky="nw", pady=(0, 10))

        self.status = ctk.CTkLabel(self, text="En attente", text_color=MUTED,
                                   font=ctk.CTkFont(FONT, 12), width=110, anchor="e")
        self.status.grid(row=0, column=3, rowspan=2, padx=8)

        def small(text, cmd):
            return ctk.CTkButton(
                self, text=text, width=28, height=28, corner_radius=8,
                fg_color="transparent", hover_color=BORDER, text_color=MUTED,
                text_color_disabled=BORDER, font=ctk.CTkFont(FONT, 13), command=cmd)

        self.up = small("↑", lambda: on_move(self, -1))
        self.down = small("↓", lambda: on_move(self, +1))
        self.up.grid(row=0, column=4, rowspan=2, padx=(0, 2))
        self.down.grid(row=0, column=5, rowspan=2, padx=(0, 2))
        self.up.grid_remove()
        self.down.grid_remove()

        self.remove_btn = small("✕", lambda: on_remove(self))
        self.remove_btn.grid(row=0, column=6, rowspan=2, padx=(0, 10))

    def set_merge(self, on: bool, index: int, first: bool, last: bool) -> None:
        if on:
            self.idx.configure(text=str(index))
            self.idx.grid()
            self.up.grid()
            self.down.grid()
            self.up.configure(state="disabled" if first else "normal")
            self.down.configure(state="disabled" if last else "normal")
        else:
            self.idx.grid_remove()
            self.up.grid_remove()
            self.down.grid_remove()

    def set_state(self, state: str, text: str = "") -> None:
        self.state = state
        colors = {"queued": MUTED, "skipped": MUTED, "working": ACCENT,
                  "done": GREEN, "error": RED}
        labels = {"queued": "En attente", "skipped": "Déjà un PDF",
                  "working": "Traitement…", "done": "✓ Terminé", "error": "Échec"}
        self.status.configure(text=text or labels[state], text_color=colors[state])
        self.remove_btn.configure(state="disabled" if state == "working" else "normal")


# --------------------------------------------------------------------------- #
# Application
# --------------------------------------------------------------------------- #
if DND_OK:
    class _Base(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *a, **k):
            super().__init__(*a, **k)
            self.TkdndVersion = TkinterDnD._require(self)
else:
    _Base = ctk.CTk


class App(_Base):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("system")
        self.title(APP_NAME)
        self.geometry("780x820")
        self.minsize(700, 740)
        self.configure(fg_color=BG)
        self._set_icon()

        self.merge_var = ctk.BooleanVar(value=False)
        self.rows: list[FileRow] = []
        self.out_dir: Path | None = None   # None = dossier d'origine
        self.q: queue.Queue = queue.Queue()
        self.busy = False
        self.last_dir: Path | None = None
        self.run_has_output = False
        self.final_msg: tuple[str, tuple | str] | None = None
        self.engines = pick_engines()
        self.engine = self.engines[0] if self.engines else None

        self._build()
        if DND_OK:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
            self.dnd_bind("<<DropEnter>>", lambda e: self._hover(True))
            self.dnd_bind("<<DropLeave>>", lambda e: self._hover(False))
        self.after(100, self._poll)
        if self.engine:
            self.subtitle.configure(
                text=f"Convertissez et fusionnez vos documents.  ·  Moteur : {self.engine.name}")
        else:
            self.after(400, self._warn_no_office)

    def _set_icon(self) -> None:
        try:
            if sys.platform.startswith("win"):
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DocxToPDF.App")
                ico = resource_path("icon.ico")
                if ico.exists():
                    self.iconbitmap(str(ico))
        except Exception:
            pass

    # ------------------------------------------------------------------ UI --
    def _build(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # En-tête
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=32, pady=(28, 0))
        head.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(head, text="Docx → PDF", anchor="w", text_color=TEXT,
                     font=ctk.CTkFont(FONT, 28, "bold")).grid(row=0, column=0, sticky="w")
        self.subtitle = ctk.CTkLabel(
            head, text="Convertissez et fusionnez vos documents.",
            anchor="w", text_color=MUTED, font=ctk.CTkFont(FONT, 13))
        self.subtitle.grid(row=1, column=0, sticky="w")
        ctk.CTkButton(
            head, text="◐", width=40, height=40, corner_radius=20,
            fg_color=CARD, hover_color=BORDER, text_color=TEXT,
            border_width=1, border_color=BORDER, font=ctk.CTkFont(FONT, 16),
            command=self._toggle_theme).grid(row=0, column=1, rowspan=2, sticky="e")

        # Zone de dépôt
        self.drop = ctk.CTkFrame(self, fg_color=CARD, corner_radius=20,
                                 border_width=2, border_color=BORDER, height=140)
        self.drop.grid(row=1, column=0, sticky="ew", padx=32, pady=(22, 0))
        self.drop.grid_propagate(False)
        self.drop.grid_columnconfigure(0, weight=1)
        self.drop.grid_rowconfigure((0, 3), weight=1)
        self.drop_icon = ctk.CTkLabel(self.drop, text="⇪", text_color=ACCENT,
                                      font=ctk.CTkFont(FONT, 32))
        self.drop_icon.grid(row=1, column=0)
        self.drop_title = ctk.CTkLabel(
            self.drop,
            text="Déposez vos fichiers ici" if DND_OK else "Cliquez pour ajouter des fichiers",
            text_color=TEXT, font=ctk.CTkFont(FONT, 15, "bold"))
        self.drop_title.grid(row=2, column=0)
        self.drop_sub = ctk.CTkLabel(
            self.drop, text="ou cliquez pour parcourir  ·  Word, ODT, RTF et PDF",
            text_color=MUTED, font=ctk.CTkFont(FONT, 12))
        self.drop_sub.grid(row=3, column=0, pady=(0, 6), sticky="n")
        for w in (self.drop, self.drop_icon, self.drop_title, self.drop_sub):
            w.bind("<Button-1>", lambda e: self._browse())
            w.bind("<Enter>", lambda e: self._hover(True))
            w.bind("<Leave>", lambda e: self._hover(False))
            w.configure(cursor="hand2")

        # Liste
        self.list = ctk.CTkScrollableFrame(self, fg_color="transparent",
                                           scrollbar_button_color=BORDER,
                                           scrollbar_button_hover_color=MUTED)
        self.list.grid(row=2, column=0, sticky="nsew", padx=(32, 24), pady=(14, 0))
        self.list.grid_columnconfigure(0, weight=1)
        self.empty = ctk.CTkLabel(self.list, text="Aucun fichier pour le moment",
                                  text_color=MUTED, font=ctk.CTkFont(FONT, 13))
        self.empty.grid(row=0, column=0, pady=36)

        # Pied : options + actions
        foot = ctk.CTkFrame(self, fg_color=CARD, corner_radius=20,
                            border_width=1, border_color=BORDER)
        foot.grid(row=3, column=0, sticky="ew", padx=32, pady=(14, 28))
        foot.grid_columnconfigure(0, weight=1)

        # -- destination
        out = ctk.CTkFrame(foot, fg_color="transparent")
        out.grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 0))
        out.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(out, text="Enregistrer dans", text_color=MUTED,
                     font=ctk.CTkFont(FONT, 12)).grid(row=0, column=0, sticky="w")
        self.seg = ctk.CTkSegmentedButton(
            out, values=["Dossier d'origine", "Choisir un dossier…"],
            command=self._on_seg, corner_radius=10, height=32,
            fg_color=BG, unselected_color=BG, unselected_hover_color=BORDER,
            selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
            text_color=("#13141A", "#F3F4F7"), font=ctk.CTkFont(FONT, 12))
        self.seg.set("Dossier d'origine")
        self.seg.grid(row=0, column=2, sticky="e")
        self.out_label = ctk.CTkLabel(out, text="", text_color=MUTED, anchor="w",
                                      font=ctk.CTkFont(FONT, 11))
        self.out_label.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        # -- fusion
        mf = ctk.CTkFrame(foot, fg_color="transparent")
        mf.grid(row=1, column=0, sticky="ew", padx=20, pady=(12, 0))
        mf.grid_columnconfigure(1, weight=1)
        self.merge_switch = ctk.CTkSwitch(
            mf, text="Fusionner en un seul PDF", variable=self.merge_var,
            command=self._on_merge_toggle, progress_color=ACCENT,
            text_color=TEXT, font=ctk.CTkFont(FONT, 13, "bold"))
        self.merge_switch.grid(row=0, column=0, sticky="w")
        self.name_wrap = ctk.CTkFrame(mf, fg_color="transparent")
        self.name_wrap.grid(row=0, column=2, sticky="e")
        ctk.CTkLabel(self.name_wrap, text="Nom", text_color=MUTED,
                     font=ctk.CTkFont(FONT, 12)).pack(side="left", padx=(0, 8))
        self.name_entry = ctk.CTkEntry(
            self.name_wrap, width=190, height=32, corner_radius=10,
            fg_color=BG, border_color=BORDER, text_color=TEXT,
            font=ctk.CTkFont(FONT, 12))
        self.name_entry.insert(0, "Fusion")
        self.name_entry.pack(side="left")
        ctk.CTkLabel(self.name_wrap, text=".pdf", text_color=MUTED,
                     font=ctk.CTkFont(FONT, 12)).pack(side="left", padx=(6, 0))
        self.name_wrap.grid_remove()

        # -- progression + actions
        self.progress = ctk.CTkProgressBar(foot, height=6, corner_radius=3,
                                           fg_color=BORDER, progress_color=ACCENT)
        self.progress.set(0)
        self.progress.grid(row=2, column=0, sticky="ew", padx=20, pady=(16, 0))

        bar = ctk.CTkFrame(foot, fg_color="transparent")
        bar.grid(row=3, column=0, sticky="ew", padx=20, pady=(12, 18))
        bar.grid_columnconfigure(0, weight=1)
        self.info = ctk.CTkLabel(bar, text="Prêt", text_color=MUTED, anchor="w",
                                 font=ctk.CTkFont(FONT, 12))
        self.info.grid(row=0, column=0, sticky="w")
        self.open_btn = ctk.CTkButton(
            bar, text="Ouvrir le dossier", width=130, height=40, corner_radius=12,
            fg_color="transparent", hover_color=BORDER, text_color=TEXT,
            border_width=1, border_color=BORDER, font=ctk.CTkFont(FONT, 13),
            command=lambda: self.last_dir and open_folder(self.last_dir))
        self.clear_btn = ctk.CTkButton(
            bar, text="Vider", width=80, height=40, corner_radius=12,
            fg_color="transparent", hover_color=BORDER, text_color=MUTED,
            font=ctk.CTkFont(FONT, 13), command=self._clear)
        self.clear_btn.grid(row=0, column=2, padx=(0, 8))
        self.go = ctk.CTkButton(
            bar, text="Convertir", width=160, height=40, corner_radius=12,
            fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
            text_color_disabled="#C9CEFF",
            font=ctk.CTkFont(FONT, 14, "bold"), command=self._start)
        self.go.grid(row=0, column=3)
        self._refresh_out_label()
        self._sync()

    # ------------------------------------------------------------ Actions --
    def _toggle_theme(self) -> None:
        ctk.set_appearance_mode("light" if ctk.get_appearance_mode() == "Dark" else "dark")

    def _hover(self, on: bool) -> None:
        self.drop.configure(border_color=ACCENT if on else BORDER,
                            fg_color=CARD_HI if on else CARD)

    def _browse(self) -> None:
        if self.busy:
            return
        files = filedialog.askopenfilenames(
            title="Choisir des documents",
            filetypes=[("Documents et PDF", "*.docx *.doc *.dotx *.odt *.rtf *.pdf"),
                       ("Tous les fichiers", "*.*")])
        if files:
            self._add(expand_paths(files))

    def _on_drop(self, event) -> None:
        self._hover(False)
        if not self.busy:
            self._add(expand_paths(self.tk.splitlist(event.data)))

    def _add(self, paths: list[Path]) -> None:
        known = {r.path for r in self.rows}
        for p in paths:
            if p in known:
                continue
            self.rows.append(FileRow(self.list, p, self._remove, self._move))
            known.add(p)
        self._regrid()
        self._sync()

    def _remove(self, row: FileRow) -> None:
        if self.busy:
            return
        self.rows.remove(row)
        row.destroy()
        self._regrid()
        self._sync()

    def _move(self, row: FileRow, delta: int) -> None:
        if self.busy:
            return
        i = self.rows.index(row)
        j = i + delta
        if 0 <= j < len(self.rows):
            self.rows[i], self.rows[j] = self.rows[j], self.rows[i]
            self._regrid()

    def _regrid(self) -> None:
        merge = self.merge_var.get()
        n = len(self.rows)
        for i, r in enumerate(self.rows):
            r.grid(row=i + 1, column=0, sticky="ew", pady=4)
            r.set_merge(merge, i + 1, i == 0, i == n - 1)

    def _clear(self) -> None:
        if self.busy:
            return
        for r in self.rows:
            r.destroy()
        self.rows.clear()
        self.progress.set(0)
        self.open_btn.grid_forget()
        self._sync()

    def _pending(self) -> list[FileRow]:
        if self.merge_var.get():
            return list(self.rows)
        return [r for r in self.rows if r.state != "done" and not r.is_pdf]

    def _sync(self) -> None:
        merge = self.merge_var.get()
        n = len(self.rows)
        if n:
            self.empty.grid_forget()
        else:
            self.empty.grid(row=0, column=0, pady=36)

        # PDF déjà au bon format : ignorés hors mode fusion
        if not self.busy:
            for r in self.rows:
                if r.state in ("queued", "skipped"):
                    r.set_state("skipped" if (r.is_pdf and not merge) else "queued")

        pending = self._pending()
        if merge:
            msg = ("Prêt" if not n else
                   f"{n} fichier{'s' if n > 1 else ''} · fusionnés dans l'ordre affiché"
                   if n > 1 else "Ajoutez au moins 2 fichiers")
            label = f"Fusionner ({n})" if n else "Fusionner"
            enabled = n >= 2
        else:
            msg = "Prêt" if not n else (
                f"{n} fichier{'s' if n > 1 else ''} · {len(pending)} à convertir")
            label = f"Convertir ({len(pending)})" if pending else "Convertir"
            enabled = bool(pending)
        self.info.configure(text=msg, text_color=MUTED)
        self.go.configure(text=label,
                          state="normal" if enabled and not self.busy else "disabled")

    def _on_seg(self, value: str) -> None:
        if value.startswith("Choisir"):
            d = filedialog.askdirectory(title="Dossier de destination")
            if d:
                self.out_dir = Path(d)
            else:
                self.seg.set("Dossier d'origine")
                self.out_dir = None
        else:
            self.out_dir = None
        self._refresh_out_label()

    def _on_merge_toggle(self) -> None:
        if self.merge_var.get():
            self.name_wrap.grid()
        else:
            self.name_wrap.grid_remove()
        self._regrid()
        self._refresh_out_label()
        self._sync()

    def _refresh_out_label(self) -> None:
        if self.out_dir:
            text = f"→ {self.out_dir}"
        elif self.merge_var.get():
            text = "Le PDF fusionné sera créé dans le dossier du premier fichier."
        else:
            text = "Les PDF seront créés à côté de chaque document."
        self.out_label.configure(text=text)

    def _warn_no_office(self) -> None:
        if messagebox.askyesno(
                APP_NAME,
                "Aucun moteur de conversion trouvé.\n\n"
                "Installez Microsoft Word ou LibreOffice pour convertir des documents "
                "Word (la fusion de PDF existants fonctionne sans).\n\n"
                "Ouvrir la page de téléchargement de LibreOffice ?"):
            webbrowser.open("https://www.libreoffice.org/download/download-libreoffice/")

    # --------------------------------------------------------- Traitement --
    def _start(self) -> None:
        if self.busy:
            return
        merge = self.merge_var.get()
        todo = self._pending()
        if not todo:
            return
        if not self.engine and any(not r.is_pdf for r in todo):
            self._warn_no_office()
            return

        merge_name = None
        if merge:
            if len(todo) < 2:
                return
            merge_name = safe_name(self.name_entry.get())

        self.busy = True
        self.final_msg = None
        self.run_has_output = False
        self.open_btn.grid_forget()
        self.progress.set(0)
        self.go.configure(state="disabled", text="Traitement…")
        self.clear_btn.configure(state="disabled")
        for r in todo:
            r.set_state("queued")
        threading.Thread(target=self._worker, args=(todo, self.out_dir, merge_name),
                         daemon=True).start()

    def _open_engine(self) -> Engine | None:
        for cand in self.engines:
            try:
                cand.open()
                return cand
            except Exception:
                cand.close()
        return None

    def _worker(self, todo: list[FileRow], out_dir: Path | None,
                merge_name: str | None) -> None:
        total = len(todo)
        engine = None
        tmp: Path | None = None
        try:
            if any(not r.is_pdf for r in todo):
                engine = self._open_engine()
                if engine is None:
                    for i, row in enumerate(todo, 1):
                        self.q.put(("err", row, "Aucun moteur disponible", i, total))
                    return

            if merge_name:
                tmp = Path(tempfile.mkdtemp(prefix="docx2pdf_merge_"))
            parts: list[tuple[Path, str]] = []
            failed = 0

            for i, row in enumerate(todo, 1):
                self.q.put(("start", row, i, total))
                try:
                    if merge_name:
                        if row.is_pdf:
                            pdf = row.path
                        else:
                            pdf = tmp / f"{i:03d}.pdf"
                            engine.convert(row.path, pdf)
                        parts.append((pdf, row.path.stem))
                        self.q.put(("part", row, i, total))
                    else:
                        dst = unique_path((out_dir or row.path.parent) / f"{row.path.stem}.pdf")
                        engine.convert(row.path, dst)
                        self.q.put(("ok", row, dst, i, total))
                except Exception as exc:
                    failed += 1
                    self.q.put(("err", row, str(exc), i, total))

            if merge_name:
                if failed:
                    self.q.put(("final", "Fusion annulée : corrigez ou retirez les fichiers en échec.", False))
                else:
                    self.q.put(("merging",))
                    try:
                        dst = unique_path((out_dir or todo[0].path.parent) / f"{merge_name}.pdf")
                        pages = merge_pdfs(parts, dst)
                        self.q.put(("merged", dst, pages))
                    except Exception as exc:
                        self.q.put(("final", f"Fusion impossible : {exc}", False))
        finally:
            if engine:
                engine.close()
            if tmp:
                shutil.rmtree(tmp, ignore_errors=True)
            self.q.put(("end",))

    def _poll(self) -> None:
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == "start":
                    _, row, i, total = msg
                    row.set_state("working")
                    self.info.configure(text=f"Traitement {i}/{total} — {row.path.name}",
                                        text_color=MUTED)
                elif kind == "ok":
                    _, row, dst, i, total = msg
                    row.set_state("done")
                    self.last_dir = dst.parent
                    self.run_has_output = True
                    self.progress.set(i / total)
                elif kind == "part":
                    _, row, i, total = msg
                    row.set_state("done", "✓ Prêt")
                    self.progress.set(i / (total + 1))
                elif kind == "err":
                    _, row, err, i, total = msg
                    row.set_state("error", "✕ Échec")
                    self.progress.set(i / total)
                elif kind == "merging":
                    self.info.configure(text="Fusion des documents…", text_color=MUTED)
                elif kind == "merged":
                    _, dst, pages = msg
                    for r in self.rows:
                        if r.state == "done":
                            r.set_state("done", "✓ Fusionné")
                    self.last_dir = dst.parent
                    self.run_has_output = True
                    self.progress.set(1)
                    self.final_msg = (f"✓ {dst.name} · {pages} page{'s' if pages > 1 else ''}", GREEN)
                elif kind == "final":
                    self.final_msg = (msg[1], RED)
                elif kind == "end":
                    self.busy = False
                    self.clear_btn.configure(state="normal")
                    ok = sum(1 for r in self.rows if r.state == "done")
                    bad = sum(1 for r in self.rows if r.state == "error")
                    self._sync()
                    if self.final_msg:
                        self.info.configure(text=self.final_msg[0], text_color=self.final_msg[1])
                    else:
                        self.info.configure(
                            text=f"✓ {ok} converti{'s' if ok > 1 else ''}"
                                 + (f" · {bad} échec{'s' if bad > 1 else ''}" if bad else ""),
                            text_color=GREEN if not bad else RED)
                    if self.last_dir and self.run_has_output:
                        self.open_btn.grid(row=0, column=1, padx=(0, 8))
        except queue.Empty:
            pass
        self.after(80, self._poll)


if __name__ == "__main__":
    App().mainloop()
