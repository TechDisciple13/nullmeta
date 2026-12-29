"""NullMeta — interface graphique (Tkinter)."""

from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from cleaner import LEGACY_EXT, SUPPORTED_EXT, CleanError, clean_file, inspect_file
from version import __version__

try:  # glisser-déposer (facultatif)
    from tkinterdnd2 import DND_FILES, TkinterDnD
    BaseTk = TkinterDnD.Tk
    HAS_DND = True
except Exception:  # pragma: no cover
    BaseTk = tk.Tk
    HAS_DND = False

GREEN = "#1f7a4d"


def resource(name: str) -> str:
    """Chemin d'un fichier fourni avec l'appli (dans le .exe ou dans assets/)."""
    base = getattr(sys, "_MEIPASS", os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets"))
    return os.path.join(base, name)


class App(BaseTk):
    def __init__(self):
        super().__init__()
        self.title(f"NullMeta {__version__} — Zéro métadonnée. Zéro trace.")
        try:
            self.iconbitmap(resource("nullmeta.ico"))
        except tk.TclError:
            pass
        self.geometry("860x600")
        self.minsize(700, 480)
        self.files: list[str] = []
        self.events: queue.Queue = queue.Queue()
        self.working = False

        self.overwrite = tk.BooleanVar(value=False)
        self.remove_rsid = tk.BooleanVar(value=True)

        self._build()
        self.after(100, self._poll)

    # ------------------------------------------------------------------ UI
    def _build(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Big.TButton", font=("Segoe UI", 11, "bold"), padding=(18, 8))
        style.configure("Title.TLabel", font=("Segoe UI", 15, "bold"), foreground=GREEN)

        top = ttk.Frame(self, padding=(14, 12, 14, 4))
        top.pack(fill="x")
        ttk.Label(top, text="NullMeta", style="Title.TLabel").pack(anchor="w")
        hint = ("Supprime l'auteur, la société, les dates, les auteurs des commentaires et "
                "révisions, les chemins locaux et les données EXIF/GPS des fichiers Word, Excel, "
                "PowerPoint, PDF, XML et des photos JPEG/PNG.\n"
                "« Inspecter » montre ce qu'un fichier contient, sans rien modifier.")
        if HAS_DND:
            hint += "\nGlissez-déposez vos fichiers ou dossiers dans la liste ci-dessous."
        ttk.Label(top, text=hint, wraplength=820, foreground="#444").pack(anchor="w", pady=(4, 0))

        bar = ttk.Frame(self, padding=(14, 8))
        bar.pack(fill="x")
        ttk.Button(bar, text="Ajouter des fichiers…", command=self.add_files).pack(side="left")
        ttk.Button(bar, text="Ajouter un dossier…", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(bar, text="Retirer la sélection", command=self.remove_selected).pack(side="left")
        ttk.Button(bar, text="Vider la liste", command=self.clear).pack(side="left", padx=6)

        paned = ttk.PanedWindow(self, orient="vertical")
        paned.pack(fill="both", expand=True, padx=14)

        list_frame = ttk.Frame(paned)
        self.tree = ttk.Treeview(list_frame, columns=("type", "status"), selectmode="extended")
        self.tree.heading("#0", text="Fichier")
        self.tree.heading("type", text="Type")
        self.tree.heading("status", text="Statut")
        self.tree.column("#0", width=520)
        self.tree.column("type", width=70, anchor="center")
        self.tree.column("status", width=200)
        self.tree.tag_configure("ok", foreground=GREEN)
        self.tree.tag_configure("err", foreground="#b3261e")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        paned.add(list_frame, weight=3)

        log_frame = ttk.LabelFrame(paned, text="Journal : métadonnées trouvées et supprimées", padding=4)
        self.log = tk.Text(log_frame, height=9, wrap="word", font=("Consolas", 9),
                           state="disabled", relief="flat", background="#fafafa")
        lsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=lsb.set)
        self.log.tag_configure("file", font=("Consolas", 9, "bold"))
        self.log.tag_configure("err", foreground="#b3261e")
        self.log.tag_configure("ok", foreground=GREEN)
        self.log.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        paned.add(log_frame, weight=2)

        bottom = ttk.Frame(self, padding=(14, 10))
        bottom.pack(fill="x")
        opts = ttk.Frame(bottom)
        opts.pack(side="left")
        ttk.Checkbutton(opts, variable=self.overwrite,
                        text="Écraser les fichiers originaux (sinon une copie « _clean » est créée)"
                        ).pack(anchor="w")
        ttk.Checkbutton(opts, variable=self.remove_rsid,
                        text="Word : supprimer aussi les marqueurs d'édition (rsid)").pack(anchor="w")
        self.progress = ttk.Progressbar(bottom, length=140, mode="determinate")
        self.progress.pack(side="right", padx=(10, 0))
        self.clean_btn = ttk.Button(bottom, text="Nettoyer", style="Big.TButton", command=self.start)
        self.clean_btn.pack(side="right")
        self.inspect_btn = ttk.Button(bottom, text="Inspecter", command=self.start_inspect)
        self.inspect_btn.pack(side="right", padx=(0, 8))

        if HAS_DND:
            for widget in (self.tree, self):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)

    # -------------------------------------------------------------- fichiers
    def _add_paths(self, paths):
        added = 0
        for path in paths:
            if os.path.isdir(path):
                for folder, _, names in os.walk(path):
                    for n in sorted(names):
                        added += self._add_one(os.path.join(folder, n), quiet=True)
            else:
                added += self._add_one(path)
        return added

    def _add_one(self, path: str, quiet: bool = False) -> int:
        path = os.path.abspath(path)
        ext = os.path.splitext(path)[1].lower()
        if path in self.files:
            return 0
        if ext not in SUPPORTED_EXT and ext not in LEGACY_EXT:
            if not quiet:
                self._write_log(f"Ignoré (format non pris en charge) : {path}\n", "err")
            return 0
        if os.path.splitext(path)[0].endswith("_clean"):
            if quiet:
                return 0
        self.files.append(path)
        self.tree.insert("", "end", iid=path, text=path, values=(ext[1:].upper(), "En attente"))
        return 1

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Choisir les fichiers à nettoyer",
            filetypes=[("Fichiers pris en charge",
                        " ".join("*" + e for e in sorted(SUPPORTED_EXT))),
                       ("Tous les fichiers", "*.*")])
        self._add_paths(paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="Choisir un dossier")
        if folder:
            n = self._add_paths([folder])
            self._write_log(f"{n} fichier(s) ajouté(s) depuis {folder}\n")

    def remove_selected(self):
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.files.remove(iid)

    def clear(self):
        if self.working:
            return
        self.tree.delete(*self.tree.get_children())
        self.files.clear()

    def _on_drop(self, event):
        self._add_paths(self.tk.splitlist(event.data))

    # ------------------------------------------------------------ nettoyage
    def start(self):
        if self.working:
            return
        todo = [f for f in self.files if self.tree.set(f, "status") != "Nettoyé ✔"]
        if not todo:
            messagebox.showinfo("Rien à faire", "Ajoutez d'abord des fichiers à nettoyer.")
            return
        if self.overwrite.get() and not messagebox.askyesno(
                "Confirmer", f"Les {len(todo)} fichier(s) originaux vont être remplacés par leur "
                             "version nettoyée. Continuer ?"):
            return
        self._run(todo, inspect=False)

    def start_inspect(self):
        if self.working:
            return
        todo = list(self.tree.selection()) or list(self.files)
        if not todo:
            messagebox.showinfo("Rien à faire", "Ajoutez d'abord des fichiers à inspecter.")
            return
        self._run(todo, inspect=True)

    def _run(self, todo, inspect):
        self.working = True
        self.clean_btn.state(["disabled"])
        self.inspect_btn.state(["disabled"])
        self.progress.configure(maximum=len(todo), value=0)
        if inspect:
            self._write_log("\n— Inspection (aucun fichier n'est modifié) —\n", "file")
        threading.Thread(target=self._worker, args=(todo, inspect, self.overwrite.get(),
                                                    self.remove_rsid.get()), daemon=True).start()

    def _worker(self, todo, inspect, overwrite, remove_rsid):
        for path in todo:
            self.events.put(("status", path, "Analyse…" if inspect else "En cours…", ""))
            try:
                if inspect:
                    self.events.put(("inspected", path, None, inspect_file(path, remove_rsid)))
                    continue
                dst, report = clean_file(path, overwrite=overwrite, remove_rsid=remove_rsid)
                self.events.put(("done", path, dst, report))
            except CleanError as exc:
                self.events.put(("error", path, str(exc), None))
            except Exception as exc:  # erreur inattendue
                self.events.put(("error", path, f"Erreur inattendue : {exc}", None))
        self.events.put(("finished", None, None, None))

    def _poll(self):
        try:
            while True:
                kind, path, a, b = self.events.get_nowait()
                if kind == "status":
                    self.tree.set(path, "status", a)
                elif kind == "done":
                    self.tree.set(path, "status", "Nettoyé ✔")
                    self.tree.item(path, tags=("ok",))
                    self.progress.step(1)
                    self._write_log(f"\n{os.path.basename(path)}", "file")
                    self._write_log(f"  →  {a}\n")
                    if b:
                        for line in b:
                            self._write_log(f"   • {line}\n")
                    else:
                        self._write_log("   • Aucune métadonnée personnelle trouvée\n", "ok")
                elif kind == "inspected":
                    n = len(b)
                    self.tree.set(path, "status", f"À nettoyer : {n} élément(s)" if n else "Déjà propre")
                    self.tree.item(path, tags=() if n else ("ok",))
                    self.progress.step(1)
                    self._write_log(f"\n{os.path.basename(path)}\n", "file")
                    for line in b:
                        self._write_log(f"   • {line}\n")
                    if not n:
                        self._write_log("   • Aucune métadonnée personnelle trouvée\n", "ok")
                elif kind == "error":
                    self.tree.set(path, "status", "Échec")
                    self.tree.item(path, tags=("err",))
                    self.progress.step(1)
                    self._write_log(f"\n{os.path.basename(path)} : {a}\n", "err")
                elif kind == "finished":
                    self.working = False
                    self.clean_btn.state(["!disabled"])
                    self.inspect_btn.state(["!disabled"])
                    self._write_log("\nTerminé.\n", "ok")
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _write_log(self, text, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", text, tag)
        self.log.see("end")
        self.log.configure(state="disabled")


def main():
    if sys.platform == "win32":
        try:  # rendu net sur les écrans haute résolution
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    app = App()
    if len(sys.argv) > 1:  # fichiers déposés sur l'icône du .exe
        app._add_paths(sys.argv[1:])
    app.mainloop()


if __name__ == "__main__":
    main()
