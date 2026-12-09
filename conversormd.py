import ctypes
import os
import queue
import sys
import threading
import webbrowser
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinterdnd2 import DND_FILES, TkinterDnD

# Corrección de pixelado / Escalado High-DPI en Windows
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

GITHUB_URL = "https://github.com/imtom100506/ConversorMD"

SUPPORTED_EXTENSIONS = {
    ".pdf", ".docx", ".pptx", ".xlsx", ".xls", ".html", ".htm",
    ".txt", ".csv", ".json", ".xml", ".epub", ".ipynb", ".msg", ".zip",
}

# Paleta de colores
BG = "#f8fafc"
SURFACE = "#ffffff"
BORDER = "#e2e8f0"
TEXT = "#0f172a"
MUTED = "#64748b"
ACCENT = "#2563eb"
OK = "#16a34a"
ERROR = "#dc2626"


def open_path(path: Path):
    """Abre un archivo o carpeta con la aplicación predeterminada del sistema."""
    if sys.platform == "win32":
        os.startfile(path)
    else:
        webbrowser.open(path.as_uri())


class MarkdownConverterApp:
    def __init__(self, root: TkinterDnD.Tk):
        self.root = root
        self.root.title("ConversorMD")
        self.root.geometry("680x620")
        self.root.minsize(560, 520)
        self.root.configure(bg=BG)

        self.engine = None
        self.files_queue = []      # Se mantiene el orden en que se añaden
        self.results = {}          # Ruta original -> archivo .md generado
        self.output_dir = None
        self.is_processing = False
        self.ui_events = queue.Queue()  # Mensajes del hilo de conversión a la interfaz

        self._setup_theme()
        self._build_ui()
        self._poll_ui_events()

    def _setup_theme(self):
        self.style = ttk.Style(self.root)
        if "vista" in self.style.theme_names():
            self.style.theme_use("vista")
        elif "clam" in self.style.theme_names():
            self.style.theme_use("clam")

        self.style.configure(".", font=("Segoe UI", 9), background=BG)

        self.style.configure("Standard.TButton", font=("Segoe UI", 9), padding=(8, 5))
        self.style.configure("TLabel", background=BG, foreground="#1e293b")
        self.style.configure("Muted.TLabel", background=BG, foreground=MUTED)
        self.style.configure("TLabelframe", background=BG)
        self.style.configure("TLabelframe.Label", font=("Segoe UI", 9, "bold"), foreground="#334155", background=BG)
        self.style.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
        self.style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build_ui(self):
        # 1. Cabecera
        header_frame = tk.Frame(self.root, bg=SURFACE, bd=0, highlightthickness=1, highlightbackground=BORDER)
        header_frame.pack(fill="x", side="top")

        title_box = tk.Frame(header_frame, bg=SURFACE)
        title_box.pack(side="left", padx=20, pady=12)

        tk.Label(
            title_box, text="ConversorMD",
            font=("Segoe UI", 13, "bold"), fg=TEXT, bg=SURFACE
        ).pack(side="left")

        tk.Label(
            title_box, text="Developed by Tom",
            font=("Segoe UI", 9, "italic"), fg=MUTED, bg=SURFACE
        ).pack(side="left", padx=(8, 0), pady=(3, 0))

        lbl_github = tk.Label(
            header_frame, text="GitHub ↗",
            font=("Segoe UI", 9, "bold"), fg=ACCENT, bg=SURFACE, cursor="hand2"
        )
        lbl_github.pack(side="right", padx=20, pady=12)
        lbl_github.bind("<Button-1>", lambda e: webbrowser.open_new_tab(GITHUB_URL))
        lbl_github.bind("<Enter>", lambda e: lbl_github.configure(font=("Segoe UI", 9, "bold underline")))
        lbl_github.bind("<Leave>", lambda e: lbl_github.configure(font=("Segoe UI", 9, "bold")))

        # Contenedor principal
        main_container = tk.Frame(self.root, bg=BG)
        main_container.pack(fill="both", expand=True, padx=20, pady=15)

        # 2. Zona de arrastrar y soltar (también se puede hacer clic)
        self.drop_frame = tk.Frame(
            main_container, bg="#f1f5f9", cursor="hand2",
            highlightthickness=2, highlightbackground="#cbd5e1"
        )
        self.drop_frame.pack(fill="x", pady=(0, 10), ipady=14)

        self.drop_label = tk.Label(
            self.drop_frame,
            text="Arrastra tus archivos aquí o haz clic para buscarlos",
            bg="#f1f5f9", fg="#334155", font=("Segoe UI", 10, "bold"), cursor="hand2"
        )
        self.drop_label.pack(expand=True, pady=(4, 0))

        self.drop_hint = tk.Label(
            self.drop_frame,
            text="PDF, Word, PowerPoint, Excel, HTML, EPUB, CSV, JSON, XML y más",
            bg="#f1f5f9", fg=MUTED, font=("Segoe UI", 9), cursor="hand2"
        )
        self.drop_hint.pack(expand=True)

        for widget in (self.drop_frame, self.drop_label, self.drop_hint):
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
            widget.dnd_bind("<<DropEnter>>", lambda e: self._highlight_drop(True))
            widget.dnd_bind("<<DropLeave>>", lambda e: self._highlight_drop(False))
            widget.bind("<Button-1>", lambda e: self._browse_files())

        # 3. Carpeta de destino
        dest_frame = ttk.LabelFrame(main_container, text=" Ubicación de guardado ", padding=10)
        dest_frame.pack(fill="x", pady=(0, 10))

        self.lbl_dest = ttk.Label(dest_frame, foreground=ACCENT)
        self.lbl_dest.pack(side="left", fill="x", expand=True)
        self.lbl_dest.bind("<Configure>", lambda e: self.lbl_dest.configure(wraplength=e.width))

        self.btn_reset_dest = ttk.Button(dest_frame, text="Restablecer", style="Standard.TButton", command=self._reset_output_dir)
        self.btn_reset_dest.pack(side="right", padx=(6, 0))

        ttk.Button(dest_frame, text="Cambiar carpeta...", style="Standard.TButton", command=self._choose_output_dir).pack(side="right", padx=(10, 0))

        self._update_dest_label()

        # 4. Barra de progreso, estado y botón de conversión (fijos abajo)
        bottom_frame = ttk.Frame(main_container)
        bottom_frame.pack(side="bottom", fill="x")

        self.progress = ttk.Progressbar(bottom_frame, mode="determinate")
        self.progress.pack(fill="x", pady=(10, 4))

        self.lbl_status = ttk.Label(bottom_frame, text="Añade archivos para empezar.", style="Muted.TLabel")
        self.lbl_status.pack(fill="x")

        # Botón tk (no ttk) para que el color azul se respete con el tema de Windows
        self.btn_convert = tk.Button(
            bottom_frame, text="Convertir a Markdown", command=self._start_conversion_thread,
            font=("Segoe UI", 10, "bold"), bg=ACCENT, fg="#ffffff",
            activebackground="#1d4ed8", activeforeground="#ffffff",
            disabledforeground="#e2e8f0", relief="flat", bd=0, pady=8, cursor="hand2"
        )
        self.btn_convert.pack(fill="x", pady=(8, 0))
        self.btn_convert.bind("<Enter>", lambda e: self.btn_convert["state"] == "normal" and self.btn_convert.configure(bg="#1d4ed8"))
        self.btn_convert.bind("<Leave>", lambda e: self.btn_convert.configure(bg=ACCENT if self.btn_convert["state"] == "normal" else "#94a3b8"))

        # 5. Lista de archivos con su estado
        list_header = ttk.Frame(main_container)
        list_header.pack(fill="x", pady=(0, 4))

        self.lbl_queue_count = ttk.Label(list_header, text="Archivos en cola: 0", font=("Segoe UI", 9, "bold"))
        self.lbl_queue_count.pack(side="left")

        self.btn_clear = ttk.Button(list_header, text="Limpiar lista", style="Standard.TButton", command=self._clear_queue)
        self.btn_clear.pack(side="right")

        self.btn_remove = ttk.Button(list_header, text="Quitar seleccionados", style="Standard.TButton", command=self._remove_selected)
        self.btn_remove.pack(side="right", padx=(0, 6))

        list_container = tk.Frame(main_container, bg=BORDER, bd=0, highlightthickness=1, highlightbackground=BORDER)
        list_container.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(list_container, columns=("file", "status"), show="headings", selectmode="extended", height=6)
        self.tree.heading("file", text="Archivo", anchor="w")
        self.tree.heading("status", text="Estado", anchor="w")
        self.tree.column("file", anchor="w", width=300)
        self.tree.column("status", anchor="w", width=220)
        self.tree.tag_configure("ok", foreground=OK)
        self.tree.tag_configure("error", foreground=ERROR)
        self.tree.tag_configure("working", foreground=ACCENT)

        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)

        self.tree.bind("<Delete>", lambda e: self._remove_selected())
        self.tree.bind("<Double-1>", self._open_result)


    # ---------- Utilidades de interfaz ----------

    def _ui(self, func, *args):
        """Pide al hilo principal que ejecute una función (Tkinter no es seguro entre hilos)."""
        self.ui_events.put((func, args))

    def _poll_ui_events(self):
        while True:
            try:
                func, args = self.ui_events.get_nowait()
            except queue.Empty:
                break
            func(*args)
        self.root.after(50, self._poll_ui_events)

    def _highlight_drop(self, active: bool):
        bg = "#e2e8f0" if active else "#f1f5f9"
        self.drop_frame.configure(bg=bg, highlightbackground=ACCENT if active else "#cbd5e1")
        self.drop_label.configure(bg=bg)
        self.drop_hint.configure(bg=bg)

    def _set_status(self, message: str):
        self.lbl_status.config(text=message)

    def _set_row(self, path: Path, status: str, tag: str = ""):
        iid = str(path)
        if self.tree.exists(iid):
            self.tree.item(iid, values=(path.name, status), tags=(tag,) if tag else ())
            self.tree.see(iid)

    def _update_count(self):
        self.lbl_queue_count.config(text=f"Archivos en cola: {len(self.files_queue)}")

    def _update_dest_label(self):
        if self.output_dir:
            self.lbl_dest.config(text=f"Destino: {self.output_dir}")
            self.btn_reset_dest.state(["!disabled"])
        else:
            self.lbl_dest.config(text="Destino: misma carpeta que los archivos originales")
            self.btn_reset_dest.state(["disabled"])

    def _set_controls_enabled(self, enabled: bool):
        state = ["!disabled"] if enabled else ["disabled"]
        for button in (self.btn_clear, self.btn_remove):
            button.state(state)
        self.btn_convert.configure(
            state="normal" if enabled else "disabled",
            bg=ACCENT if enabled else "#94a3b8"
        )

    # ---------- Gestión de la cola ----------

    def _add_paths_to_queue(self, paths):
        if self.is_processing:
            self._set_status("Espera a que termine la conversión para añadir más archivos.")
            return

        added = 0
        skipped = 0
        repeated = 0
        for p_str in paths:
            path = Path(p_str)
            if path.is_dir():
                candidates = sorted(p for p in path.iterdir() if p.is_file())
            else:
                candidates = [path]

            for file in candidates:
                if file.suffix.lower() not in SUPPORTED_EXTENSIONS:
                    skipped += 1
                    continue
                if file in self.files_queue:
                    repeated += 1
                    continue
                # Si ya se convirtió en una tanda anterior, se quita esa fila
                if self.tree.exists(str(file)):
                    self.tree.delete(str(file))
                    self.results.pop(file, None)
                self.files_queue.append(file)
                self.tree.insert("", "end", iid=str(file), values=(file.name, "En cola"))
                added += 1

        self._update_count()
        if not (added or skipped or repeated):
            self._set_status("No se encontraron archivos compatibles.")
            return
        message = f"Se agregaron {added} archivo(s)."
        if repeated:
            message += f" {repeated} ya estaba(n) en la lista."
        if skipped:
            message += f" {skipped} ignorado(s) por formato no compatible."
        self._set_status(message)

    def _on_drop(self, event):
        self._highlight_drop(False)
        self._add_paths_to_queue(self.root.tk.splitlist(event.data))

    def _browse_files(self):
        if self.is_processing:
            return
        patterns = " ".join(f"*{ext}" for ext in sorted(SUPPORTED_EXTENSIONS))
        types = [("Archivos soportados", patterns), ("Todos los archivos", "*.*")]
        files = filedialog.askopenfilenames(title="Seleccionar archivos", filetypes=types)
        if files:
            self._add_paths_to_queue(files)

    def _choose_output_dir(self):
        selected = filedialog.askdirectory(title="Seleccionar carpeta de destino")
        if selected:  # Si se cancela, se mantiene el destino actual
            self.output_dir = Path(selected)
            self._update_dest_label()

    def _reset_output_dir(self):
        self.output_dir = None
        self._update_dest_label()

    def _remove_selected(self):
        if self.is_processing:
            return
        for iid in self.tree.selection():
            path = Path(iid)
            if path in self.files_queue:
                self.files_queue.remove(path)
            self.results.pop(path, None)
            self.tree.delete(iid)
        self._update_count()

    def _clear_queue(self):
        if self.is_processing:
            return
        self.files_queue.clear()
        self.results.clear()
        self.tree.delete(*self.tree.get_children())
        self._update_count()
        self.progress["value"] = 0
        self._set_status("Lista vacía.")

    def _open_result(self, event):
        iid = self.tree.identify_row(event.y)
        dest = self.results.get(Path(iid)) if iid else None
        if dest and dest.exists():
            open_path(dest)

    # ---------- Conversión ----------

    def _start_conversion_thread(self):
        if self.is_processing:
            return
        if not self.files_queue:
            messagebox.showwarning("Atención", "No hay archivos en la cola para convertir.")
            return

        self.is_processing = True
        self._set_controls_enabled(False)
        self.progress["maximum"] = len(self.files_queue)
        self.progress["value"] = 0
        threading.Thread(target=self._process_queue, args=(list(self.files_queue),), daemon=True).start()

    @staticmethod
    def _unique_destination(target_dir: Path, source: Path, used: set) -> Path:
        """Evita sobrescribir: si 'informe.md' ya existe, usa 'informe (pdf).md', 'informe (2).md'..."""
        dest = target_dir / f"{source.stem}.md"
        if dest.exists() or dest in used:
            dest = target_dir / f"{source.stem} ({source.suffix.lstrip('.').lower()}).md"
        counter = 2
        while dest.exists() or dest in used:
            dest = target_dir / f"{source.stem} ({counter}).md"
            counter += 1
        return dest

    def _process_queue(self, file_list: list):
        success = 0
        errors = 0
        folders = set()
        used = set()
        total = len(file_list)

        try:
            if self.engine is None:
                self._ui(self._set_status, "Inicializando motor de conversión...")
                from markitdown import MarkItDown
                self.engine = MarkItDown()

            for idx, file_path in enumerate(file_list, 1):
                self._ui(self._set_status, f"Convirtiendo {idx} de {total}: {file_path.name}")
                self._ui(self._set_row, file_path, "Convirtiendo...", "working")
                try:
                    result = self.engine.convert(str(file_path))

                    target_dir = self.output_dir or file_path.parent
                    target_dir.mkdir(parents=True, exist_ok=True)

                    dest_file = self._unique_destination(target_dir, file_path, used)
                    dest_file.write_text(result.markdown, encoding="utf-8")
                    used.add(dest_file)
                    folders.add(target_dir)
                    self.results[file_path] = dest_file

                    success += 1
                    self._ui(self._set_row, file_path, f"✓ {dest_file.name}", "ok")
                except Exception as e:
                    errors += 1
                    reason = (str(e).strip().splitlines() or [type(e).__name__])[0]
                    self._ui(self._set_row, file_path, f"✗ {reason[:150]}", "error")

                self._ui(self.progress.configure, {"value": idx})
        except Exception as e:
            self._ui(messagebox.showerror, "Error", f"No se pudo iniciar el motor de conversión:\n{e}")
        finally:
            self._ui(self._finish_processing, file_list, success, errors, folders)

    def _finish_processing(self, file_list: list, success: int, errors: int, folders: set):
        # Solo se quitan de la cola los convertidos; los fallidos quedan para reintentar
        for path in file_list:
            if path in self.results and path in self.files_queue:
                self.files_queue.remove(path)

        self.is_processing = False
        self._set_controls_enabled(True)
        self._update_count()
        if success == 0 and errors == 0:
            self._set_status("No se pudo realizar la conversión.")
            return

        self._set_status(f"Completado. Correctos: {success} | Fallidos: {errors}. Doble clic en un archivo para abrirlo.")

        message = f"Conversión terminada.\nCorrectos: {success}\nFallidos: {errors}"
        if len(folders) == 1:
            if messagebox.askyesno("Finalizado", message + "\n\n¿Abrir la carpeta de destino?"):
                open_path(next(iter(folders)))
        else:
            messagebox.showinfo("Finalizado", message)


if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = MarkdownConverterApp(root)
    root.mainloop()
