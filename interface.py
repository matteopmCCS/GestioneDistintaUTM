"""Interfaccia Tk per mostrare fase, avanzamento e log dell'elaborazione."""

from contextlib import redirect_stderr, redirect_stdout
import os
from pathlib import Path
import queue
import sys
import threading
from time import perf_counter
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from path_preferences import load_paths, save_path
from template_paths import TEMPLATE_DIRECTORY
from workbook_name import resolve_workbook


class _QueueWriter:
    def __init__(self, events, event_type):
        self.events = events
        self.event_type = event_type

    def write(self, text):
        if text:
            self.events.put((self.event_type, text))
        return len(text)

    def flush(self):
        pass


def _application_folder():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def launch(run_pipeline):
    events = queue.Queue()
    root = tk.Tk()
    title = "Generatore distinta UTM"
    root.title(title)
    root.geometry("820x640")
    root.minsize(680, 510)

    paths = load_paths()
    selection_var = tk.StringVar(value=paths.get("distinta", str(_application_folder())))
    template_var = tk.StringVar(value=paths.get("modelli", str(TEMPLATE_DIRECTORY)))
    initial_directory = Path.cwd()
    status_var = tk.StringVar(value="Pronto. Seleziona la distinta da elaborare.")
    phase_var = tk.StringVar(value="Nessuna operazione in corso")
    elapsed_var = tk.StringVar(value="Tempo di elaborazione: —")
    is_running = False
    started_at = None
    worker = None
    workbook_check_running = False
    remember_selection = False
    show_selection_error = False

    container = ttk.Frame(root, padding=16)
    container.pack(fill="both", expand=True)
    ttk.Label(container, text=title, font=("Segoe UI", 18, "bold")).pack(anchor="w")
    ttk.Label(
        container,
        text="Scegli il file Excel. I file generati verranno salvati nella stessa cartella.",
    ).pack(anchor="w", pady=(4, 12))

    selection_row = ttk.Frame(container)
    selection_row.pack(fill="x")
    selection_entry = ttk.Entry(selection_row, textvariable=selection_var)
    selection_entry.pack(side="left", fill="x", expand=True)
    browse_button = ttk.Button(selection_row, text="Sfoglia…")
    browse_button.pack(side="left", padx=(8, 0))

    workbook_label = ttk.Label(container)
    workbook_label.pack(anchor="w", pady=(6, 12))

    ttk.Label(container, text="Cartella modelli Excel").pack(anchor="w")
    template_row = ttk.Frame(container)
    template_row.pack(fill="x", pady=(4, 12))
    ttk.Entry(template_row, textvariable=template_var, state="readonly").pack(side="left", fill="x", expand=True)
    template_button = ttk.Button(template_row, text="Cambia cartella…")
    template_button.pack(side="left", padx=(8, 0))

    ttk.Label(container, textvariable=phase_var, font=("Segoe UI", 11, "bold")).pack(anchor="w")
    progress = ttk.Progressbar(container, mode="determinate", maximum=6, value=0)
    progress.pack(fill="x", pady=(7, 5))
    ttk.Label(container, textvariable=status_var).pack(anchor="w", pady=(0, 10))
    ttk.Label(container, textvariable=elapsed_var).pack(anchor="w", pady=(0, 8))

    log_frame = ttk.LabelFrame(container, text="Operazioni e messaggi", padding=8)
    # Un Text con l'altezza predefinita (24 righe) spingeva i pulsanti sotto
    # il bordo inferiore su molte risoluzioni Windows.
    log = tk.Text(log_frame, height=10, wrap="word", state="disabled", font=("Consolas", 9))
    scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=log.yview)
    log.configure(yscrollcommand=scrollbar.set)
    log.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    button_row = ttk.Frame(container)
    button_row.pack(side="bottom", fill="x", pady=(12, 0))
    start_button = ttk.Button(button_row, text="Avvia elaborazione", state="disabled")
    start_button.pack(side="left")
    close_button = ttk.Button(button_row, text="Chiudi", command=root.destroy)
    close_button.pack(side="right")
    log_frame.pack(fill="both", expand=True)

    def append_log(text):
        log.configure(state="normal")
        log.insert("end", text)
        log.see("end")
        log.configure(state="disabled")

    def selected_path():
        return initial_directory / os.path.expanduser(selection_var.get())

    def remember_path(key, path):
        try:
            save_path(key, os.path.abspath(path))
        except OSError as error:
            append_log(f"Impossibile salvare il percorso selezionato: {error}\n")

    def show_workbook_status(workbook, error=None, *, show_error=False):
        if error is not None:
            workbook_label.configure(text=str(error), foreground="#b00020", wraplength=760)
            start_button.configure(state="disabled")
            if show_error:
                messagebox.showerror("Distinta non valida", str(error), parent=root)
        else:
            workbook_label.configure(text=f"Distinta trovata: {workbook}", foreground="#555555", wraplength=760)
            start_button.configure(state="disabled" if is_running else "normal")

    def check_workbook():
        nonlocal workbook_check_running
        if workbook_check_running or is_running:
            return
        selection = selection_var.get()
        path = selected_path()

        def validate():
            try:
                if not selection:
                    raise ValueError("Seleziona un file Excel con Sfoglia.")
                workbook = resolve_workbook(path)
            except (OSError, ValueError) as error:
                events.put(("workbook", (selection, None, error)))
            else:
                events.put(("workbook", (selection, workbook, None)))

        workbook_check_running = True
        threading.Thread(target=validate, name="distinta-verifica", daemon=True).start()

    def monitor_workbook():
        check_workbook()
        root.after(2000, monitor_workbook)

    def selection_changed(*_):
        nonlocal remember_selection, show_selection_error
        remember_selection = True
        show_selection_error = False
        workbook_label.configure(text="Verifica distinta…", foreground="#555555", wraplength=760)
        start_button.configure(state="disabled")
        check_workbook()

    def browse_workbook():
        nonlocal show_selection_error
        path = selected_path() if selection_var.get() else _application_folder()
        selected = filedialog.askopenfilename(
            initialdir=str(path if path.is_dir() else path.parent),
            filetypes=(("File Excel", "*.xlsx"),),
            parent=root,
        )
        if selected:
            selection_var.set(selected)
            show_selection_error = True

    def show_elapsed(seconds):
        minutes, tenths = divmod(int(seconds * 10), 600)
        seconds, fraction = divmod(tenths, 10)
        elapsed_var.set(f"Tempo di elaborazione: {minutes:02d}:{seconds:02d},{fraction}")

    def browse_templates():
        selected = filedialog.askdirectory(
            title="Seleziona la cartella dei modelli Excel",
            initialdir=template_var.get(),
            mustexist=True,
            parent=root,
        )
        if selected:
            template_var.set(selected)
            remember_path("modelli", selected)

    def start():
        nonlocal is_running, started_at, worker
        if is_running:
            return
        requested_at = perf_counter()
        try:
            workbook = resolve_workbook(selected_path())
        except (OSError, ValueError) as error:
            show_workbook_status(None, error, show_error=True)
            return
        template_directory = Path(template_var.get())

        is_running = True
        started_at = requested_at
        show_elapsed(0)
        start_button.configure(state="disabled")
        browse_button.configure(state="disabled")
        template_button.configure(state="disabled")
        selection_entry.configure(state="disabled")
        progress.configure(value=0)
        phase_var.set("Preparazione elaborazione…")
        status_var.set("In corso. Puoi seguire le fasi e i dettagli nel riquadro sottostante.")
        append_log(f"\nDistinta da elaborare: {workbook}\n")

        def work():
            try:
                writer_out = _QueueWriter(events, "log")
                writer_err = _QueueWriter(events, "log")
                with redirect_stdout(writer_out), redirect_stderr(writer_err):
                    run_pipeline(
                        workbook,
                        lambda index, total, label: events.put(("stage", (index, total, label))),
                        template_directory=template_directory,
                    )
                events.put(("finished", (perf_counter(), None)))
            except Exception:
                events.put(("finished", (perf_counter(), traceback.format_exc())))

        worker = threading.Thread(target=work, name="distinta-worker", daemon=True)
        worker.start()

    def poll_events():
        nonlocal is_running, workbook_check_running, remember_selection, show_selection_error
        try:
            while True:
                kind, payload = events.get_nowait()
                if kind == "log":
                    append_log(payload)
                elif kind == "workbook":
                    workbook_check_running = False
                    selection, workbook, error = payload
                    if selection != selection_var.get():
                        check_workbook()
                    elif not is_running:
                        show_workbook_status(workbook, error, show_error=show_selection_error)
                        if remember_selection and workbook is not None:
                            remember_path("distinta", selected_path())
                        remember_selection = show_selection_error = False
                elif kind == "stage":
                    index, total, label = payload
                    progress.configure(maximum=total, value=index - 1)
                    phase_var.set(f"Fase {index}/{total}: {label}")
                    status_var.set("Operazione in corso…")
                elif kind == "finished":
                    finished_at, error = payload
                    show_elapsed(finished_at - started_at)
                    is_running = False
                    if error is None:
                        progress.configure(value=progress.cget("maximum"))
                        phase_var.set("Elaborazione completata")
                        status_var.set("Tutte le operazioni sono terminate.")
                        append_log("\nElaborazione completata.\n")
                    else:
                        phase_var.set("Elaborazione interrotta")
                        status_var.set("Si è verificato un errore. Leggi i dettagli qui sotto.")
                        append_log("\nERRORE:\n" + error + "\n")
                    check_workbook()
                    browse_button.configure(state="normal")
                    template_button.configure(state="normal")
                    selection_entry.configure(state="normal")
        except queue.Empty:
            pass
        if is_running:
            show_elapsed(perf_counter() - started_at)
        root.after(100, poll_events)

    def on_close():
        if is_running:
            messagebox.showinfo(
                "Elaborazione in corso",
                "Attendi il completamento prima di chiudere, così i file non restano incompleti.",
                parent=root,
            )
            return
        root.destroy()

    browse_button.configure(command=browse_workbook)
    template_button.configure(command=browse_templates)
    start_button.configure(command=start)
    close_button.configure(command=on_close)
    selection_var.trace_add("write", selection_changed)
    monitor_workbook()
    root.protocol("WM_DELETE_WINDOW", on_close)
    root.after(100, poll_events)
    root.mainloop()
