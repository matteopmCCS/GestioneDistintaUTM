"""Interfaccia Tk per mostrare fase, avanzamento e log dell'elaborazione."""

from contextlib import redirect_stderr, redirect_stdout
import os
from pathlib import Path
import queue
import sys
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from workbook_name import WORKBOOK_NAME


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
    root.title("Generatore Distinte")
    root.geometry("820x590")
    root.minsize(680, 460)

    folder_var = tk.StringVar(value=str(_application_folder()))
    initial_directory = Path.cwd()
    status_var = tk.StringVar(value="Pronto. Seleziona la cartella con la distinta da elaborare.")
    phase_var = tk.StringVar(value="Nessuna operazione in corso")
    is_running = False
    worker = None

    container = ttk.Frame(root, padding=16)
    container.pack(fill="both", expand=True)
    ttk.Label(container, text="Generatore Distinte", font=("Segoe UI", 18, "bold")).pack(anchor="w")
    ttk.Label(
        container,
        text="Scegli la cartella di lavoro: i file generati verranno salvati lì.",
    ).pack(anchor="w", pady=(4, 12))

    folder_row = ttk.Frame(container)
    folder_row.pack(fill="x")
    folder_entry = ttk.Entry(folder_row, textvariable=folder_var)
    folder_entry.pack(side="left", fill="x", expand=True)
    browse_button = ttk.Button(folder_row, text="Sfoglia…")
    browse_button.pack(side="left", padx=(8, 0))

    workbook_label = ttk.Label(container)
    workbook_label.pack(anchor="w", pady=(6, 12))

    ttk.Label(container, textvariable=phase_var, font=("Segoe UI", 11, "bold")).pack(anchor="w")
    progress = ttk.Progressbar(container, mode="determinate", maximum=7, value=0)
    progress.pack(fill="x", pady=(7, 5))
    ttk.Label(container, textvariable=status_var).pack(anchor="w", pady=(0, 10))

    log_frame = ttk.LabelFrame(container, text="Operazioni e messaggi", padding=8)
    log_frame.pack(fill="both", expand=True)
    # Un Text con l'altezza predefinita (24 righe) spingeva i pulsanti sotto
    # il bordo inferiore su molte risoluzioni Windows.
    log = tk.Text(log_frame, height=10, wrap="word", state="disabled", font=("Consolas", 9))
    scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=log.yview)
    log.configure(yscrollcommand=scrollbar.set)
    log.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    button_row = ttk.Frame(container)
    button_row.pack(fill="x", pady=(12, 0))
    start_button = ttk.Button(button_row, text="Avvia elaborazione", state="disabled")
    start_button.pack(side="left")
    close_button = ttk.Button(button_row, text="Chiudi", command=root.destroy)
    close_button.pack(side="right")

    def append_log(text):
        log.configure(state="normal")
        log.insert("end", text)
        log.see("end")
        log.configure(state="disabled")

    def selected_folder():
        return initial_directory / os.path.expanduser(folder_var.get())

    def refresh_workbook_status(*_):
        workbook = selected_folder() / WORKBOOK_NAME
        try:
            found = bool(folder_var.get()) and workbook.is_file()
        except OSError:
            found = False
        message = "Distinta trovata" if found else "File richiesto non trovato"
        workbook_label.configure(text=f"{message}: {workbook}", foreground="#555555" if found else "#b00020")
        start_button.configure(state="normal" if found and not is_running else "disabled")
        return found

    def monitor_workbook():
        refresh_workbook_status()
        root.after(500, monitor_workbook)

    def browse_folder():
        selected = filedialog.askdirectory(initialdir=folder_var.get() or str(_application_folder()))
        if selected:
            folder_var.set(selected)

    def start():
        nonlocal is_running, worker
        if is_running:
            return
        folder = selected_folder()
        if not refresh_workbook_status():
            workbook = folder / WORKBOOK_NAME
            messagebox.showerror("Distinta non trovata", f"Non trovo il file richiesto:\n{workbook}", parent=root)
            return

        is_running = True
        start_button.configure(state="disabled")
        browse_button.configure(state="disabled")
        folder_entry.configure(state="disabled")
        progress.configure(value=0)
        phase_var.set("Preparazione elaborazione…")
        status_var.set("In corso. Puoi seguire le fasi e i dettagli nel riquadro sottostante.")
        append_log(f"\nCartella di lavoro: {folder}\n")

        def work():
            try:
                os.chdir(folder)
                writer_out = _QueueWriter(events, "log")
                writer_err = _QueueWriter(events, "log")
                with redirect_stdout(writer_out), redirect_stderr(writer_err):
                    run_pipeline(lambda index, total, label: events.put(("stage", (index, total, label))))
                events.put(("finished", None))
            except Exception:
                events.put(("error", traceback.format_exc()))

        worker = threading.Thread(target=work, name="distinta-worker", daemon=True)
        worker.start()

    def poll_events():
        nonlocal is_running
        try:
            while True:
                kind, payload = events.get_nowait()
                if kind == "log":
                    append_log(payload)
                elif kind == "stage":
                    index, total, label = payload
                    progress.configure(maximum=total, value=index - 1)
                    phase_var.set(f"Fase {index}/{total}: {label}")
                    status_var.set("Operazione in corso…")
                elif kind == "finished":
                    is_running = False
                    progress.configure(value=progress.cget("maximum"))
                    phase_var.set("Elaborazione completata")
                    status_var.set("Tutte le operazioni sono terminate.")
                    append_log("\nElaborazione completata.\n")
                    refresh_workbook_status()
                    browse_button.configure(state="normal")
                    folder_entry.configure(state="normal")
                elif kind == "error":
                    is_running = False
                    phase_var.set("Elaborazione interrotta")
                    status_var.set("Si è verificato un errore. Leggi i dettagli qui sotto.")
                    append_log("\nERRORE:\n" + payload + "\n")
                    refresh_workbook_status()
                    browse_button.configure(state="normal")
                    folder_entry.configure(state="normal")
        except queue.Empty:
            pass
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

    browse_button.configure(command=browse_folder)
    start_button.configure(command=start)
    close_button.configure(command=on_close)
    folder_var.trace_add("write", refresh_workbook_status)
    monitor_workbook()
    root.protocol("WM_DELETE_WINDOW", on_close)
    root.after(100, poll_events)
    root.mainloop()
