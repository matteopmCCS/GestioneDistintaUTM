"""Avvio da interfaccia grafica o da console."""

from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
import logging
import os
from pathlib import Path
import sys
from functools import partial
from time import perf_counter
import traceback

from log_distinta import processing_log_path
from template_paths import REPORT_TEMPLATE_PATH, TEMPLATE_DIRECTORY, TEMPLATE_PATH
from workbook_name import resolve_workbook


class _LogStream:
    def __init__(self, stream, log):
        self.stream = stream
        self.log = log

    def write(self, text):
        written = self.log.write(text)
        if self.stream is not None:
            self.stream.write(text)
        return written

    def flush(self):
        self.log.flush()
        if self.stream is not None:
            self.stream.flush()


def run_pipeline(selection=None, on_stage=None, *, template_directory=TEMPLATE_DIRECTORY):
    """Elabora il file selezionato e scrive i risultati nella sua cartella."""
    workbook_path = resolve_workbook(selection if selection is not None else os.getcwd())
    template_directory = Path(os.path.abspath(os.path.expanduser(template_directory)))
    template_path = template_directory / TEMPLATE_PATH.name
    report_template_path = template_directory / REPORT_TEMPLATE_PATH.name
    log_path = processing_log_path(workbook_path.parent)
    started_at = perf_counter()
    with log_path.open("a", encoding="utf-8", buffering=1) as log:
        log.write(f"\n--- Elaborazione ---\nAvvio: {datetime.now().astimezone().isoformat(timespec='seconds')}\n")
        log.write(f"Distinta: {workbook_path.name}\n")
        log.write(f"Cartella modelli Excel: {template_directory}\n")
        stdout = _LogStream(sys.stdout, log)
        stderr = _LogStream(sys.stderr, log)
        with redirect_stdout(stdout), redirect_stderr(stderr):
            try:
                if not template_path.is_file():
                    raise FileNotFoundError(f"Modello Excel non raggiungibile: {template_path}")
                _process_workbook(workbook_path, on_stage, template_path, report_template_path)
            except Exception:
                log.write("\nERRORE: elaborazione interrotta.\n")
                traceback.print_exc(file=log)
                raise
            else:
                log.write("\nElaborazione completata.\n")
            finally:
                log.write(f"Durata: {perf_counter() - started_at:.1f} s\n")


def _process_workbook(workbook_path, on_stage, template_path, report_template_path):
    import auto_generazione_distinta as agd
    import auto_generazione_distinta_kit as agdk
    import controllo_commessa as cc
    import controllo_commessa_kit as cck
    from update_history import update_history
    from utility import clear_workbook_caches

    stages = (
        ("Aggiornamento formule Excel", partial(agd.preview, workbook_path)),
        ("Generazione distinte standard", partial(agd.auto_generazione_distinta, workbook_path, template_path=template_path)),
        ("Confronto storico e colori standard", partial(cc.controllo_commessa, workbook_path, template_path=report_template_path)),
        ("Generazione distinte kit", partial(agdk.auto_generazione_distinta_kit, workbook_path, template_path=template_path)),
        ("Confronto storico e colori kit", partial(cck.controllo_commessa_kit, workbook_path, template_path=report_template_path)),
        ("Archiviazione distinta completa", partial(update_history, workbook_path)),
    )
    total = len(stages)
    previous_directory = os.getcwd()
    os.chdir(workbook_path.parent)
    try:
        for index, (description, operation) in enumerate(stages, start=1):
            if on_stage:
                on_stage(index, total, description)
            print(f"\nFase {index}/{total}: {description}")
            operation()
    finally:
        os.chdir(previous_directory)
        clear_workbook_caches()


def main(argv=None):
    args = list(sys.argv[1:] if argv is None else argv)
    if "--console" in args:
        try:
            args.remove("--console")
            if len(args) > 1:
                raise ValueError("Indica al massimo un file Excel o una cartella di lavoro.")
            run_pipeline(args[0] if args else None)
            return 0
        except Exception:
            logging.exception("Elaborazione non completata")
            return 1

    from interface import launch

    launch(run_pipeline)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
