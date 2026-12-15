"""Registri cumulativi nella cartella della distinta di ingresso."""

from contextlib import contextmanager
from datetime import datetime


def processing_log_path(directory):
    log = directory / "LogElaborazione.log"
    previous = directory / "Elaborazione_distinta.log"
    if previous.is_file() and not log.exists():
        previous.rename(log)
    return log


def _timestamp():
    return datetime.now().astimezone().isoformat(sep=" ", timespec="seconds")


def log_no_changes(workbook_path):
    log_path = workbook_path.parent / "LogModifiche.log"
    with log_path.open("a", encoding="utf-8") as log:
        log.write(f"\n--- {_timestamp()} ---\nNessuna modifica rilevata\n")


@contextmanager
def history_log(workbook_path, previous_version, version, details):
    if not details:
        yield
        return
    log_path = workbook_path.parent / "LogModifiche.log"
    with log_path.open("a", encoding="utf-8") as log:
        yield
        lines = [
            f"\n--- {_timestamp()} | Versioni _{previous_version} → _{version} ---",
            *details,
        ]
        log.write("\n".join(lines) + "\n")
