"""Registri cumulativi nella cartella della distinta di ingresso."""

from contextlib import contextmanager
from datetime import datetime
from pathlib import Path


def processing_log_path(directory):
    log = directory / "LogElaborazione.log"
    previous = directory / "Elaborazione_distinta.log"
    if previous.is_file() and not log.exists():
        previous.rename(log)
    return log


@contextmanager
def history_log(workbook_path, previous, destination, details):
    if previous == "vuoto":
        yield
        return
    directory = workbook_path.parent
    log_path = directory / "LogModifiche.log"
    with log_path.open("a", encoding="utf-8") as log:
        yield
        timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
        # I chiamanti possono passare percorsi relativi alla cartella di lavoro.
        location = Path(destination).absolute()
        if location.is_relative_to(directory):
            location = location.relative_to(directory)
        lines = [
            f"\n--- {timestamp} ---",
            f"Distinta: {workbook_path.name}",
            f"Cartella storico: {location.parent}",
            f"Versione precedente: {previous}",
            f"Versione salvata: {location.name}",
            *details,
        ]
        log.write("\n".join(lines) + "\n")
