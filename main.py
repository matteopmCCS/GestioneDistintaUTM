"""Avvio da interfaccia grafica o da console."""

import logging
import os
import sys
from functools import partial

from workbook_name import resolve_workbook


def run_pipeline(selection=None, on_stage=None):
    """Elabora il file selezionato e scrive i risultati nella sua cartella."""
    workbook_path = resolve_workbook(selection if selection is not None else os.getcwd())
    import auto_generazione_distinta as agd
    import auto_generazione_distinta_kit as agdk
    import controllo_commessa as cc
    import controllo_commessa_kit as cck
    import controllo_colori as ccol
    import controllo_colori_kit as ccolk

    stages = (
        ("Aggiornamento formule Excel", partial(agd.preview, workbook_path)),
        ("Generazione distinte standard", partial(agd.auto_generazione_distinta, workbook_path)),
        ("Confronto storico standard", partial(cc.controllo_commessa, workbook_path)),
        ("Controllo colori standard", ccol.controllo_colori),
        ("Generazione distinte kit", partial(agdk.auto_generazione_distinta_kit, workbook_path)),
        ("Confronto storico kit", partial(cck.controllo_commessa_kit, workbook_path)),
        ("Controllo colori kit", partial(ccolk.controllo_colori_kit, workbook_path)),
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
