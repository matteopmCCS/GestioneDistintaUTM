"""Avvio da interfaccia grafica o da console."""

import logging
import sys

def run_pipeline(on_stage=None):
    """Carica le librerie di elaborazione quando viene avviata la distinta."""
    import auto_generazione_distinta as agd
    import auto_generazione_distinta_kit as agdk
    import controllo_commessa as cc
    import controllo_commessa_kit as cck
    import controllo_colori as ccol
    import controllo_colori_kit as ccolk

    stages = (
        ("Aggiornamento formule Excel", agd.preview),
        ("Generazione distinte standard", agd.auto_generazione_distinta),
        ("Confronto storico standard", cc.controllo_commessa),
        ("Controllo colori standard", ccol.controllo_colori),
        ("Generazione distinte kit", agdk.auto_generazione_distinta_kit),
        ("Confronto storico kit", cck.controllo_commessa_kit),
        ("Controllo colori kit", ccolk.controllo_colori_kit),
    )
    total = len(stages)
    for index, (description, operation) in enumerate(stages, start=1):
        if on_stage:
            on_stage(index, total, description)
        print(f"\nFase {index}/{total}: {description}")
        operation()


def main(argv=None):
    args = list(sys.argv[1:] if argv is None else argv)
    if "--console" in args:
        try:
            run_pipeline()
            return 0
        except Exception:
            logging.exception("Elaborazione non completata")
            return 1

    from interface import launch

    launch(run_pipeline)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
