"""Esegue il simulatore in un processo separato (main() cambia variabili globali e può fermarsi con sys.exit).

Uso:  python runner.py <cartella_job>
Legge <cartella_job>/params.json: {"parametri": {NOME: valore, ...}, "cache_pvgis": "<file condiviso>"}
Scrive i risultati in <cartella_job>/output. Codice di uscita 0 = ok, 1 = errore (messaggio su stderr).
"""
import importlib.util
import json
import os
import shutil
import sys

os.environ.setdefault("MPLBACKEND", "Agg")
QUI = os.path.dirname(os.path.abspath(__file__))


def main():
    job = os.path.abspath(sys.argv[1])
    cfg = json.load(open(os.path.join(job, "params.json"), encoding="utf-8"))
    os.chdir(job)
    spec = importlib.util.spec_from_file_location("simulatore", os.path.join(QUI, "simulatore_fv_bess.py"))
    s = importlib.util.module_from_spec(spec)
    sys.modules["simulatore"] = s
    spec.loader.exec_module(s)

    for nome, valore in cfg["parametri"].items():
        if not hasattr(s, nome):
            sys.exit(f"Parametro sconosciuto: {nome}")
        if nome == "CONFIGURAZIONE_DA_ANALIZZARE" and valore:
            valore = tuple(valore)
        setattr(s, nome, valore)
    s.MOSTRA_GRAFICI = False
    s.CARTELLA_OUTPUT = os.path.join(job, "output")
    s.SOTTOCARTELLA_PER_LANCIO = False      # la cartella del lancio (nell'archivio dell'app) è già unica
    os.makedirs(s.CARTELLA_OUTPUT, exist_ok=True)

    # cache PVGIS condivisa tra le simulazioni: evita di riscaricare 19 anni di dati per lo stesso sito
    cache_condivisa = cfg.get("cache_pvgis")
    cache_job = os.path.join(s.CARTELLA_OUTPUT, "pvgis_cache.json")
    if cache_condivisa and os.path.exists(cache_condivisa):
        shutil.copy(cache_condivisa, cache_job)
    try:
        s.main()
    finally:
        if cache_condivisa and os.path.exists(cache_job):
            try:
                os.makedirs(os.path.dirname(cache_condivisa), exist_ok=True)
                shutil.copy(cache_job, cache_condivisa + ".tmp")
                os.replace(cache_condivisa + ".tmp", cache_condivisa)
            except OSError:
                pass


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(e.code if isinstance(e.code, str) else f"Uscita con codice {e.code}", file=sys.stderr)
            sys.exit(1)
    except Exception:
        import traceback
        traceback.print_exc()
        sys.exit(2)
