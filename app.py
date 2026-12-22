"""Simulatore FV + BESS - interfaccia web (Streamlit), pensata anche per il telefono.

Avvio locale:  streamlit run app.py
Il codice del simulatore è in simulatore_fv_bess.py; runner.py lo esegue in un processo separato e indipendente dalla
pagina: la simulazione continua anche se si chiude il browser o si blocca il telefono, e si ritrova nell'archivio.
Ogni simulazione resta nell'archivio (cartella SIM_JOBS_DIR): nulla viene cancellato o sovrascritto dall'app.
"Salva per ora" salva i dati inseriti come bozza (anche i file caricati), da riprendere e completare in seguito.
"""
import glob
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from datetime import datetime

import pandas as pd
import streamlit as st

QUI = os.path.dirname(os.path.abspath(__file__))
JOBS = os.environ.get("SIM_JOBS_DIR", os.path.join(QUI, "archivio_simulazioni"))   # archivio: nulla viene cancellato
BOZZE = os.path.join(JOBS, "_bozze")                     # dati salvati con "Salva per ora"
CACHE_PVGIS = os.path.join(JOBS, "_cache", "pvgis_cache.json")
MAX_CONFIG = 3000           # tetto alle configurazioni della griglia (la griglia completa di Cortona ne ha 1.581)
TIMEOUT_S = 12 * 3600       # tempo massimo di una simulazione: 12 ore
os.makedirs(BOZZE, exist_ok=True)

st.set_page_config(page_title="Simulatore FV + BESS", page_icon="☀️", layout="centered")
# colori di WattLas: blu notte, giallo, grigi chiari, verde
st.markdown("""<style>
:root {--blu:#133453; --blu2:#1d4a73; --giallo:#e7e200; --sfondo:#f4f6f9; --testo:#16202b; --tenue:#5a6776; --bordo:#dde3ea;
       --bordo2:#b9c3ce; --verde:#1e7a3c;}
[data-testid="stAppViewContainer"], [data-testid="stMain"] {background:var(--sfondo);}
[data-testid="stMain"] {overflow-x:hidden;}
[data-testid="stHeader"] {background:var(--blu); height:3rem;}
[data-testid="stHeader"] * {color:#fff !important;}
[data-testid="stDecoration"] {display:none;}
.block-container {padding-top:3rem; padding-bottom:4rem; max-width:980px;}
/* barra in alto */
.barra {background:var(--blu); width:100vw; margin:-1rem 0 .7rem calc(50% - 50vw); padding:1.1rem 0 1rem; border-bottom:3px solid var(--giallo);
        box-shadow:0 2px 8px rgba(19,52,83,.18); }
.barra>div {max-width:980px; margin:0 auto; padding:0 1rem; display:flex; align-items:center; gap:.85rem;}
.barra svg {width:42px; height:42px; flex:none;}
.barra .nome {color:#fff; font-size:1.55rem; font-weight:700; line-height:1.15; letter-spacing:-.01em;}
.barra .nome span {font-weight:400;}
.barra .sotto {color:#c3d0dd; font-size:.92rem; line-height:1.3;}
/* riquadri numerati */
[class*="st-key-card_"] {background:#fff; border:1px solid var(--bordo) !important; border-radius:10px !important; padding:1.15rem 1.25rem !important;
        box-shadow:0 1px 3px rgba(22,32,43,.06);}
.passo {display:flex; align-items:center; gap:.6rem; margin:0 0 .55rem;}
.passo b {background:var(--blu); color:#fff; border-radius:6px; min-width:1.75rem; height:1.75rem; display:inline-flex; align-items:center;
        justify-content:center; font-size:.95rem;}
.passo span {font-size:1.18rem; font-weight:700; color:var(--testo);}
h2, h3, h4 {color:var(--testo) !important; letter-spacing:-.01em;}
/* campi: bordo visibile sul bianco */
[data-baseweb="input"], [data-baseweb="select"]>div, [data-baseweb="textarea"], [data-testid="stNumberInputContainer"] {
        border-color:var(--bordo2) !important; background:#fff !important;}
[data-baseweb="input"] input, [data-baseweb="textarea"] textarea {background:#fff !important;}
[data-testid="stFileUploaderDropzone"] {background:var(--sfondo); border:1px dashed var(--bordo2);}
[data-testid="stExpander"] details {background:#fff; border:1px solid var(--bordo); border-radius:10px;}
/* scelta del tipo di calcolo: tre schede */
.st-key-scelta_modo [role="radiogroup"] {display:grid; grid-template-columns:repeat(3,1fr); gap:.7rem; width:100%;}
.st-key-scelta_modo [data-testid="stRadio"], .st-key-scelta_modo .stElementContainer {width:100% !important;}
.st-key-scelta_modo [role="radiogroup"]>label, .st-key-scelta_modo [role="radiogroup"]>div {border:1.5px solid var(--bordo2); border-radius:10px;
        padding:.75rem .85rem; margin:0; background:#fff; align-items:flex-start; width:100%;}
.st-key-scelta_modo [role="radiogroup"]>label:has(input:checked), .st-key-scelta_modo [role="radiogroup"]>div:has(input:checked) {
        border-color:var(--blu); background:#f3f7fb; box-shadow:inset 0 -3px 0 var(--giallo);}
.st-key-scelta_modo label p {font-weight:650;}
/* pulsanti */
.stButton>button, .stDownloadButton>button, [data-testid="stPopover"] button {width:100%; min-height:2.75rem; border-radius:7px;
        border:1px solid var(--bordo2); color:var(--blu); font-weight:600; background:#fff;}
.stButton>button:hover, .stDownloadButton>button:hover, [data-testid="stPopover"] button:hover {border-color:var(--blu); color:var(--blu);
        background:#f3f7fb;}
.stButton>button[kind="primary"], .stDownloadButton>button[kind="primary"] {background:var(--giallo); border-color:#c9c400; color:#0e2829;
        min-height:3.1rem; font-size:1.08rem; font-weight:700;}
.stButton>button[kind="primary"]:hover, .stDownloadButton>button[kind="primary"]:hover {background:#d9d400; color:#0e2829; border-color:#b5b000;}
.stButton>button[kind="primary"]:disabled {background:#eceef1; border-color:var(--bordo); color:#7a8795;}
/* numeri principali */
.kpi {display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:.7rem; margin:.3rem 0 .9rem;}
.kpi div {background:#fff; border:1px solid var(--bordo); border-radius:10px; padding:.75rem .9rem;}
.kpi small {display:block; color:var(--tenue); font-size:.84rem;}
.kpi strong {display:block; color:var(--blu); font-size:1.4rem; line-height:1.3; font-weight:700;}
.kpi div.uno {background:var(--blu); border-color:var(--blu);} .kpi div.uno small {color:#c3d0dd;} .kpi div.uno strong {color:#fff;}
.riga {color:var(--tenue); font-size:.92rem;}
@media (max-width:640px) {
  .block-container {padding-left:.8rem; padding-right:.8rem;}
  .barra .nome {font-size:1.25rem;} .barra .sotto {font-size:.82rem;} .barra svg {width:34px; height:34px;}
  .st-key-scelta_modo [role="radiogroup"] {grid-template-columns:1fr; gap:.5rem;}
  [class*="st-key-card_"] {padding:.9rem .85rem !important;}
}
</style>""", unsafe_allow_html=True)
LOGO = ("<svg viewBox='0 0 48 48' aria-hidden='true'><circle cx='33' cy='13' r='7' fill='#e7e200'/><g stroke='#e7e200' stroke-width='2.4' "
        "stroke-linecap='round'><path d='M33 1.5v2M44.5 13h-2M41.1 4.9l-1.4 1.4M41.1 21.1l-1.4-1.4M24.9 4.9l1.4 1.4'/></g>"
        "<path d='M8 23h25l7 20H1z' fill='#fff'/><path d='M5.7 29.7h29.6M3.4 36.3h34.2M16.4 23l-2 20M24.8 23l2 20' stroke='#133453' "
        "stroke-width='1.8' fill='none'/></svg>")


def barra():
    st.markdown(f"<div class='barra'><div>{LOGO}<div><div class='nome'>Simulatore<span> FV + BESS</span></div><div class='sotto'>"
                "Producibilità, accumulo e valutazione economica</div></div></div></div>", unsafe_allow_html=True)


def riquadro(n, titolo):
    """Riquadro bianco con il numero del passo; il numero avanza da solo, così non ci sono salti tra i tipi di calcolo."""
    c = st.container(border=True, key=f"card_{n}")
    ss_passo[0] += 1
    c.markdown(f"<div class='passo'><b>{ss_passo[0]}</b><span>{titolo}</span></div>", unsafe_allow_html=True)
    return c


def tessere(voci):
    """Numeri principali: [(etichetta, valore)], la prima in evidenza."""
    st.markdown("<div class='kpi'>" + "".join(f"<div class='{'uno' if i == 0 else ''}'><small>{a}</small><strong>{b}</strong></div>"
                                              for i, (a, b) in enumerate(voci)) + "</div>", unsafe_allow_html=True)


def it(x, dec=0):
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


ss_passo = [0]
ss = st.session_state


# ------------------------------------------------------------------ accesso con password (facoltativa)
def _password_richiesta():
    try:
        return st.secrets.get("password") or os.environ.get("SIM_PASSWORD")
    except Exception:
        return os.environ.get("SIM_PASSWORD")


pw = _password_richiesta()
if pw and not ss.get("ok"):
    barra()
    if st.text_input("Password", type="password") == pw:
        ss.ok = True
        st.rerun()
    st.stop()


# ------------------------------------------------------------------ valori predefiniti dal simulatore
@st.cache_resource
def carica_default():
    spec = importlib.util.spec_from_file_location("sim_defaults", os.path.join(QUI, "simulatore_fv_bess.py"))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return {k: getattr(m, k) for k in dir(m) if k.isupper()}


D = carica_default()
ZONE = ["NORD", "CNOR", "CSUD", "SUD", "CALA", "SICI", "SARD"]
OTTIMI = {"assoluto": "Ottimo assoluto (investimento, autosufficienza, payback, VAN)",
          "finanziario": "Ottimo finanziario (VAN + payback)",
          "energetico": "Ottimo energetico (autosufficienza + poca energia non condivisa)",
          "autosufficienza": "Massima autosufficienza", "van": "Massimo VAN", "pbp": "Minimo payback",
          "capex": "Minimo investimento", "min_immessa": "Minima energia immessa non condivisa",
          "ginocchio": "Ginocchio (equilibrio investimento/autosufficienza)",
          "target": "Autosufficienza richiesta (target)"}
VOCI_RELAZIONE = {"pbp": "Ritorno più rapido (minimo payback)", "van": "Massimo guadagno (massimo VAN)",
                  "capex": "Investimento minimo", "target": "Autosufficienza richiesta (target)",
                  "autosufficienza": "Massima autosufficienza con il payback massimo",
                  "autosufficienza_griglia": "Massima autosufficienza di tutta la griglia (anche oltre il payback massimo)",
                  "assoluto": "Ottimo assoluto", "finanziario": "Ottimo finanziario", "energetico": "Ottimo energetico",
                  "min_immessa": "Minima energia immessa non condivisa",
                  "ginocchio": "Ginocchio (equilibrio investimento/autosufficienza)"}
PESI_ETICHETTE = {"capex": "Investimento basso", "autosufficienza": "Autosufficienza alta", "pbp": "Payback breve",
                  "van": "VAN alto", "immessa_non_condivisa": "Poca energia immessa non condivisa",
                  "autoconsumo": "Autoconsumo alto"}


# ------------------------------------------------------------------ campi: chiavi, bozza, valori correnti
# Ogni campo ha una chiave che termina con il numero "gen": "Svuota campi", la fine di una simulazione riuscita e la
# ripresa di una bozza aumentano gen, così tutti i campi vengono ricreati (vuoti, o con i valori della bozza).
ss.setdefault("gen", 0)
BOZZA = ss.get("bozza") or {}           # valori della bozza ripresa
VAL = {}                                # valori correnti dei campi (salvati da "Salva per ora")


def k(n):
    return f"{n}__{ss.gen}"


def v(n, d):
    return BOZZA.get(n, d)


def reg(n, x):
    VAL[n] = x
    return x


def _tipo(x, rif):
    """Valore della bozza riportato al tipo del valore predefinito (int/float) per i campi numerici."""
    try:
        return type(rif)(x) if isinstance(rif, (int, float)) and not isinstance(rif, bool) else x
    except (TypeError, ValueError):
        return rif


def nin(n, label, default, **kw):
    return reg(n, st.number_input(label, value=_tipo(v(n, default), default), key=k(n), **kw))


def nin_col(col, n, label, default, **kw):
    with col:
        return nin(n, label, default, **kw)


def txt(n, label, default="", area=False, **kw):
    f = st.text_area if area else st.text_input
    return reg(n, f(label, value=str(v(n, default) or ""), key=k(n), **kw))


def scegli(widget, n, label, opzioni, default, **kw):
    x = v(n, default)
    return reg(n, widget(label, opzioni, index=opzioni.index(x if x in opzioni else default), key=k(n), **kw))


def spunta(widget, n, label, default, **kw):
    return reg(n, widget(label, value=bool(v(n, default)), key=k(n), **kw))


def tabella_ed(n, default_df, float_cols=(), **kw):
    """Tabella modificabile; nella bozza è salvata come elenco di righe."""
    righe = v(n, None)
    df = pd.DataFrame(righe, columns=default_df.columns) if righe is not None else default_df
    for c in float_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce").astype(float)
    out = st.data_editor(df, key=k(n), **kw)
    VAL[n] = out.astype(object).where(out.notna(), None).to_dict("records")
    return out


def num(label, chiave, minimo=None, massimo=None, passo=None, pct=False, help=None, fmt=None, key=None):
    """Campo numerico con valore iniziale preso dal simulatore (pct: il simulatore usa frazioni, qui si scrive in %)."""
    n = key or "n_" + chiave
    v0 = D[chiave] * (100 if pct else 1)
    isint = isinstance(D[chiave], int) and not isinstance(D[chiave], bool) and not pct
    v0 = int(v0) if isint else float(v0)
    kw = dict(label=label, value=_tipo(v(n, v0), v0), help=help, key=k(n))
    if minimo is not None:
        kw["min_value"] = type(v0)(minimo)
    if massimo is not None:
        kw["max_value"] = type(v0)(massimo)
    if passo is not None:
        kw["step"] = type(v0)(passo)
    if fmt:
        kw["format"] = fmt
    x = reg(n, st.number_input(**kw))
    return x / 100 if pct else x


def griglia_n(a, b, p):
    return len(range(int(a), int(b) + 1, int(p))) if p > 0 and b >= a else 0


def nuova_cartella(nome, base=JOBS):
    """Cartella AAAAMMGG_HHMMSS_nome in 'base' (mai una già esistente: niente sovrascritture)."""
    etichetta = re.sub(r"[^\w\-]+", "_", (nome or "").strip()).strip("_")[:50]
    radice = os.path.join(base, datetime.now().strftime("%Y%m%d_%H%M%S") + (f"_{etichetta}" if etichetta else ""))
    d, n = radice, 1
    while True:
        try:
            os.makedirs(d)
            return d
        except FileExistsError:
            n += 1
            d = f"{radice}_{n}"


def svuota_campi():
    """Tutti i campi tornano ai valori predefiniti (i file caricati compresi)."""
    ss.gen += 1
    for x in ("bozza", "bozza_nome", "conferma_svuota", "bozza_salvata"):
        ss.pop(x, None)


# ------------------------------------------------------------------ bozze ("Salva per ora")
def elenco_bozze():
    voci = []
    for f in sorted(glob.glob(os.path.join(BOZZE, "*", "bozza.json")), reverse=True):
        try:
            b = json.load(open(f, encoding="utf-8"))
            voci.append((os.path.dirname(f), f"{b.get('salvata', '')} · {b.get('nome') or 'senza nome'}"))
        except Exception:
            pass
    return voci


def carica_bozza(cartella):
    """Riprende una bozza: i campi vengono ricreati con i suoi valori; i file salvati restano a disposizione."""
    b = json.load(open(os.path.join(cartella, "bozza.json"), encoding="utf-8"))
    valori = dict(b.get("valori", {}))
    for chiave, info in (b.get("file") or {}).items():
        p = os.path.join(cartella, info["file"])
        if os.path.exists(p):
            valori[chiave] = dict(nome=info["nome"], path=p)
    if "modo" not in valori and valori.get("tipo_rel") == "configurazioni":          # bozza di una versione precedente
        valori["modo"] = "singole"
        valori["conf_tab"] = [{"FV [kWp]": float(a.replace(",", ".")), "BESS [kWh]": float(b.replace(",", "."))} for a, b in
                              re.findall(r"(\d+(?:[.,]\d+)?)\s*(?:kwp)?\s*\+\s*(\d+(?:[.,]\d+)?)", valori.get("conf_scelte", ""), re.I)]
    ss.gen += 1
    ss.bozza, ss.bozza_nome = valori, b.get("nome") or os.path.basename(cartella)
    ss.pop("conferma_svuota", None)


def zip_bozza(cartella):
    z = os.path.join(cartella, "bozza.zip")
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in os.listdir(cartella):
            if f != "bozza.zip":
                zf.write(os.path.join(cartella, f), f)
    return z


def importa_bozza(caricato):
    """Bozza scaricata in precedenza (.zip): la estrae in una nuova cartella di bozze e la riprende."""
    with zipfile.ZipFile(caricato) as zf:
        nomi = [n for n in zf.namelist() if "/" not in n and "\\" not in n and not n.startswith(".")]
        if "bozza.json" not in nomi:
            raise ValueError("il file non contiene una bozza del simulatore (manca bozza.json)")
        d = nuova_cartella("importata", BOZZE)
        for n in nomi:
            with zf.open(n) as src, open(os.path.join(d, n), "wb") as dst:
                shutil.copyfileobj(src, dst)
    carica_bozza(d)


# ------------------------------------------------------------------ archivio e simulazioni in corso
def leggi_json(p):
    try:
        return json.load(open(p, encoding="utf-8"))
    except Exception:
        return {}


def scrivi_json(p, d):
    json.dump(d, open(p, "w", encoding="utf-8"), ensure_ascii=False)


def vivo(pid):
    """Il processo della simulazione è ancora attivo (non terminato e non 'zombie')?"""
    try:
        os.kill(int(pid), 0)
    except (OSError, TypeError, ValueError):
        return False
    try:
        return open(f"/proc/{int(pid)}/stat").read().split(")")[-1].split()[0] != "Z"
    except OSError:
        return True


def aggiorna_stato(job):
    """Stato di una simulazione: 'in corso', 'ok', 'errore' o 'interrotta' (aggiorna meta.json quando è finita)."""
    meta = leggi_json(os.path.join(job, "meta.json"))
    stato = meta.get("stato")
    if stato == "in corso":
        esito = leggi_json(os.path.join(job, "esito.json"))
        if esito:
            meta.update(stato="ok" if esito.get("codice") == 0 else "errore", fine=esito.get("fine"),
                        codice=esito.get("codice"))
            scrivi_json(os.path.join(job, "meta.json"), meta)
        elif not vivo(meta.get("pid")):       # server riavviato o processo terminato senza esito
            meta.update(stato="interrotta")
            scrivi_json(os.path.join(job, "meta.json"), meta)
    return meta.get("stato") or "interrotta", meta


def archivio():
    """Lanci salvati, dal più recente: [(cartella, etichetta)]."""
    voci = []
    for d in sorted(glob.glob(os.path.join(JOBS, "*")), reverse=True):
        if not os.path.isfile(os.path.join(d, "params.json")):
            continue
        stato, meta = aggiorna_stato(d)
        nome = {"ok": "completata", "errore": "non riuscita", "in corso": "IN CORSO"}.get(stato, "interrotta")
        voci.append((d, f"{os.path.basename(d)} · {meta.get('sito', '')} · {nome}"))
    return voci


def converti_pdf(cartella):
    """Converte i .docx in PDF con LibreOffice; restituisce l'elenco dei PDF (None se LibreOffice manca)."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    for d in glob.glob(os.path.join(cartella, "*.docx")):
        if os.path.exists(d[:-5] + ".pdf"):
            continue
        try:
            subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", cartella, d],
                           capture_output=True, timeout=240, env={**os.environ, "HOME": cartella})
        except Exception:
            pass
    return glob.glob(os.path.join(cartella, "*.pdf"))


def coda_log(job, n=25):
    p = os.path.join(job, "log.txt")
    if not os.path.exists(p):
        return ""
    return "\n".join(open(p, encoding="utf-8", errors="replace").read().splitlines()[-n:])


def salva_file(caricato, da_bozza, cartella, nome_base):
    """Copia nel 'cartella' il file caricato (o quello della bozza); ritorna (percorso, nome originale) o (None, None)."""
    if caricato is not None:
        p = os.path.join(cartella, nome_base + os.path.splitext(caricato.name)[1].lower())
        open(p, "wb").write(caricato.getbuffer())
        return p, caricato.name
    if da_bozza:
        p = os.path.join(cartella, nome_base + os.path.splitext(da_bozza["path"])[1].lower())
        shutil.copy(da_bozza["path"], p)
        return p, da_bozza["nome"]
    return None, None


# ------------------------------------------------------------------ risultati (restano a schermo dopo ogni clic)
def leggi_ottimi(xlsx):
    """Tabella degli ottimi (primo blocco del foglio Ottimo_tecnoeconomico)."""
    import openpyxl
    ws = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)["Ottimo_tecnoeconomico"]
    righe, intest = [], None
    for r in ws.iter_rows(values_only=True):
        if intest is None:
            if r and r[0] == "criterio":
                intest = list(r)
            continue
        if r[0] is None:
            break
        righe.append(r)
    return pd.DataFrame(righe, columns=intest)


def mostra_simulazione(xlsx):
    """Numeri principali e tabella: ottimi della griglia oppure configurazioni singole."""
    import openpyxl
    eur = lambda x: f"{it(x)} €"
    rientro = lambda x: "oltre la vita utile" if pd.isna(x) else f"{it(x, 1)} anni"
    griglia = "Ottimo_tecnoeconomico" in openpyxl.load_workbook(xlsx, read_only=True).sheetnames
    if griglia:
        df = leggi_ottimi(xlsx)
        x = df[df["scelto"] == "<<"].iloc[0]
        st.markdown(f"#### {x.FV_kWp:g} kWp" + (f" + {x.BESS_kWh:g} kWh" if x.BESS_kWh else ""))
        st.caption(f"Configurazione proposta: {x.ottimo}")
        nome = ("ottimo", "Ottimo")
    else:
        df = pd.read_excel(xlsx, sheet_name="Relazione_configurazioni", header=3)
        x = df.iloc[0]
        nome = ("lettera", "Config.")
        if len(df) == 1:
            st.markdown(f"#### {x.FV_kWp:g} kWp" + (f" + {x.BESS_kWh:g} kWh" if x.BESS_kWh else ""))
    if griglia or len(df) == 1:
        tessere([("VAN", eur(x.VAN)), ("Investimento", eur(x.CAPEX)), ("Autosufficienza", f"{it(100 * x.autosufficienza_pct, 1)}%"),
                 ("Tempo di ritorno", rientro(x.PbP))])
    if griglia or len(df) > 1:
        st.markdown("**Tutte le configurazioni ottime**" if griglia else "**Configurazioni a confronto**")
        vis = pd.DataFrame({nome[1]: df[nome[0]].astype(str), "FV [kWp]": df.FV_kWp, "BESS [kWh]": df.BESS_kWh,
                            "Investimento": df.CAPEX.map(eur), "Autosufficienza": df.autosufficienza_pct.map(lambda v: f"{it(100 * v, 1)}%"),
                            "Ritorno": df.PbP.map(rientro), "VAN": df.VAN.map(eur),
                            ("Immessa senza premio [MWh/anno]" if leggi_json(os.path.join(ss.job, "params.json")).get("parametri", {})
                             .get("CONFIGURAZIONE") == "distanza" else "Venduta alla rete [MWh/anno]"): df.immissione_MWh.map(lambda v: it(v, 1))})
        st.dataframe(vis, hide_index=True, width="stretch")


def mostra_producibilita(d):
    """Producibilità di ogni sezione e dell'impianto."""
    tot, sez = d["totale"], d["sezioni"]
    kw = lambda v: it(v, 2).rstrip("0").rstrip(",")
    tessere([("Produzione annua media", f"{it(tot['kwh_anno'])} kWh"), ("Potenza totale", f"{kw(tot['kwp'])} kWp"),
             ("Producibilità", f"{it(tot['kwh_kwp'])} kWh/kWp"), ("Primo anno, con il calo di resa", f"{it(d['vita'][0]['kwh'])} kWh")])
    voci = sez + ([tot] if len(sez) > 1 else [])
    st.markdown("**Sezione per sezione**")
    st.dataframe(pd.DataFrame([{"Sezione": r["nome"], "Potenza [kWp]": kw(r["kwp"]),
                                "Inclinazione": "-" if r["inclinazione"] is None else f"{r['inclinazione']:g}°",
                                "Azimut": "-" if r["azimut"] is None else f"{r['azimut']:g}°", "Produzione [kWh/anno]": it(r["kwh_anno"]),
                                "Producibilità [kWh/kWp]": it(r["kwh_kwp"]), "Quota": f"{it(100 * r['quota'], 1)}%"} for r in voci]),
                 hide_index=True, width="stretch")
    mesi = ["Gen", "Feb", "Mar", "Apr", "Mag", "Giu", "Lug", "Ago", "Set", "Ott", "Nov", "Dic"]
    st.markdown("**Mese per mese** (grafico in MWh, tabella in kWh)")
    f = os.path.join(ss.job, "output", "grafici_producibilita", "P1_produzione_mensile.png")
    if os.path.exists(f):
        st.image(f, width="stretch")
    st.dataframe(pd.DataFrame([{"Sezione": r["nome"], **{m: it(x) for m, x in zip(mesi, r["mensile"])}, "Anno": it(r["kwh_anno"])}
                               for r in voci]), hide_index=True, width="stretch")
    st.caption(f"PVGIS, media degli anni {d['anni_meteo'][0]}-{d['anni_meteo'][1]}, perdite di sistema {kw(d['perdite'])}%, moduli nuovi, senza "
               f"limiti dell'inverter. Con il meteo di quegli anni l'impianto va da {it(tot['minimo'])} kWh ({tot['anno_minimo']}) a "
               f"{it(tot['massimo'])} kWh ({tot['anno_massimo']}).")


def zip_tutto(cartella):
    z = os.path.join(cartella, "tutti_i_risultati.zip")
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in glob.glob(os.path.join(cartella, "**", "*"), recursive=True):
            if os.path.isfile(f) and not f.endswith(("tutti_i_risultati.zip", "pvgis_cache.json")):
                zf.write(f, os.path.relpath(f, cartella))
    return z


def apri_risultati(job):
    converti_pdf(os.path.join(job, "output"))
    ss.job = job
    ss.pop("zip", None)
    ss.scroll_su = True


# ------------------------------------------------------------------ interfaccia
barra()

if "job" in ss and not os.path.isdir(ss.job):
    del ss["job"]

_, col_bozze, col_arch = st.columns([2, 1, 1])
ris_box = st.container()      # i risultati e la simulazione in corso compaiono qui, in cima alla pagina

voci_bozze = elenco_bozze()
with col_bozze.popover(f"Bozze ({len(voci_bozze)})", icon=":material/edit_note:", width="stretch"):
    st.caption("Dati salvati con «Salva per ora», compresi i file caricati. Sul servizio gratuito Streamlit Cloud il disco "
               "si azzera quando l'app si riavvia: per sicurezza scarica la bozza (zip) e, se serve, ricaricala qui sotto.")
    if voci_bozze:
        b_sel = st.selectbox("Bozza", [x[0] for x in voci_bozze], format_func=dict(voci_bozze).get, key="bozza_sel")
        c1, c2 = st.columns(2)
        if c1.button("Riprendi", width="stretch"):
            carica_bozza(b_sel)
            st.rerun()
        c2.download_button("Scarica (zip)", data= open(zip_bozza(b_sel), "rb").read(),
                           file_name=os.path.basename(b_sel) + "_bozza.zip", key="bozza_dl", width="stretch")
    zb = st.file_uploader("Ricarica una bozza scaricata (.zip)", type=["zip"], key=f"bozza_up__{ss.gen}")
    if zb is not None and st.button("Riprendi la bozza caricata", width="stretch"):
        try:
            importa_bozza(zb)
            st.rerun()
        except (ValueError, zipfile.BadZipFile) as e:
            st.error(f"Bozza non valida: {e}.")
# ------------------------------------------------------------------ archivio delle simulazioni (nulla viene cancellato)
voci_arch = archivio()
with col_arch.popover(f"Archivio ({len(voci_arch)})", icon=":material/folder_open:", width="stretch"):
    st.caption("Ogni simulazione resta qui con i suoi file: l'app non cancella né sovrascrive nulla. Sul servizio gratuito "
               "Streamlit Cloud però il disco del server si azzera quando l'app viene riavviata o aggiornata: scarica "
               "sempre lo zip delle simulazioni che ti servono.")
    if voci_arch:
        scelta = st.selectbox("Simulazione", [x[0] for x in voci_arch], format_func=dict(voci_arch).get, key="arch_sel")
        stato_s, _ = aggiorna_stato(scelta)
        c1, c2 = st.columns(2)
        if stato_s == "in corso":
            if c1.button("Segui", width="stretch"):
                ss.segui = scelta
                st.rerun()
        elif c1.button("Apri", width="stretch", disabled=not os.path.isdir(os.path.join(scelta, "output"))):
            apri_risultati(scelta)
            st.rerun()
        if c2.button("Prepara lo zip", width="stretch", key="arch_zip"):
            ss.zip_arch = zip_tutto(scelta)
        if ss.get("zip_arch") and os.path.exists(ss.zip_arch) and os.path.dirname(ss.zip_arch) == scelta:
            st.download_button("Scarica lo zip", icon=":material/download:", data=open(ss.zip_arch, "rb").read(),
                               file_name=os.path.basename(scelta) + ".zip", key="arch_dl", width="stretch")


if ss.get("bozza_nome"):
    st.info(f"Stai completando la bozza «{ss.bozza_nome}».")

P = {}      # parametri da passare al simulatore
MODI = {"griglia": "Cerca la taglia migliore", "singole": "Configurazioni scelte da me", "producibilita": "Solo producibilità"}
MODI_NOTE = ["Prova tutte le taglie in un intervallo e propone gli ottimi", "Una o più taglie FV + BESS precise, senza griglia",
             "Quanto produce ogni sezione e l'impianto intero"]
with riquadro("modo", "Cosa vuoi calcolare?"), st.container(key="scelta_modo"):
    modo = scegli(st.radio, "modo", "Tipo di calcolo", list(MODI), "griglia", format_func=MODI.get, captions=MODI_NOTE,
                  horizontal=True, label_visibility="collapsed")
solo_prod, singole = modo == "producibilita", modo == "singole"
P["SOLO_PRODUCIBILITA"] = solo_prod
P["GENERA_BUSINESS_PLAN"] = False

with riquadro("sito", "Commessa e sito"):
    P["NOME_SIMULAZIONE"] = txt("nome_sim", "Nome della simulazione (per ritrovarla nell'archivio)", "",
                                placeholder="es. Cortona tre configurazioni")
    committente = txt("committente", "Committente", "", placeholder="es. Rossi S.r.l.")
    P["COMMITTENTE"] = committente
    P["INDIRIZZO"] = txt("indirizzo", "Indirizzo del sito", D["INDIRIZZO"],
                         help="Serve per trovare le coordinate (se LAT/LON sono vuote) e compare in relazione.")
    c1, c2 = st.columns(2)
    with c1:
        lat_t = txt("lat", "Latitudine (facoltativa)", "", placeholder="43.2901",
                    help="Gradi decimali. Se la lasci vuota (con la longitudine) si cerca l'indirizzo.")
    with c2:
        lon_t = txt("lon", "Longitudine (facoltativa)", "", placeholder="11.9712")
    if solo_prod:
        P["CONFIGURAZIONE"] = D["CONFIGURAZIONE"]
    else:
        c1, c2 = st.columns(2)
        with c1:
            P["CONFIGURAZIONE"] = scegli(st.radio, "configurazione", "Tipo di impianto", ["distanza", "sito"], D["CONFIGURAZIONE"],
                                         format_func=lambda x: {"distanza": "Autoconsumo a distanza",
                                                                "sito": "Autoconsumo in sito"}[x])
        with c2:
            P["ZONA_MERCATO"] = scegli(st.selectbox, "zona", "Zona di mercato", ZONE, D["ZONA_MERCATO"],
                                       help="Prezzo di vendita zonale. Toscana = CNOR.")
dist = P["CONFIGURAZIONE"] == "distanza"


def file_caricato(n, label, tipi, **kw):
    """Caricamento di un file; se è vuoto e la bozza ripresa ne ha uno, si usa quello. Ritorna (oggetto, percorso)."""
    f = st.file_uploader(label, type=tipi, key=k(n), **kw)
    da_bozza = BOZZA.get(n) if f is None else None
    if da_bozza and os.path.exists(da_bozza["path"]):
        st.caption(f"📎 Uso il file della bozza: **{da_bozza['nome']}** (caricane un altro per sostituirlo).")
        return None, da_bozza
    return f, None



def _coppie(testo, nome):
    """'400+800; 390+720' -> [[400.0, 800.0], [390.0, 720.0]] (errori in 'errori_rel')."""
    out = []
    for parte in re.split(r"[;\n]+", testo or ""):
        parte = parte.strip()
        if not parte:
            continue
        m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*(?:kwp)?\s*\+\s*(\d+(?:[.,]\d+)?)\s*(?:kwh)?", parte, flags=re.I)
        if not m:
            errori_rel.append(f"{nome}: '{parte}' non è nel formato kWp+kWh (es. 400+800).")
            continue
        out.append([float(m.group(1).replace(",", ".")), float(m.group(2).replace(",", "."))])
    return out


errori_rel = []
with riquadro("sezioni", "Sezioni dell'impianto fotovoltaico"):
    st.caption("Una riga per ogni falda o campo con la stessa esposizione. Azimut: 0 = sud, −90 = est, +90 = ovest. "
               + ("Per ogni sezione scrivi la potenza: il totale si calcola da solo." if solo_prod else
                  "La quota è la parte della potenza totale su quella sezione (1 = tutta; 0,5 e 0,5 = metà e metà)."))
    COL_SEZ = {"nome": st.column_config.TextColumn("Sezione"), "kwp": st.column_config.NumberColumn("Potenza [kWp]", min_value=0.0),
               "quota": st.column_config.NumberColumn("Quota della potenza", min_value=0.0),
               "inclinazione": st.column_config.NumberColumn("Inclinazione [°]", min_value=0.0, max_value=90.0),
               "azimut": st.column_config.NumberColumn("Azimut [°]", min_value=-180.0, max_value=180.0)}
    misura = "kwp" if solo_prod else "quota"
    falde_df = tabella_ed("sezioni_kwp" if solo_prod else "falde", pd.DataFrame([
        {"nome": f["nome"], misura: 100.0 if solo_prod else f["quota"], "inclinazione": f["inclinazione"], "azimut": f["azimut"]}
        for f in D["FALDE"]]), float_cols=(misura, "inclinazione", "azimut"), num_rows="dynamic", width="stretch", hide_index=True,
        column_config=COL_SEZ)
    if solo_prod:
        tot_kwp = float(falde_df.dropna(subset=["kwp", "inclinazione", "azimut"]).kwp.sum())
        st.markdown(f"**Totale impianto: {it(tot_kwp, 2).rstrip('0').rstrip(',')} kWp**")
    P["MONTAGGIO"] = scegli(st.radio, "montaggio", "Posa dei moduli", ["free", "building"], D["MONTAGGIO"], horizontal=True,
                            format_func=lambda x: "A terra / pensilina" if x == "free" else "In aderenza alla copertura",
                            help="In aderenza: i moduli sono meno ventilati e rendono un po' meno; la relazione riporta solo "
                                 "l'ingombro dei moduli, senza il disegno del campo a terra.")
    if P["MONTAGGIO"] == "building" and not solo_prod:
        P["GIOCO_MODULI_M"] = nin("gioco", "Spazio tra un modulo e quelli vicini [cm]", float(D["GIOCO_MODULI_M"] * 100), min_value=0.0,
                                  max_value=20.0, step=0.5, help="Su tutti i lati; di solito 2-3 cm.") / 100
    if solo_prod:
        P["PERDITE_SISTEMA_PCT"] = num("Perdite di sistema [%]", "PERDITE_SISTEMA_PCT", 0, 50, 0.5,
                                       help="Cavi, inverter, sporcamento, disaccoppiamento tra i moduli.")

con_bess, acc, fv_n, b_n = False, "AC", 1, 1
f_cons = cons_bozza = f_prezzi = prezzi_bozza = None
usa_esempio = per_conf = False
if not solo_prod:
    with riquadro("taglie", "Configurazioni da calcolare" if singole else "Taglie da provare"):
        con_bess = spunta(st.toggle, "con_bess", "Con accumulo (BESS)", bool(D["CON_BESS"]))
        acc = "AC"
        P["CONFIGURAZIONI_SINGOLE"] = []
        if singole:
            col_c = ["FV [kWp]"] + (["BESS [kWh]"] if con_bess else [])
            def_c = [x for x in D["RELAZIONE_CONFRONTO"] if isinstance(x, (list, tuple))] or [(300, 400)]
            st.caption("Una riga per configurazione: si calcolano solo queste. Per aggiungerne una scrivi nell'ultima riga, quella vuota.")
            righe_b = BOZZA.get("conf_tab")
            if righe_b and not con_bess:
                BOZZA["conf_tab_fv"] = [{"FV [kWp]": r.get("FV [kWp]")} for r in righe_b]
            ct = tabella_ed("conf_tab" if con_bess else "conf_tab_fv",
                            pd.DataFrame([x[:len(col_c)] for x in def_c], columns=col_c, dtype=float), float_cols=col_c,
                            num_rows="dynamic", hide_index=True, width="stretch",
                            column_config={c: st.column_config.NumberColumn(c, min_value=0.0, format="%g") for c in col_c})
            ct = ct.dropna(how="all")
            coppie, max_c = [], 8 if dist else 4
            if ct.isna().any(axis=None):
                errori_rel.append("Configurazioni: ci sono celle vuote, scrivi kWp e kWh (0 = senza batteria) o elimina la riga.")
            else:
                coppie = list(dict.fromkeys((float(r[0]), float(r[1]) if con_bess else 0.0) for r in ct.itertuples(index=False)))
                if any(x[0] <= 0 for x in coppie):
                    errori_rel.append("Configurazioni: la potenza del fotovoltaico deve essere maggiore di 0.")
                if not coppie:
                    errori_rel.append("Scrivi almeno una configurazione.")
                elif len(coppie) > max_c:
                    errori_rel.append(f"Al massimo {max_c} configurazioni con l'autoconsumo {'a distanza' if dist else 'in sito'} "
                                      f"(ora {len(coppie)}).")
            P["CONFIGURAZIONI_SINGOLE"] = [list(x) for x in coppie]
            P["RELAZIONE_CONFRONTO"] = P["RELAZIONE_DETTAGLIO"] = P["CONFIGURAZIONI_SINGOLE"]
        else:
            c1, c2, c3 = st.columns(3)
            with c1:
                fv_min = nin("fv_min", "FV min [kWp]", float(D["FV_MIN_KWP"]), min_value=1.0, step=5.0)
            with c2:
                fv_max = nin("fv_max", "FV max [kWp]", float(D["FV_MAX_KWP"]), min_value=1.0, step=5.0)
            with c3:
                fv_passo = nin("fv_passo", "Passo [kWp]", float(D["FV_PASSO_KWP"]), min_value=1.0, step=5.0)
            P["FV_MIN_KWP"], P["FV_MAX_KWP"], P["FV_PASSO_KWP"] = fv_min, fv_max, fv_passo
            if con_bess:
                c1, c2, c3 = st.columns(3)
                with c1:
                    b_min = nin("b_min", "BESS min [kWh]", float(D["BESS_MIN_KWH"]), min_value=1.0, step=25.0)
                with c2:
                    b_max = nin("b_max", "BESS max [kWh]", float(D["BESS_MAX_KWH"]), min_value=1.0, step=25.0)
                with c3:
                    b_passo = nin("b_passo", "Passo [kWh]", float(D["BESS_PASSO_KWH"]), min_value=1.0, step=25.0)
                P["BESS_MIN_KWH"], P["BESS_MAX_KWH"], P["BESS_PASSO_KWH"] = b_min, b_max, b_passo
        if con_bess:
            acc = scegli(st.radio, "acc", "Accoppiamento", ["AC", "DC"], D["ACCOPPIAMENTO_BESS"] or "AC", horizontal=True,
                         help="AC: convertitore dedicato, a valle degli inverter. DC: inverter ibrido.")
            arb = spunta(st.checkbox, "arb", "Arbitraggio sui prezzi (carica dalla rete quando costa poco)", False,
                         disabled=(acc != "AC"), help="Disponibile solo con accumulo in AC. L'energia comprata non riceve il premio.")
            P["ARBITRAGGIO"] = bool(arb and acc == "AC")
            if P["ARBITRAGGIO"]:
                P["SPREAD_MINIMO_EUR_MWH"] = num("Margine minimo [€/MWh]", "SPREAD_MINIMO_EUR_MWH", 0, 500, 5)
                P["ARBITRAGGIO_QUOTA_CAPACITA"] = num("Quota di capacità caricabile dalla rete [%]",
                                                      "ARBITRAGGIO_QUOTA_CAPACITA", 0, 100, 5, pct=True)
            if acc == "DC":
                P["RAPPORTO_AC_DC"] = num("Potenza inverter / potenza moduli", "RAPPORTO_AC_DC") if D["RAPPORTO_AC_DC"] else \
                    nin("rapporto_ac_dc", "Potenza inverter / potenza moduli (0 = non limitata)", 0.0, min_value=0.0,
                        max_value=1.5, step=0.05)
                if not P["RAPPORTO_AC_DC"]:
                    P["RAPPORTO_AC_DC"] = None
        P["CON_BESS"] = bool(con_bess)
        P["ACCOPPIAMENTO_BESS"] = acc if con_bess else None

    with riquadro("consumi", "Consumi e prezzi"):
        f_cons, cons_bozza = file_caricato("_file_consumi", "File dei consumi quartorari (xlsx o csv)", ["xlsx", "xls", "csv"],
                                           help="Il file del cliente, con i POD sommati dal programma.")
        usa_esempio = False
        if f_cons is None and cons_bozza is None:
            usa_esempio = spunta(st.checkbox, "usa_esempio", "Usa il file di esempio (Collesalvetti)", True)
        P["UNITA_CONSUMI"] = scegli(st.radio, "unita", "Unità del file consumi", ["kWh", "kW"], D["UNITA_CONSUMI"],
                                    horizontal=True, help="kWh = energia per quarto d'ora; kW = potenza media.")
        f_prezzi, prezzi_bozza = file_caricato("_file_prezzi", "File prezzi GME (facoltativo)", ["xlsx"],
                                               help="Se non lo carichi si usa quello del 2025 incluso nell'applicazione.")

    if not singole:
        with riquadro("obiettivo", "Obiettivo e vincoli"):
            budget = nin("budget", "Budget massimo di investimento [€] (0 = nessun limite)", 0, min_value=0, step=10000)
            P["BUDGET_CLIENTE_EUR"] = budget or None
            c1, c2 = st.columns(2)
            with c1:
                P["PBP_MAX_ANNI"] = nin("pbp_max", "Payback massimo [anni]", float(D["PBP_MAX_ANNI"]), min_value=1.0, step=0.5)
            with c2:
                P["VAN_MINIMO_EUR"] = nin("van_min", "VAN minimo [€]", float(D["VAN_MINIMO_EUR"]), step=10000.0)
            P["CRITERIO_OTTIMO"] = scegli(st.selectbox, "criterio", "Configurazione da proporre", list(OTTIMI), D["CRITERIO_OTTIMO"],
                                          format_func=OTTIMI.get)
            if P["CRITERIO_OTTIMO"] == "target":
                P["AUTOSUFFICIENZA_TARGET"] = num("Autosufficienza richiesta [%]", "AUTOSUFFICIENZA_TARGET", 1, 100, 1, pct=True)
            with st.expander("Pesi degli ottimi combinati"):
                st.caption("Quanto conta ogni indicatore (0 = ignorato, 2 = vale il doppio). Il verso (minimo/massimo) è già fissato.")
                for nome_o, chiave in [("assoluto", "PESI_OTTIMO_ASSOLUTO"), ("finanziario", "PESI_OTTIMO_FINANZIARIO"),
                                       ("energetico", "PESI_OTTIMO_ENERGETICO")]:
                    st.markdown(f"**{OTTIMI[nome_o].split(' (')[0]}**")
                    cols = st.columns(len(D[chiave]))
                    P[chiave] = {}
                    for i, (m, w) in enumerate(D[chiave].items()):
                        n = f"{chiave}_{m}"
                        P[chiave][m] = reg(n, cols[i].slider(PESI_ETICHETTE[m], 0.0, 5.0, float(v(n, w)), 0.5, key=k(n)))

    per_conf = singole and dist        # relazione con flussi di cassa, bolletta, mutuo e iperammortamento
    P["TIPO_RELAZIONE"] = "configurazioni" if per_conf else "ottimi"
    if per_conf:
        with riquadro("relazione", "Relazione"):
            P["TESTO_SCELTA_CONFIGURAZIONI"] = txt(
                "testo_scelta", "Frase che introduce le configurazioni (facoltativa)", D.get("TESTO_SCELTA_CONFIGURAZIONI", ""),
                placeholder="es. Sono analizzate tre configurazioni, emerse dall'incontro con il cliente")
            note = txt("note_ob", "Altri paragrafi dell'obiettivo (uno per riga, facoltativi)",
                       "\n".join(D.get("NOTE_OBIETTIVO") or []), area=True, height=80)
            P["NOTE_OBIETTIVO"] = [x.strip() for x in note.splitlines() if x.strip()]
            P["MUTUI"], P["MUTUO_DESCRIZIONE"] = [], ""
            if spunta(st.toggle, "mutuo_on", "Aggiungi il mutuo (rata e saldo dopo bolletta e mutuo)", bool(D.get("MUTUI"))):
                st.caption("Una riga per ogni piano proposto dalla banca: a ogni configurazione si applica quello con il capitale "
                           "più vicino all'investimento.")
                tm = tabella_ed("mutui", pd.DataFrame(D.get("MUTUI") or [(600000, 6363.93, 120), (700000, 7424.59, 120)],
                                                      columns=["Capitale [€]", "Rata mensile [€]", "Numero di rate"], dtype=float),
                                float_cols=("Capitale [€]", "Rata mensile [€]", "Numero di rate"), num_rows="dynamic",
                                hide_index=True, width="stretch").dropna()
                P["MUTUI"] = [(float(x), float(y), int(z)) for x, y, z in tm.itertuples(index=False) if x > 0 and y > 0 and z > 0]
                if not P["MUTUI"]:
                    errori_rel.append("Mutuo attivo ma senza piani: compila capitale, rata mensile e numero di rate.")
                P["MUTUO_DESCRIZIONE"] = txt("mutuo_desc", "Condizioni del mutuo da riportare in relazione (facoltative)",
                                             D.get("MUTUO_DESCRIZIONE", ""), area=True, height=68,
                                             placeholder="es. Mutuo a rata costante al tasso del 5%, 120 rate mensili da gennaio 2027.")
            P["IPERAMMORTAMENTO"] = spunta(st.toggle, "iper", "Aggiungi il capitolo sull'iperammortamento (L. 199/2025, art. 8 "
                                           "del DI 7/5/2026)", D.get("IPERAMMORTAMENTO", True))
            if P["IPERAMMORTAMENTO"]:
                c1, c2, c3 = st.columns(3)
                with c1:
                    P["IPER_LETTERA_MODULI"] = scegli(st.selectbox, "iper_lett", "Moduli ENEA", ["c", "b"],
                                                      D.get("IPER_LETTERA_MODULI", "c"),
                                                      format_func=lambda x: {"b": "Lettera b) (celle UE ≥ 23,5%)",
                                                                             "c": "Lettera c) (bifacciali UE ≥ 24%)"}[x])
                with c2:
                    sez = nin("iper_sez", "Sezione agevolata [kWp] (0 = automatica)", float(D.get("IPER_SEZIONE_KWP") or 0),
                              min_value=0.0, step=10.0,
                              help="Usata se l'intero campo supera il 105% del fabbisogno. Automatica = multiplo di 50 kWp "
                                   "più grande entro il limite.")
                    P["IPER_SEZIONE_KWP"] = sez or None
                with c3:
                    P["IPER_ALIQUOTA_IRES"] = num("Aliquota IRES [%]", "IPER_ALIQUOTA_IRES", 0, 50, 0.5, pct=True) \
                        if "IPER_ALIQUOTA_IRES" in D else 0.24
                P["IPER_NOTA_MODULI"] = txt("iper_nota", "Frase sui moduli (facoltativa)", D.get("IPER_NOTA_MODULI", ""),
                                            area=True, height=68)
    if not singole:
        with riquadro("relazione", "Relazione"):
            st.caption("La relazione presenta tutti gli ottimi, poi confronta da 2 a 4 configurazioni (A, B, C, D nell'ordine "
                       "scelto) e ne analizza alcune nel dettaglio. Se due voci portano alla stessa configurazione, compare una volta.")
            def_c = [x for x in D["RELAZIONE_CONFRONTO"] if isinstance(x, str) and x in VOCI_RELAZIONE]
            man_def = "; ".join(f"{x[0]:g}+{x[1]:g}" for x in D["RELAZIONE_CONFRONTO"] if isinstance(x, (list, tuple)))
            scelte = reg("scelte", st.multiselect("Configurazioni da confrontare, per obiettivo", list(VOCI_RELAZIONE),
                                                  default=[x for x in v("scelte", def_c) if x in VOCI_RELAZIONE],
                                                  format_func=VOCI_RELAZIONE.get, max_selections=4, key=k("scelte")))
            manuali = _coppie(txt("manuali", "Configurazioni precise da aggiungere al confronto (kWp+kWh, separate da ;)", man_def,
                                  placeholder="400+800; 390+720", help="Vengono simulate anche se sono fuori dalla griglia."),
                              "Confronto")
            confronto = scelte + manuali
            etich = [VOCI_RELAZIONE[x] if isinstance(x, str) else f"{x[0]:g} kWp + {x[1]:g} kWh" for x in confronto]
            def_d = [i for i, x in enumerate(confronto) if (x if isinstance(x, str) else tuple(x)) in
                     [(y if isinstance(y, str) else tuple(map(float, y))) for y in D["RELAZIONE_DETTAGLIO"]]]
            det = reg("det", st.multiselect("Configurazioni da analizzare nel dettaglio", list(range(len(confronto))),
                                            default=[i for i in v("det", def_d) if isinstance(i, int) and i < len(confronto)],
                                            format_func=lambda i: etich[i], key=k("det")))
            P["RELAZIONE_CONFRONTO"] = confronto
            P["RELAZIONE_DETTAGLIO"] = [confronto[i] for i in det]
            if not confronto:
                errori_rel.append("Scegli almeno una configurazione da confrontare in relazione.")
            elif len(confronto) > 4:
                errori_rel.append(f"Al massimo 4 configurazioni a confronto (ora {len(confronto)}).")
            if confronto and not det:
                st.warning("Nessuna configurazione nel dettaglio: la relazione avrà solo il quadro generale e il confronto.")
            des = nin("des", "Autosufficienza desiderata dal cliente [%] (0 = nessuna)", float((D["AUTOSUFFICIENZA_DESIDERATA"] or 0) * 100),
                      min_value=0.0, max_value=100.0, step=1.0, help="Compare nella domanda dell'obiettivo e come linea nei grafici.")
            P["AUTOSUFFICIENZA_DESIDERATA"] = des / 100 or None
    else:
        P["AUTOSUFFICIENZA_DESIDERATA"] = None
    P["CONFIGURAZIONE_DA_ANALIZZARE"] = None                    # grafici di dettaglio sulla configurazione proposta

    with st.expander("Impostazioni avanzate (consumi, prezzi, costi, batteria)", icon=":material/tune:"):
        t1, t2, t3, t4 = st.tabs(["Consumi e tempi", "Prezzi", "Costi", "Batteria e FV"])
        with t1:
            P["ANNO_INIZIO"] = num("Primo anno di esercizio", "ANNO_INIZIO", 2025, 2060, 1, fmt="%d")
            P["VITA_UTILE"] = num("Anni simulati", "VITA_UTILE", 1, 30, 1, fmt="%d")
            P["TASSO_ATTUALIZZAZIONE"] = num("Tasso di attualizzazione [%]", "TASSO_ATTUALIZZAZIONE", 0, 30, 0.5, pct=True)
            CRESCITE = {"nessuna": "Nessuna crescita: consumi come misurati",
                        "costante": "Aumento fisso (stessa % tutti gli anni)",
                        "lineare": "Crescita lineare (+x% ogni anno)",
                        "scalini": "A scalini (come nel simulatore)"}
            P["MODALITA_CRESCITA_CONSUMI"] = scegli(st.selectbox, "crescita", "Crescita dei consumi", list(CRESCITE),
                                                    D["MODALITA_CRESCITA_CONSUMI"] if D["MODALITA_CRESCITA_CONSUMI"] in CRESCITE
                                                    else "nessuna", format_func=CRESCITE.get,
                                                    help="Si usa solo il valore della modalità scelta.")
            P["AUMENTO_CONSUMI"] = num("Aumento fisso dei consumi [%]", "AUMENTO_CONSUMI", -50, 200, 1, pct=True) \
                if P["MODALITA_CRESCITA_CONSUMI"] == "costante" else D["AUMENTO_CONSUMI"]
            P["CRESCITA_CONSUMI"] = num("Crescita annua [%]", "CRESCITA_CONSUMI", -10, 20, 0.5, pct=True) \
                if P["MODALITA_CRESCITA_CONSUMI"] == "lineare" else D["CRESCITA_CONSUMI"]
            if P["MODALITA_CRESCITA_CONSUMI"] == "scalini":
                st.caption("Scalini: " + ", ".join(f"+{a * 100:g}% dal {int(y)}° anno" for y, a in D["SCALINI_CONSUMI"])
                           + " (si cambiano in SCALINI_CONSUMI nel simulatore).")
            P["MOTIVO_AUMENTO_CONSUMI"] = "" if P["MODALITA_CRESCITA_CONSUMI"] == "nessuna" else txt(
                "motivo", "Motivo dell'aumento dei consumi (frase della relazione; vuoto = nessuno)", D["MOTIVO_AUMENTO_CONSUMI"],
                area=True, height=80)
            P["SEED"] = num("Seme casuale", "SEED", 0, 999999, 1, fmt="%d")
        with t2:
            st.caption("Inflazione: di solito la stessa % su prezzo di vendita, bolletta e costi di esercizio (tab «Costi»). "
                       "Il premio sull'energia condivisa resta fisso.")
            P["VARIAZIONE_PREZZO_ACQUISTO"] = num("Variazione annua prezzo di acquisto / bolletta [%]", "VARIAZIONE_PREZZO_ACQUISTO", -10, 20, 0.1, pct=True)
            P["VARIAZIONE_PREZZO_VENDITA"] = num("Variazione annua prezzo di vendita [%]", "VARIAZIONE_PREZZO_VENDITA", -10, 20, 0.1, pct=True)
            if dist:
                P["INCENTIVO_AUTOCONSUMO_EUR_KWH"] = num("Premio sull'energia condivisa [€/kWh]", "INCENTIVO_AUTOCONSUMO_EUR_KWH", 0, 1, 0.005, fmt="%.3f")
            else:
                P["INCENTIVO_AUTOCONSUMO_EUR_KWH"] = nin("incentivo_sito", "Incentivo sull'energia autoconsumata [€/kWh]", 0.0, min_value=0.0,
                                                         max_value=1.0, step=0.005, format="%.3f",
                                                         help="In sito non c'è il premio sull'energia condivisa: 0, salvo casi particolari.")
            P["QUOTA_PREMIO_PRODUTTORE"] = num("Quota del premio al produttore [% energia immessa]", "QUOTA_PREMIO_PRODUTTORE", 0, 100, 5, pct=True)
            pm = nin("prezzo_medio", "Prezzo medio anno 1 [€/MWh] (0 = dal file GME)", 0.0, min_value=0.0, step=5.0)
            P["PREZZO_MEDIO_ANNO1_EUR_MWH"] = pm or None
            st.markdown("**Componenti del prezzo di acquisto** (oltre al PUN; valori dalle bollette Axpo)")
            ETI_COMP = {"perdite_rete": "Perdite di rete [frazione, 0,10 = 10%]", "spread_fornitore": "Spread fornitore [€/kWh]",
                        "dispacciamento": "Dispacciamento [€/kWh]", "capacita": "Capacità [€/kWh]",
                        "trasporto_quota_energia": "Trasporto, quota energia [€/kWh]",
                        "oneri_ASOS_ARIM": "Oneri di sistema ASOS + ARIM [€/kWh]", "accisa": "Accisa [€/kWh]"}
            cc = st.columns(2)
            P["COMPONENTI_ACQUISTO"] = {c: nin_col(cc[i % 2], "comp_" + c, ETI_COMP.get(c, c.replace("_", " ")), float(x),
                                                   step=0.001, format="%.5f")
                                        for i, (c, x) in enumerate(D["COMPONENTI_ACQUISTO"].items())}
        with t3:
            st.markdown("**Costo del fotovoltaico** (chiavi in mano, interpolato sulla taglia)")
            curva_fv = tabella_ed("curva_fv", pd.DataFrame(D["CAPEX_FV_CURVA"], columns=["kWp", "€/kWp"], dtype=float),
                                  float_cols=("kWp", "€/kWp"), num_rows="dynamic", hide_index=True, width="stretch")
            P["CAPEX_FV_FISSO"] = num("Costi fissi FV [€]", "CAPEX_FV_FISSO", 0, None, 1000)
            st.markdown("**Costo dell'accumulo in AC** (€/kWh, interpolato sulla capacità)")
            curva_ac = tabella_ed("curva_ac", pd.DataFrame(D["CAPEX_BESS_CURVA_AC"], columns=["kWh", "€/kWh"], dtype=float),
                                  float_cols=("kWh", "€/kWh"), num_rows="dynamic", hide_index=True, width="stretch")
            st.markdown("**Costo dell'accumulo in DC** (€/kWh, interpolato sulla capacità) - da compilare per usare il DC")
            curva_dc = tabella_ed("curva_dc", pd.DataFrame(D["CAPEX_BESS_CURVA_DC"], columns=["kWh", "€/kWh"], dtype=float),
                                  float_cols=("kWh", "€/kWh"), num_rows="dynamic", hide_index=True, width="stretch")
            P["CAPEX_BESS_FISSO"] = num("Costi fissi accumulo [€]", "CAPEX_BESS_FISSO", 0, None, 1000)
            opex_fisso = spunta(st.toggle, "opex_fisso_on", "Costi di esercizio fissi (stessa cifra per tutte le configurazioni)",
                                bool(D.get("OPEX_FISSO_EUR_ANNO")),
                                help="Es. 5.000 €/anno IVA esclusa, come per il Falconiere. Spento: manutenzione FV in €/kWp "
                                     "più una % del costo dell'accumulo.")
            if opex_fisso:
                P["OPEX_FISSO_EUR_ANNO"] = nin("opex_fisso", "Costi di esercizio fissi [€/anno, primo anno, IVA esclusa]",
                                               float(D.get("OPEX_FISSO_EUR_ANNO") or 5000), min_value=0.0, step=500.0)
                P["OPEX_FV_EUR_KWP_ANNO"], P["OPEX_BESS_PCT_CAPEX"] = D["OPEX_FV_EUR_KWP_ANNO"], D["OPEX_BESS_PCT_CAPEX"]
            else:
                P["OPEX_FISSO_EUR_ANNO"] = 0
                P["OPEX_FV_EUR_KWP_ANNO"] = num("Manutenzione FV [€/kWp/anno]", "OPEX_FV_EUR_KWP_ANNO", 0, None, 1)
                P["OPEX_BESS_PCT_CAPEX"] = num("Manutenzione accumulo [% CAPEX/anno]", "OPEX_BESS_PCT_CAPEX", 0, 20, 0.1, pct=True)
            P["INFLAZIONE_OPEX"] = num("Inflazione costi di esercizio [%]", "INFLAZIONE_OPEX", 0, 20, 0.1, pct=True)
            P["SOSTITUZIONE_INVERTER_PCT_CAPEX"] = num("Sostituzione inverter [% CAPEX FV]", "SOSTITUZIONE_INVERTER_PCT_CAPEX", 0, 100, 1, pct=True)
            an_inv = nin("anno_inverter", "Anno di sostituzione dell'inverter dall'avvio (0 = mai)", 0, min_value=0, max_value=30)
            P["ANNO_SOSTITUZIONE_INVERTER"] = an_inv or None
            P["COSTO_SOSTITUZIONE_BESS_EUR_KWH"] = num("Sostituzione accumulo [€/kWh]", "COSTO_SOSTITUZIONE_BESS_EUR_KWH", 0, None, 10)
            P["CALO_PREZZO_BESS_ANNUO"] = num("Calo annuo costo accumulo [%]", "CALO_PREZZO_BESS_ANNUO", 0, 20, 0.5, pct=True)
        with t4:
            P["PERDITE_SISTEMA_PCT"] = num("Perdite di sistema FV [%]", "PERDITE_SISTEMA_PCT", 0, 50, 0.5)
            P["DEGRADO_FV_PRIMO_ANNO"] = num("Degrado FV primo anno [%]", "DEGRADO_FV_PRIMO_ANNO", 0, 10, 0.1, pct=True)
            P["DEGRADO_FV_ANNUO"] = num("Degrado FV annuo [%]", "DEGRADO_FV_ANNUO", 0, 5, 0.05, pct=True)
            lim = nin("limite_imm", "Limite di immissione [kW] (0 = nessuno)", 0.0, min_value=0.0, step=10.0)
            P["LIMITE_IMMISSIONE_KW"] = lim or None
            P["SOC_MIN"] = num("Stato di carica minimo [%]", "SOC_MIN", 0, 50, 1, pct=True)
            P["SOC_MAX"] = num("Stato di carica massimo [%]", "SOC_MAX", 50, 100, 1, pct=True)
            P["C_RATE"] = num("C-rate (potenza = capacità × C-rate)", "C_RATE", 0.1, 4, 0.1)
            P["RENDIMENTO_ROUND_TRIP"] = num("Rendimento round trip [%]", "RENDIMENTO_ROUND_TRIP", 50, 100, 1, pct=True)
else:
    P["VITA_UTILE"] = D["VITA_UTILE"]
with riquadro("copertina", "Copertina"):
    mask, mask_bozza = file_caricato("_file_mascherina", "Mascherina Erre Energie (.docx, facoltativa)", ["docx"],
                                     help="Prima pagina da usare come copertina della relazione.")

# ------------------------------------------------------------------ controlli prima dell'avvio
errori, avvisi = [], []


def _coord(t, nome):
    t = t.strip().replace(",", ".")
    if not t:
        return None
    try:
        return float(t)
    except ValueError:
        errori.append(f"{nome} deve essere un numero (es. 43.2901).")
        return None


lat, lon = _coord(lat_t, "La latitudine"), _coord(lon_t, "La longitudine")
if lat is not None and lon is not None and not (35 <= lat <= 48 and 6 <= lon <= 19.5):
    avvisi.append("Le coordinate non sembrano in Italia: controlla l'ordine (prima latitudine, poi longitudine).")
P["LAT"], P["LON"] = lat, lon
if (lat is None) != (lon is None):
    errori.append("Indica sia la latitudine sia la longitudine, oppure nessuna delle due.")
if lat is None and not P["INDIRIZZO"].strip():
    errori.append("Serve l'indirizzo oppure le coordinate.")
if not solo_prod and f_cons is None and cons_bozza is None and not usa_esempio:
    errori.append("Carica il file dei consumi (o spunta il file di esempio).")
if modo == "griglia":
    fv_n = griglia_n(fv_min, fv_max, fv_passo)
    b_n = griglia_n(P["BESS_MIN_KWH"], P["BESS_MAX_KWH"], P["BESS_PASSO_KWH"]) if con_bess else 1
    if fv_n == 0 or b_n == 0:
        errori.append("Gli intervalli FV/BESS non sono validi (il massimo deve essere almeno il minimo).")
falde = []
for i, r in enumerate(falde_df.dropna(subset=[misura, "inclinazione", "azimut"]).to_dict("records"), 1):
    if float(r[misura]) > 0:
        falde.append({"nome": str(r["nome"] or f"Sezione {i}"), "quota": float(r[misura]), "inclinazione": float(r["inclinazione"]),
                      "azimut": float(r["azimut"]), **({"kwp": float(r["kwp"])} if solo_prod else {})})
if falde_df.dropna(how="all").isna().any(axis=None):
    avvisi.append("Sezioni: le righe con celle vuote non vengono considerate.")
if not falde:
    errori.append("Inserisci almeno una sezione con " + ("potenza" if solo_prod else "quota") + " maggiore di 0.")
if len({f["nome"] for f in falde}) < len(falde):
    errori.append("Due sezioni hanno lo stesso nome: rendili diversi.")
P["FALDE"] = falde


def _curva(df, nome, obbligatoria):
    """Tabella (taglia, costo) -> lista ordinata di coppie; righe vuote ignorate, errori in 'errori'."""
    d = df.dropna(how="all")
    if d.isna().any(axis=None):
        if obbligatoria:
            errori.append(f"{nome}: ci sono celle vuote, compila tutti i valori (o elimina la riga).")
        return [[float(a), None if pd.isna(b) else float(b)] for a, b in d.fillna({d.columns[0]: 0}).values]
    c = sorted([float(a), float(b)] for a, b in d.values)
    if obbligatoria and not c:
        errori.append(f"{nome}: la curva è vuota.")
    if any(x[0] <= 0 or x[1] < 0 for x in c) or len({x[0] for x in c}) < len(c):
        errori.append(f"{nome}: taglie positive e diverse tra loro, costi non negativi.")
    return c


if not solo_prod:
    P["CAPEX_FV_CURVA"] = _curva(curva_fv, "Costo del fotovoltaico", True)
    P["CAPEX_BESS_CURVA_AC"] = _curva(curva_ac, "Costo dell'accumulo in AC", con_bess and acc == "AC")
    P["CAPEX_BESS_CURVA_DC"] = _curva(curva_dc, "Costo dell'accumulo in DC", con_bess and acc == "DC")
errori += errori_rel
n_conf = len(P["CONFIGURAZIONI_SINGOLE"]) if singole else fv_n * b_n
if n_conf > MAX_CONFIG:
    errori.append(f"{n_conf} configurazioni sono troppe (massimo {MAX_CONFIG}): allarga il passo o restringi gli intervalli.")
n_min = max(1, round(n_conf * 0.5 / 60 + 0.5))
if solo_prod:
    st.caption("Bastano pochi secondi, più il primo scaricamento dei dati PVGIS del sito.")
else:
    st.caption((f"**{n_conf} {'configurazione' if n_conf == 1 else 'configurazioni'}**" if singole else
                f"Griglia: {fv_n} × {b_n} = **{n_conf} configurazioni**") + f" · circa {n_min} {'minuto' if n_min == 1 else 'minuti'}, più "
               "il primo scaricamento dei dati PVGIS. Il calcolo continua anche se chiudi la pagina.")
for m in avvisi:
    st.warning(m)
for m in errori:
    st.error(m)


# ------------------------------------------------------------------ pulsanti
avvia = st.button("Calcola la producibilità" if solo_prod else "Avvia la simulazione", icon=":material/play_arrow:", type="primary", disabled=bool(errori), width="stretch")
c1, c2 = st.columns(2)
salva = c1.button("Salva per ora", icon=":material/save:", width="stretch", help="Salva i dati inseriti (anche incompleti) per riprenderli dopo.")
if c2.button("Svuota campi", icon=":material/mop:", width="stretch"):
    ss.conferma_svuota = True
if ss.get("conferma_svuota"):
    st.warning("Svuotare tutti i campi? I dati non salvati andranno persi.")
    c1, c2 = st.columns(2)
    if c1.button("Sì, svuota", width="stretch"):
        svuota_campi()
        st.rerun()
    if c2.button("Annulla", width="stretch"):
        ss.pop("conferma_svuota", None)
        st.rerun()

if salva:
    nome_b = P.get("NOME_SIMULAZIONE") or committente or "bozza"
    d = nuova_cartella(nome_b, BOZZE)
    files = {}
    for n, car, bz in (("_file_consumi", f_cons, cons_bozza), ("_file_prezzi", f_prezzi, prezzi_bozza),
                       ("_file_mascherina", mask, mask_bozza)):
        p, nome_f = salva_file(car, bz, d, n.strip("_"))
        if p:
            files[n] = dict(nome=nome_f, file=os.path.basename(p))
    scrivi_json(os.path.join(d, "bozza.json"),
                dict(nome=nome_b, salvata=datetime.now().strftime("%d/%m/%Y %H:%M"), valori=VAL, file=files))
    ss.bozza_salvata = d
if ss.get("bozza_salvata") and os.path.isdir(ss.bozza_salvata):
    st.success(f"Bozza salvata: «{os.path.basename(ss.bozza_salvata)}». La ritrovi in «Bozze» in cima alla pagina.")
    st.download_button("Scarica anche una copia della bozza (zip)", icon=":material/download:", data=open(zip_bozza(ss.bozza_salvata), "rb").read(),
                       file_name=os.path.basename(ss.bozza_salvata) + "_bozza.zip", key="bozza_salvata_dl", width="stretch")

if avvia:
    job = nuova_cartella(P.get("NOME_SIMULAZIONE") or committente or "")
    if not solo_prod:
        cons_path, _ = salva_file(f_cons, cons_bozza, job, "consumi")
        P["FILE_CONSUMI"] = cons_path or os.path.join(QUI, "dati", "esempio_consumi.xlsx")
        prezzi_path, _ = salva_file(f_prezzi, prezzi_bozza, job, "prezzi")
        P["FILE_PREZZI"] = prezzi_path or os.path.join(QUI, "dati", "Anno_2025_12_15.xlsx")
    mask_path, _ = salva_file(mask, mask_bozza, job, "mascherina")
    if mask_path:
        P["FILE_MASCHERINA"] = mask_path
    scrivi_json(os.path.join(job, "params.json"), json.loads(json.dumps(
        dict(parametri=P, cache_pvgis=CACHE_PVGIS, timeout_s=TIMEOUT_S), default=str)))
    with open(os.path.join(job, "log.txt"), "w", encoding="utf-8") as log_f:
        proc = subprocess.Popen([sys.executable, "-u", os.path.join(QUI, "runner.py"), job], stdout=log_f,
                                stderr=subprocess.STDOUT, start_new_session=True,      # indipendente dalla pagina
                                env={**os.environ, "MPLBACKEND": "Agg", "PYTHONIOENCODING": "utf-8"})
    scrivi_json(os.path.join(job, "meta.json"), dict(stato="in corso", pid=proc.pid, sito=P.get("INDIRIZZO", ""),
                                                     nome=P.get("NOME_SIMULAZIONE", ""),
                                                     inizio=datetime.now().strftime("%d/%m/%Y %H:%M"), t0=time.time()))
    ss.segui = job
    for x in ("job", "zip", "bozza_salvata"):
        ss.pop(x, None)
    st.rerun()


job = ss.get("job")
if job:
  with ris_box:
      out = os.path.join(job, "output")
      st.header("Risultati")
      log = open(os.path.join(job, "log.txt"), encoding="utf-8", errors="replace").read() \
          if os.path.exists(os.path.join(job, "log.txt")) else ""
      avv = [r.strip() for r in log.splitlines() if r.strip().startswith("!")]

      xlsx = glob.glob(os.path.join(out, "*.xlsx"))
      prod = leggi_json(os.path.join(out, "producibilita.json"))
      if prod:
          mostra_producibilita(prod)
      elif xlsx:
          try:
              mostra_simulazione(xlsx[0])
          except Exception as e:
              st.info(f"Tabella dei risultati non leggibile ({e}); vedi l'Excel.")

      avv = list(dict.fromkeys(a.lstrip("! ").strip() for a in avv))
      if avv:
          with st.expander(f"Avvisi della simulazione ({len(avv)})", icon=":material/warning:"):
              for a in avv:
                  st.warning(a)
      st.subheader("Scarica")
      pdfs = {os.path.basename(p): p for p in glob.glob(os.path.join(out, "*.pdf"))}
      docs = {os.path.basename(p): p for p in glob.glob(os.path.join(out, "*.docx"))}
      if docs and not pdfs:
          st.info("Conversione in PDF non disponibile su questo server (manca LibreOffice): scarica i file Word.")
      nomi = {"relazione_20anni_FV_BESS": "Relazione tecnico-economica",
              "relazione_configurazioni_FV_BESS": "Relazione per configurazioni", "relazione_producibilita_FV": "Relazione"}
      for base, titolo in nomi.items():
          if base + ".docx" not in docs:
              continue
          cols = st.columns(2)
          if base + ".pdf" in pdfs:
              cols[0].download_button(f"{titolo} (PDF)", icon=":material/picture_as_pdf:", data= open(pdfs[base + ".pdf"], "rb").read(), file_name=base + ".pdf",
                                      mime="application/pdf", key="pdf_" + base, width="stretch")
          if base + ".docx" in docs:
              cols[1].download_button(f"{titolo} (Word)", icon=":material/description:", data= open(docs[base + ".docx"], "rb").read(), file_name=base + ".docx",
                                      key="doc_" + base, width="stretch")
      cols = st.columns(2)
      if xlsx:
          cols[0].download_button("Risultati (Excel)", icon=":material/table_view:", data= open(xlsx[0], "rb").read(), file_name=os.path.basename(xlsx[0]), key="xls",
                                  width="stretch")
      cols[1].download_button("Registro del calcolo (txt)", icon=":material/terminal:", data= log.encode("utf-8"), file_name="console.txt", key="log", width="stretch")
      if st.button("Prepara lo zip con tutto", icon=":material/folder_zip:", width="stretch"):
          ss.zip = zip_tutto(out)
      if ss.get("zip") and os.path.exists(ss.zip):
          st.download_button("Scarica lo zip", icon=":material/download:", data=open(ss.zip, "rb").read(), file_name="risultati_FV_BESS.zip",
                             key="zipdl", width="stretch")
      if os.path.exists(CACHE_PVGIS):
          st.download_button("Dati PVGIS scaricati (pvgis_cache.json)", icon=":material/wb_sunny:", data= open(CACHE_PVGIS, "rb").read(),
                             file_name="pvgis_cache.json", mime="application/json", key="pvgis_dl", width="stretch",
                             help="Producibilità oraria PVGIS di tutti i siti simulati da quando l'app è stata avviata: "
                                  "serve per rifare la simulazione altrove con gli stessi dati.")

      graf = sorted(glob.glob(os.path.join(out, "grafici_20anni", "*.png")))
      graf_rel = sorted(glob.glob(os.path.join(out, "grafici_20anni", "per_relazione", "generali", "G*.png")))
      if graf or graf_rel:
          with st.expander("Grafici principali"):
              for p in [g for g in graf if os.path.basename(g).startswith("11_")] + graf_rel:
                  st.image(p, width="stretch")
      with st.expander("Registro del calcolo"):
          st.code(log, language=None)
      st.caption(f"Questa simulazione è salvata nell'archivio come «{os.path.basename(job)}».")
      if st.button("Nuova simulazione (questa resta nell'archivio)", icon=":material/add:", width="stretch"):
          for x in ("job", "zip"):
              ss.pop(x, None)
          st.rerun()

      if ss.pop("scroll_su", False):          # riporta la pagina in cima (comodo da telefono)
          try:
              import streamlit.components.v1 as components
              components.html("<script>for (const s of ['[data-testid=stMain]','section.main','.main']) {"
                              "const e = window.parent.document.querySelector(s); if (e) e.scrollTo(0, 0);}</script>", height=0)
          except Exception:                                    # funzione tolta nelle versioni future: si rinuncia allo scorrimento
              pass


# ------------------------------------------------------------------ simulazione in corso (in fondo allo script, mostrata in cima)
# La simulazione gira in un processo indipendente: qui la pagina si limita a seguirne il registro. Se la pagina si chiude,
# il calcolo continua; riaprendo l'app la si ritrova nell'archivio (o in questo riquadro, con "Segui").
in_corso = [(d, e) for d, e in voci_arch if aggiorna_stato(d)[0] == "in corso"]
if not ss.get("segui") and in_corso:
    with ris_box:
        for d, e in in_corso:
            c1, c2 = st.columns([3, 1])
            c1.info(f"⏳ Simulazione in corso: **{os.path.basename(d)}**")
            if c2.button("Segui", key="segui_" + os.path.basename(d), width="stretch"):
                ss.segui = d
                st.rerun()

seg = ss.get("segui")
if seg:
    with ris_box:
        meta = leggi_json(os.path.join(seg, "meta.json"))
        with st.status(f"Simulazione «{os.path.basename(seg)}» in corso… puoi chiudere la pagina: la ritrovi "
                       "nell'archivio.", expanded=True) as box:
            riquadro = st.empty()
            while aggiorna_stato(seg)[0] == "in corso":
                riquadro.code(coda_log(seg) or "Avvio…", language=None)
                time.sleep(2)
            stato_f, meta = aggiorna_stato(seg)
            riquadro.empty()
            ss.pop("segui", None)
            if stato_f == "ok":
                box.update(label="Simulazione completata: preparo i PDF…", state="running")
                apri_risultati(seg)
                box.update(label="Simulazione completata", state="complete", expanded=False)
                svuota_campi()                        # campi vuoti per la prossima simulazione (i dati restano nel job)
                st.rerun()
            else:
                box.update(label="Simulazione non riuscita" if stato_f == "errore" else "Simulazione interrotta",
                           state="error", expanded=True)
                msg = [r for r in coda_log(seg, 40).splitlines() if r.strip()][-6:]
                st.error("La simulazione si è fermata:\n\n" + "\n".join(msg))
