"""Simulatore FV + BESS - interfaccia web (Streamlit), pensata anche per il telefono.

Avvio locale:  streamlit run app.py
Il codice del simulatore è in simulatore_fv_bess.py; runner.py lo esegue in un processo separato.
Ogni simulazione resta nell'archivio (cartella SIM_JOBS_DIR): nulla viene cancellato o sovrascritto dall'app.
"""
import glob
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import re
import time
import zipfile
from datetime import datetime

import pandas as pd
import streamlit as st

QUI = os.path.dirname(os.path.abspath(__file__))
JOBS = os.environ.get("SIM_JOBS_DIR", os.path.join(QUI, "archivio_simulazioni"))   # archivio: nulla viene cancellato
CACHE_PVGIS = os.path.join(JOBS, "_cache", "pvgis_cache.json")
MAX_CONFIG = 600            # tetto alle configurazioni della griglia (tempo di calcolo)
TIMEOUT_S = 40 * 60
os.makedirs(JOBS, exist_ok=True)

st.set_page_config(page_title="Simulatore FV + BESS", page_icon="☀️", layout="centered")
st.markdown("""<style>
.block-container {padding-top: 1.2rem; padding-bottom: 3rem; max-width: 760px;}
.stButton>button, .stDownloadButton>button {width: 100%; min-height: 3rem; font-size: 1.05rem;}
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ accesso con password (facoltativa)
def _password_richiesta():
    try:
        return st.secrets.get("password") or os.environ.get("SIM_PASSWORD")
    except Exception:
        return os.environ.get("SIM_PASSWORD")


pw = _password_richiesta()
if pw and not st.session_state.get("ok"):
    st.title("☀️ Simulatore FV + BESS")
    if st.text_input("Password", type="password") == pw:
        st.session_state.ok = True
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


def num(label, chiave, minimo=None, massimo=None, passo=None, pct=False, help=None, fmt=None, key=None):
    """Campo numerico con valore iniziale preso dal simulatore (pct: il simulatore usa frazioni, qui si scrive in %)."""
    v = D[chiave] * (100 if pct else 1)
    isint = isinstance(D[chiave], int) and not isinstance(D[chiave], bool) and not pct
    kw = dict(label=label, value=int(v) if isint else float(v), help=help, key=key or "n_" + chiave)
    if minimo is not None:
        kw["min_value"] = type(kw["value"])(minimo)
    if massimo is not None:
        kw["max_value"] = type(kw["value"])(massimo)
    if passo is not None:
        kw["step"] = type(kw["value"])(passo)
    if fmt:
        kw["format"] = fmt
    x = st.number_input(**kw)
    return x / 100 if pct else x


def griglia_n(a, b, p):
    return len(range(int(a), int(b) + 1, int(p))) if p > 0 and b >= a else 0


# ------------------------------------------------------------------ interfaccia
st.title("☀️ Simulatore FV + BESS")
st.caption("Valutazione tecnico-economica a 20 anni, passo di 15 minuti. Compila i dati, premi **Avvia** e scarica la relazione.")

if "job" in st.session_state and not os.path.isdir(st.session_state.job):
    del st.session_state["job"]

ris_box = st.container()      # i risultati compaiono qui, in cima alla pagina (comodo da telefono)

P = {}      # parametri da passare al simulatore
with st.container(border=True):
    st.subheader("1 · Commessa")
    committente = st.text_input("Committente", value="", placeholder="es. Rossi S.r.l.")
    P["COMMITTENTE"] = committente
    P["INDIRIZZO"] = st.text_input("Indirizzo del sito", value=D["INDIRIZZO"],
                                   help="Serve per trovare le coordinate (se LAT/LON sono vuote) e compare in relazione.")
    c1, c2 = st.columns(2)
    lat_t = c1.text_input("Latitudine (facoltativa)", value="", placeholder="43.2901",
                          help="Gradi decimali. Se la lasci vuota (con la longitudine) si cerca l'indirizzo.")
    lon_t = c2.text_input("Longitudine (facoltativa)", value="", placeholder="11.9712")
    P["ZONA_MERCATO"] = st.selectbox("Zona di mercato", ZONE, index=ZONE.index(D["ZONA_MERCATO"]),
                                     help="Prezzo di vendita zonale. Toscana = CNOR.")
    P["CONFIGURAZIONE"] = st.radio("Tipo di impianto", ["distanza", "sito"], horizontal=True,
                                   format_func=lambda x: {"distanza": "Autoconsumo a distanza",
                                                          "sito": "Autoconsumo in sito"}[x],
                                   index=["distanza", "sito"].index(D["CONFIGURAZIONE"]))

with st.container(border=True):
    st.subheader("2 · Consumi e prezzi")
    f_cons = st.file_uploader("File dei consumi quartorari (xlsx o csv)", type=["xlsx", "xls", "csv"],
                              help="Il file del cliente, con i POD sommati dal programma.")
    usa_esempio = False
    if f_cons is None:
        usa_esempio = st.checkbox("Usa il file di esempio (Collesalvetti)", value=True)
    P["UNITA_CONSUMI"] = st.radio("Unità del file consumi", ["kWh", "kW"], horizontal=True,
                                  index=["kWh", "kW"].index(D["UNITA_CONSUMI"]),
                                  help="kWh = energia per quarto d'ora; kW = potenza media.")
    f_prezzi = st.file_uploader("File prezzi GME (facoltativo)", type=["xlsx"],
                                help="Se non lo carichi si usa quello del 2025 incluso nell'applicazione.")

with st.container(border=True):
    st.subheader("3 · Fotovoltaico")
    c1, c2, c3 = st.columns(3)
    fv_min = c1.number_input("FV min [kWp]", value=float(D["FV_MIN_KWP"]), min_value=1.0, step=5.0)
    fv_max = c2.number_input("FV max [kWp]", value=float(D["FV_MAX_KWP"]), min_value=1.0, step=5.0)
    fv_passo = c3.number_input("Passo [kWp]", value=float(D["FV_PASSO_KWP"]), min_value=1.0, step=5.0)
    P["FV_MIN_KWP"], P["FV_MAX_KWP"], P["FV_PASSO_KWP"] = fv_min, fv_max, fv_passo
    st.markdown("**Falde** (inclinazione e orientamento; azimut 0 = sud, −90 = est, +90 = ovest)")
    falde_df = st.data_editor(
        pd.DataFrame([dict(nome=f["nome"], quota=f["quota"], inclinazione=f["inclinazione"], azimut=f["azimut"])
                      for f in D["FALDE"]]),
        num_rows="dynamic", width="stretch", hide_index=True, key="falde")
    P["MONTAGGIO"] = st.radio("Montaggio", ["free", "building"], horizontal=True,
                              format_func=lambda x: "A terra / pensilina" if x == "free" else "Integrato",
                              index=["free", "building"].index(D["MONTAGGIO"]))

with st.container(border=True):
    st.subheader("4 · Accumulo (BESS)")
    con_bess = st.toggle("Includi l'accumulo", value=bool(D["CON_BESS"]))
    acc = "AC"
    if con_bess:
        acc = st.radio("Accoppiamento", ["AC", "DC"], horizontal=True, index=["AC", "DC"].index(D["ACCOPPIAMENTO_BESS"]),
                       help="AC: convertitore dedicato, a valle degli inverter. DC: inverter ibrido.")
        c1, c2, c3 = st.columns(3)
        b_min = c1.number_input("BESS min [kWh]", value=float(D["BESS_MIN_KWH"]), min_value=1.0, step=25.0)
        b_max = c2.number_input("BESS max [kWh]", value=float(D["BESS_MAX_KWH"]), min_value=1.0, step=25.0)
        b_passo = c3.number_input("Passo [kWh]", value=float(D["BESS_PASSO_KWH"]), min_value=1.0, step=25.0)
        P["BESS_MIN_KWH"], P["BESS_MAX_KWH"], P["BESS_PASSO_KWH"] = b_min, b_max, b_passo
        arb = st.checkbox("Arbitraggio sui prezzi (carica dalla rete quando costa poco)", value=False,
                          disabled=(acc != "AC"),
                          help="Disponibile solo con accumulo in AC. L'energia comprata non riceve il premio.")
        P["ARBITRAGGIO"] = bool(arb and acc == "AC")
        if P["ARBITRAGGIO"]:
            P["SPREAD_MINIMO_EUR_MWH"] = num("Margine minimo [€/MWh]", "SPREAD_MINIMO_EUR_MWH", 0, 500, 5)
            P["ARBITRAGGIO_QUOTA_CAPACITA"] = num("Quota di capacità caricabile dalla rete [%]",
                                                  "ARBITRAGGIO_QUOTA_CAPACITA", 0, 100, 5, pct=True)
        if acc == "DC":
            P["RAPPORTO_AC_DC"] = num("Potenza inverter / potenza moduli", "RAPPORTO_AC_DC") if D["RAPPORTO_AC_DC"] else \
                st.number_input("Potenza inverter / potenza moduli (0 = non limitata)", value=0.0, min_value=0.0, max_value=1.5,
                                step=0.05)
            if not P["RAPPORTO_AC_DC"]:
                P["RAPPORTO_AC_DC"] = None
    P["CON_BESS"] = bool(con_bess)
    P["ACCOPPIAMENTO_BESS"] = acc if con_bess else None

with st.container(border=True):
    st.subheader("5 · Obiettivo e vincoli")
    budget = st.number_input("Budget massimo di investimento [€] (0 = nessun limite)", value=0, min_value=0, step=10000)
    P["BUDGET_CLIENTE_EUR"] = budget or None
    c1, c2 = st.columns(2)
    P["PBP_MAX_ANNI"] = c1.number_input("Payback massimo [anni]", value=float(D["PBP_MAX_ANNI"]), min_value=1.0, step=0.5)
    P["VAN_MINIMO_EUR"] = c2.number_input("VAN minimo [€]", value=float(D["VAN_MINIMO_EUR"]), step=10000.0)
    P["CRITERIO_OTTIMO"] = st.selectbox("Configurazione da proporre", list(OTTIMI), format_func=OTTIMI.get,
                                        index=list(OTTIMI).index(D["CRITERIO_OTTIMO"]))
    if P["CRITERIO_OTTIMO"] == "target":
        P["AUTOSUFFICIENZA_TARGET"] = num("Autosufficienza richiesta [%]", "AUTOSUFFICIENZA_TARGET", 1, 100, 1, pct=True)
    with st.expander("Pesi degli ottimi combinati"):
        st.caption("Quanto conta ogni indicatore (0 = ignorato, 2 = vale il doppio). Il verso (minimo/massimo) è già fissato.")
        for nome_o, chiave in [("assoluto", "PESI_OTTIMO_ASSOLUTO"), ("finanziario", "PESI_OTTIMO_FINANZIARIO"),
                               ("energetico", "PESI_OTTIMO_ENERGETICO")]:
            st.markdown(f"**{OTTIMI[nome_o].split(' (')[0]}**")
            cols = st.columns(len(D[chiave]))
            P[chiave] = {m: cols[i].slider(PESI_ETICHETTE[m], 0.0, 5.0, float(w), 0.5, key=f"{chiave}_{m}")
                         for i, (m, w) in enumerate(D[chiave].items())}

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
with st.container(border=True):
    st.subheader("6 · Relazione")
    P["NOME_SIMULAZIONE"] = st.text_input("Nome della simulazione (per ritrovarla nell'archivio)", value="",
                                          placeholder="es. Cortona griglia completa")
    st.caption("La relazione presenta tutti gli ottimi, poi confronta da 2 a 4 configurazioni (A, B, C, D nell'ordine "
               "scelto) e ne analizza alcune nel dettaglio. Se due voci portano alla stessa configurazione, compare una volta.")
    def_c = [v for v in D["RELAZIONE_CONFRONTO"] if isinstance(v, str) and v in VOCI_RELAZIONE]
    man_def = "; ".join(f"{v[0]:g}+{v[1]:g}" for v in D["RELAZIONE_CONFRONTO"] if isinstance(v, (list, tuple)))
    scelte = st.multiselect("Configurazioni da confrontare, per obiettivo", list(VOCI_RELAZIONE), default=def_c,
                            format_func=VOCI_RELAZIONE.get, max_selections=4)
    manuali = _coppie(st.text_input("Configurazioni precise da aggiungere al confronto (kWp+kWh, separate da ;)",
                                    value=man_def, placeholder="400+800; 390+720",
                                    help="Vengono simulate anche se sono fuori dalla griglia."), "Confronto")
    confronto = scelte + manuali
    etich = [VOCI_RELAZIONE[v] if isinstance(v, str) else f"{v[0]:g} kWp + {v[1]:g} kWh" for v in confronto]
    def_d = [i for i, v in enumerate(confronto) if (v if isinstance(v, str) else tuple(v)) in
             [(x if isinstance(x, str) else tuple(map(float, x))) for x in D["RELAZIONE_DETTAGLIO"]]]
    det = st.multiselect("Configurazioni da analizzare nel dettaglio", list(range(len(confronto))), default=def_d,
                         format_func=lambda i: etich[i])
    P["RELAZIONE_CONFRONTO"] = confronto
    P["RELAZIONE_DETTAGLIO"] = [confronto[i] for i in det]
    if not confronto:
        errori_rel.append("Scegli almeno una configurazione da confrontare in relazione.")
    elif len(confronto) > 4:
        errori_rel.append(f"Al massimo 4 configurazioni a confronto (ora {len(confronto)}).")
    if confronto and not det:
        st.warning("Nessuna configurazione nel dettaglio: la relazione avrà solo il quadro generale e il confronto.")
    c1, c2 = st.columns(2)
    des = c1.number_input("Autosufficienza desiderata dal cliente [%] (0 = nessuna)",
                          value=float((D["AUTOSUFFICIENZA_DESIDERATA"] or 0) * 100), min_value=0.0, max_value=100.0, step=1.0,
                          help="Compare nella domanda dell'obiettivo e come linea nei grafici.")
    P["AUTOSUFFICIENZA_DESIDERATA"] = des / 100 or None
    det_bp = c2.text_input("Configurazione per business plan e foglio Dettaglio_annuale (kWp+kWh; vuoto = proposta)",
                           value=(f"{D['CONFIGURAZIONE_DA_ANALIZZARE'][0]:g}+{D['CONFIGURAZIONE_DA_ANALIZZARE'][1]:g}"
                                  if D["CONFIGURAZIONE_DA_ANALIZZARE"] else ""))
    bp = _coppie(det_bp, "Business plan")
    P["CONFIGURAZIONE_DA_ANALIZZARE"] = bp[0] if bp else None
    P["MOTIVO_AUMENTO_CONSUMI"] = st.text_area("Motivo dell'aumento dei consumi (frase della relazione; vuoto = nessuno)",
                                               value=D["MOTIVO_AUMENTO_CONSUMI"], height=80)

with st.expander("⚙️ Impostazioni avanzate (consumi, prezzi, costi, batteria)"):
    t1, t2, t3, t4 = st.tabs(["Consumi e tempi", "Prezzi", "Costi", "Batteria e FV"])
    with t1:
        P["ANNO_INIZIO"] = num("Primo anno di esercizio", "ANNO_INIZIO", 2025, 2060, 1, fmt="%d")
        P["VITA_UTILE"] = num("Anni simulati", "VITA_UTILE", 1, 30, 1, fmt="%d")
        P["TASSO_ATTUALIZZAZIONE"] = num("Tasso di attualizzazione [%]", "TASSO_ATTUALIZZAZIONE", 0, 30, 0.5, pct=True)
        P["MODALITA_CRESCITA_CONSUMI"] = st.selectbox("Crescita dei consumi", ["costante", "lineare", "scalini"],
                                                      index=["costante", "lineare", "scalini"].index(D["MODALITA_CRESCITA_CONSUMI"]),
                                                      help="costante: +x% fisso; lineare: +x% per ogni anno; scalini: vedi simulatore.")
        P["AUMENTO_CONSUMI"] = num("Aumento costante dei consumi [%]", "AUMENTO_CONSUMI", -50, 200, 1, pct=True)
        P["CRESCITA_CONSUMI"] = num("Crescita lineare annua [%]", "CRESCITA_CONSUMI", -10, 20, 0.5, pct=True)
        P["SEED"] = num("Seme casuale", "SEED", 0, 999999, 1, fmt="%d")
    with t2:
        P["VARIAZIONE_PREZZO_ACQUISTO"] = num("Variazione annua prezzo di acquisto [%]", "VARIAZIONE_PREZZO_ACQUISTO", -10, 20, 0.5, pct=True)
        P["VARIAZIONE_PREZZO_VENDITA"] = num("Variazione annua prezzo di vendita [%]", "VARIAZIONE_PREZZO_VENDITA", -10, 20, 0.5, pct=True)
        P["INCENTIVO_AUTOCONSUMO_EUR_KWH"] = num("Premio sull'energia condivisa [€/kWh]", "INCENTIVO_AUTOCONSUMO_EUR_KWH", 0, 1, 0.005, fmt="%.3f")
        P["QUOTA_PREMIO_PRODUTTORE"] = num("Quota del premio al produttore [% energia immessa]", "QUOTA_PREMIO_PRODUTTORE", 0, 100, 5, pct=True)
        pm = st.number_input("Prezzo medio anno 1 [€/MWh] (0 = dal file GME)", value=0.0, min_value=0.0, step=5.0)
        P["PREZZO_MEDIO_ANNO1_EUR_MWH"] = pm or None
        st.markdown("**Componenti del prezzo di acquisto**")
        P["COMPONENTI_ACQUISTO"] = {k: st.number_input(k.replace("_", " "), value=float(v), step=0.001, format="%.5f",
                                                       key="comp_" + k) for k, v in D["COMPONENTI_ACQUISTO"].items()}
    with t3:
        st.markdown("**Costo del fotovoltaico** (chiavi in mano, interpolato sulla taglia)")
        curva_fv = st.data_editor(pd.DataFrame(D["CAPEX_FV_CURVA"], columns=["kWp", "€/kWp"], dtype=float),
                                  num_rows="dynamic", hide_index=True, width="stretch", key="curva_fv")
        P["CAPEX_FV_FISSO"] = num("Costi fissi FV [€]", "CAPEX_FV_FISSO", 0, None, 1000)
        st.markdown("**Costo dell'accumulo in AC** (€/kWh, interpolato sulla capacità)")
        curva_ac = st.data_editor(pd.DataFrame(D["CAPEX_BESS_CURVA_AC"], columns=["kWh", "€/kWh"], dtype=float),
                                  num_rows="dynamic", hide_index=True, width="stretch", key="curva_ac")
        st.markdown("**Costo dell'accumulo in DC** (€/kWh, interpolato sulla capacità) - da compilare per usare il DC")
        curva_dc = st.data_editor(pd.DataFrame(D["CAPEX_BESS_CURVA_DC"], columns=["kWh", "€/kWh"], dtype=float),
                                  num_rows="dynamic", hide_index=True, width="stretch", key="curva_dc")
        P["CAPEX_BESS_FISSO"] = num("Costi fissi accumulo [€]", "CAPEX_BESS_FISSO", 0, None, 1000)
        P["OPEX_FV_EUR_KWP_ANNO"] = num("Manutenzione FV [€/kWp/anno]", "OPEX_FV_EUR_KWP_ANNO", 0, None, 1)
        P["OPEX_BESS_PCT_CAPEX"] = num("Manutenzione accumulo [% CAPEX/anno]", "OPEX_BESS_PCT_CAPEX", 0, 20, 0.1, pct=True)
        P["INFLAZIONE_OPEX"] = num("Inflazione costi di esercizio [%]", "INFLAZIONE_OPEX", 0, 20, 0.5, pct=True)
        P["SOSTITUZIONE_INVERTER_PCT_CAPEX"] = num("Sostituzione inverter [% CAPEX FV]", "SOSTITUZIONE_INVERTER_PCT_CAPEX", 0, 100, 1, pct=True)
        an_inv = st.number_input("Anno di sostituzione dell'inverter dall'avvio (0 = mai)", value=0, min_value=0, max_value=30)
        P["ANNO_SOSTITUZIONE_INVERTER"] = an_inv or None
        P["COSTO_SOSTITUZIONE_BESS_EUR_KWH"] = num("Sostituzione accumulo [€/kWh]", "COSTO_SOSTITUZIONE_BESS_EUR_KWH", 0, None, 10)
        P["CALO_PREZZO_BESS_ANNUO"] = num("Calo annuo costo accumulo [%]", "CALO_PREZZO_BESS_ANNUO", 0, 20, 0.5, pct=True)
    with t4:
        P["PERDITE_SISTEMA_PCT"] = num("Perdite di sistema FV [%]", "PERDITE_SISTEMA_PCT", 0, 50, 0.5)
        P["DEGRADO_FV_PRIMO_ANNO"] = num("Degrado FV primo anno [%]", "DEGRADO_FV_PRIMO_ANNO", 0, 10, 0.1, pct=True)
        P["DEGRADO_FV_ANNUO"] = num("Degrado FV annuo [%]", "DEGRADO_FV_ANNUO", 0, 5, 0.05, pct=True)
        lim = st.number_input("Limite di immissione [kW] (0 = nessuno)", value=0.0, min_value=0.0, step=10.0)
        P["LIMITE_IMMISSIONE_KW"] = lim or None
        P["SOC_MIN"] = num("Stato di carica minimo [%]", "SOC_MIN", 0, 50, 1, pct=True)
        P["SOC_MAX"] = num("Stato di carica massimo [%]", "SOC_MAX", 50, 100, 1, pct=True)
        P["C_RATE"] = num("C-rate (potenza = capacità × C-rate)", "C_RATE", 0.1, 4, 0.1)
        P["RENDIMENTO_ROUND_TRIP"] = num("Rendimento round trip [%]", "RENDIMENTO_ROUND_TRIP", 50, 100, 1, pct=True)
        P["GENERA_BUSINESS_PLAN"] = st.checkbox("Genera anche il business plan", value=True)
        mask = st.file_uploader("Mascherina Erre Energie (.docx, facoltativa)", type=["docx"],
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
if f_cons is None and not usa_esempio:
    errori.append("Carica il file dei consumi (o spunta il file di esempio).")
fv_n = griglia_n(fv_min, fv_max, fv_passo)
b_n = griglia_n(P.get("BESS_MIN_KWH", 0), P.get("BESS_MAX_KWH", 0), P.get("BESS_PASSO_KWH", 1)) if con_bess else 1
if fv_n == 0 or b_n == 0:
    errori.append("Gli intervalli FV/BESS non sono validi (il massimo deve essere almeno il minimo).")
falde = [dict(nome=str(r["nome"] or f"Falda {i + 1}"), quota=float(r["quota"]), inclinazione=float(r["inclinazione"]),
              azimut=float(r["azimut"])) for i, r in falde_df.dropna(subset=["quota", "inclinazione", "azimut"]).iterrows()
         if float(r["quota"]) > 0]
if not falde:
    errori.append("Inserisci almeno una falda con quota > 0.")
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


P["CAPEX_FV_CURVA"] = _curva(curva_fv, "Costo del fotovoltaico", True)
P["CAPEX_BESS_CURVA_AC"] = _curva(curva_ac, "Costo dell'accumulo in AC", con_bess and acc == "AC")
P["CAPEX_BESS_CURVA_DC"] = _curva(curva_dc, "Costo dell'accumulo in DC", con_bess and acc == "DC")
errori += errori_rel
n_conf = fv_n * b_n
if n_conf > MAX_CONFIG:
    errori.append(f"{n_conf} configurazioni sono troppe (massimo {MAX_CONFIG}): allarga il passo o restringi gli intervalli.")
st.caption(f"Griglia: {fv_n} × {b_n} = **{n_conf} configurazioni** · tempo stimato circa {max(1, round(n_conf * 0.5 / 60 + 0.5))} min "
           "(oltre al primo scaricamento dei dati PVGIS).")
for m in avvisi:
    st.warning(m)
for m in errori:
    st.error(m)


# ------------------------------------------------------------------ esecuzione
def nuova_cartella(nome):
    """Cartella del lancio nell'archivio: AAAAMMGG_HHMMSS_nome (mai una già esistente: niente sovrascritture)."""
    etichetta = re.sub(r"[^\w\-]+", "_", nome.strip()).strip("_")[:50]
    base = os.path.join(JOBS, datetime.now().strftime("%Y%m%d_%H%M%S") + (f"_{etichetta}" if etichetta else ""))
    d, n = base, 1
    while True:
        try:
            os.makedirs(d)
            return d
        except FileExistsError:
            n += 1
            d = f"{base}_{n}"


def archivio():
    """Lanci salvati, dal più recente: [(cartella, etichetta)]."""
    voci = []
    for d in sorted(glob.glob(os.path.join(JOBS, "*")), reverse=True):
        if not os.path.isfile(os.path.join(d, "params.json")):
            continue
        meta = {}
        try:
            meta = json.load(open(os.path.join(d, "meta.json"), encoding="utf-8"))
        except Exception:
            pass
        stato = {"ok": "completata", "errore": "non riuscita"}.get(meta.get("stato"), "interrotta")
        voci.append((d, f"{os.path.basename(d)} · {meta.get('sito', '')} · {stato}"))
    return voci


def converti_pdf(cartella):
    """Converte i .docx in PDF con LibreOffice; restituisce l'elenco dei PDF (vuoto se LibreOffice manca)."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    for d in glob.glob(os.path.join(cartella, "*.docx")):
        try:
            subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", cartella, d],
                           capture_output=True, timeout=240, env={**os.environ, "HOME": cartella})
        except Exception:
            pass
    return glob.glob(os.path.join(cartella, "*.pdf"))


if st.button("▶️ Avvia la simulazione", type="primary", disabled=bool(errori), width="stretch"):
    job = nuova_cartella(P.get("NOME_SIMULAZIONE") or committente or "")
    if f_cons is not None:
        cons_path = os.path.join(job, "consumi" + os.path.splitext(f_cons.name)[1].lower())
        open(cons_path, "wb").write(f_cons.getbuffer())
    else:
        cons_path = os.path.join(QUI, "dati", "esempio_consumi.xlsx")
    if f_prezzi is not None:
        prezzi_path = os.path.join(job, "prezzi.xlsx")
        open(prezzi_path, "wb").write(f_prezzi.getbuffer())
    else:
        prezzi_path = os.path.join(QUI, "dati", "Anno_2025_12_15.xlsx")
    P["FILE_CONSUMI"], P["FILE_PREZZI"] = cons_path, prezzi_path
    if mask is not None:
        P["FILE_MASCHERINA"] = os.path.join(job, "mascherina.docx")
        open(P["FILE_MASCHERINA"], "wb").write(mask.getbuffer())
    json.dump(dict(parametri=P, cache_pvgis=CACHE_PVGIS), open(os.path.join(job, "params.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1, default=str)

    log_box = st.empty()
    righe = []
    t0 = time.time()
    with st.status("Simulazione in corso… non chiudere la pagina", expanded=True) as stato:
        proc = subprocess.Popen([sys.executable, "-u", os.path.join(QUI, "runner.py"), job], stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, text=True, bufsize=1,
                                env={**os.environ, "MPLBACKEND": "Agg", "PYTHONIOENCODING": "utf-8"})
        for riga in proc.stdout:
            righe.append(riga.rstrip())
            log_box.code("\n".join(righe[-25:]), language=None)
            if time.time() - t0 > TIMEOUT_S:
                proc.kill()
                righe.append("TEMPO MASSIMO SUPERATO: simulazione interrotta.")
                break
        codice = proc.wait()
        open(os.path.join(job, "log.txt"), "w", encoding="utf-8").write("\n".join(righe))
        json.dump(dict(stato="ok" if codice == 0 else "errore", sito=P.get("INDIRIZZO", ""), nome=P.get("NOME_SIMULAZIONE", ""),
                       data=datetime.now().strftime("%d/%m/%Y %H:%M")),
                  open(os.path.join(job, "meta.json"), "w", encoding="utf-8"), ensure_ascii=False)
        if codice == 0:
            stato.update(label="Simulazione completata: preparo i PDF…", state="running")
            pdfs = converti_pdf(os.path.join(job, "output"))
            stato.update(label=f"Fatto in {time.time() - t0:.0f} s", state="complete", expanded=False)
            st.session_state.job = job
            st.session_state.pdf_ok = pdfs is not None
        else:
            stato.update(label="Simulazione non riuscita", state="error", expanded=True)
            st.session_state.pop("job", None)       # la cartella resta nell'archivio (log compreso)
            # messaggio leggibile: le righe "STOP"/errore in fondo al log
            msg = [r for r in righe if r.strip()][-6:]
            st.error("La simulazione si è fermata:\n\n" + "\n".join(msg))
    log_box.empty()
    if codice == 0:
        st.session_state.scroll_su = True
        st.rerun()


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
    df = pd.DataFrame(righe, columns=intest)
    return df


def zip_tutto(cartella):
    z = os.path.join(cartella, "tutti_i_risultati.zip")
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in glob.glob(os.path.join(cartella, "**", "*"), recursive=True):
            if os.path.isfile(f) and not f.endswith(("tutti_i_risultati.zip", "pvgis_cache.json")):
                zf.write(f, os.path.relpath(f, cartella))
    return z


job = st.session_state.get("job")
if job:
  with ris_box:
      out = os.path.join(job, "output")
      st.divider()
      st.header("Risultati")
      log = open(os.path.join(job, "log.txt"), encoding="utf-8").read() if os.path.exists(os.path.join(job, "log.txt")) else ""
      avv = [r.strip() for r in log.splitlines() if r.strip().startswith("!")]

      xlsx = glob.glob(os.path.join(out, "*.xlsx"))
      if xlsx:
          try:
              df = leggi_ottimi(xlsx[0])
              prop = df[df["scelto"] == "<<"].iloc[0]
              eur_ = lambda v: f"{v:,.0f} €".replace(",", ".")
              st.markdown(f"#### {prop.FV_kWp:g} kWp" + (f" + {prop.BESS_kWh:g} kWh" if prop.BESS_kWh else "")
                          + f"  \n**Investimento** {eur_(prop.CAPEX)} · **Autosufficienza** {prop.autosufficienza_pct:.1%}"
                          f"  \n**Payback** {prop.PbP:.1f} anni · **VAN** {eur_(prop.VAN)}")
              st.caption(f"Configurazione proposta: {prop.ottimo}")
              vis = df[["ottimo", "FV_kWp", "BESS_kWh", "CAPEX", "autosufficienza_pct", "PbP", "VAN", "immissione_MWh"]].copy()
              vis.columns = ["Ottimo", "FV [kWp]", "BESS [kWh]", "Investimento [€]", "Autosuff.", "Payback [anni]", "VAN [€]",
                             "Immessa non condivisa [MWh]"]
              vis["Autosuff."] = (vis["Autosuff."] * 100).round(1)
              vis[["Investimento [€]", "VAN [€]"]] = vis[["Investimento [€]", "VAN [€]"]].round(0).astype(int)
              vis["Payback [anni]"] = vis["Payback [anni]"].round(1)
              vis["Immessa non condivisa [MWh]"] = vis["Immessa non condivisa [MWh]"].round(1)
              st.markdown("**Tutte le configurazioni ottime**")
              st.dataframe(vis, hide_index=True, width="stretch")
          except Exception as e:
              st.info(f"Tabella degli ottimi non leggibile ({e}); vedi l'Excel.")

      avv = list(dict.fromkeys(a.lstrip("! ").strip() for a in avv))
      if avv:
          with st.expander(f"⚠️ Avvisi della simulazione ({len(avv)})"):
              for a in avv:
                  st.warning(a)
      st.subheader("Scarica")
      pdfs = {os.path.basename(p): p for p in glob.glob(os.path.join(out, "*.pdf"))}
      docs = {os.path.basename(p): p for p in glob.glob(os.path.join(out, "*.docx"))}
      if not st.session_state.get("pdf_ok", True):
          st.info("Conversione in PDF non disponibile su questo server (manca LibreOffice): scarica i file Word.")
      nomi = {"relazione_20anni_FV_BESS": "Relazione tecnico-economica", "business_plan_FV_BESS": "Business plan"}
      for base, titolo in nomi.items():
          cols = st.columns(2)
          if base + ".pdf" in pdfs:
              cols[0].download_button(f"📄 {titolo} (PDF)", open(pdfs[base + ".pdf"], "rb").read(), file_name=base + ".pdf",
                                      mime="application/pdf", key="pdf_" + base, width="stretch")
          if base + ".docx" in docs:
              cols[1].download_button(f"📝 {titolo} (Word)", open(docs[base + ".docx"], "rb").read(), file_name=base + ".docx",
                                      key="doc_" + base, width="stretch")
      cols = st.columns(2)
      if xlsx:
          cols[0].download_button("📊 Risultati (Excel)", open(xlsx[0], "rb").read(), file_name=os.path.basename(xlsx[0]), key="xls",
                           width="stretch")
      cols[1].download_button("🖥️ Output della console (txt)", log.encode("utf-8"), file_name="console.txt", key="log", width="stretch")
      if st.button("📦 Prepara lo zip con tutto", width="stretch"):
          st.session_state.zip = zip_tutto(out)
      if st.session_state.get("zip") and os.path.exists(st.session_state.zip):
          st.download_button("⬇️ Scarica lo zip", open(st.session_state.zip, "rb").read(), file_name="risultati_FV_BESS.zip",
                             key="zipdl", width="stretch")

      graf = sorted(glob.glob(os.path.join(out, "grafici_20anni", "*.png")))
      graf_rel = sorted(glob.glob(os.path.join(out, "grafici_20anni", "per_relazione", "generali", "G*.png")))
      if graf or graf_rel:
          with st.expander("Grafici principali"):
              for p in [g for g in graf if os.path.basename(g).startswith("11_")] + graf_rel:
                  st.image(p, width="stretch")
      with st.expander("Output della console (come in Spyder)"):
          st.code(log, language=None)
      st.caption(f"Questa simulazione è salvata nell'archivio come «{os.path.basename(job)}».")
      if st.button("➕ Nuova simulazione (questa resta nell'archivio)", width="stretch"):
          for k in ("job", "zip"):
              st.session_state.pop(k, None)
          st.rerun()

      if st.session_state.pop("scroll_su", False):          # riporta la pagina in cima (comodo da telefono)
          try:
              import streamlit.components.v1 as components
              components.html("<script>for (const s of ['[data-testid=stMain]','section.main','.main']) {"
                              "const e = window.parent.document.querySelector(s); if (e) e.scrollTo(0, 0);}</script>", height=0)
          except Exception:                                    # funzione tolta nelle versioni future: si rinuncia allo scorrimento
              pass


# ------------------------------------------------------------------ archivio delle simulazioni (nulla viene cancellato)
voci_arch = archivio()
with st.expander(f"🗂️ Archivio delle simulazioni ({len(voci_arch)})"):
    st.caption("Ogni simulazione resta qui con i suoi file: l'app non cancella né sovrascrive nulla. Sul servizio gratuito "
               "Streamlit Cloud però il disco del server si azzera quando l'app viene riavviata o aggiornata: scarica "
               "sempre lo zip delle simulazioni che ti servono.")
    if voci_arch:
        scelta = st.selectbox("Simulazione", [v[0] for v in voci_arch], format_func=dict(voci_arch).get, key="arch_sel")
        c1, c2 = st.columns(2)
        if c1.button("📂 Apri i risultati", width="stretch", disabled=not os.path.isdir(os.path.join(scelta, "output"))):
            st.session_state.job = scelta
            st.session_state.pop("zip", None)
            st.session_state.scroll_su = True
            st.rerun()
        if c2.button("📦 Prepara lo zip", width="stretch", key="arch_zip"):
            st.session_state.zip_arch = zip_tutto(scelta)
        if st.session_state.get("zip_arch") and os.path.exists(st.session_state.zip_arch) \
                and os.path.dirname(st.session_state.zip_arch) == scelta:
            st.download_button("⬇️ Scarica lo zip", open(st.session_state.zip_arch, "rb").read(),
                               file_name=os.path.basename(scelta) + ".zip", key="arch_dl", width="stretch")

